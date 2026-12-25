#!/usr/bin/env python3
"""
Выгрузка всех аудиозаписей разговоров из LPTracker и загрузка их на Google Drive.

Как работает:
  1. GET /projects                         — список проектов
  2. GET /lead/{project_id}/list           — все лиды проекта (постранично, offset/limit)
  3. GET /lead/{lead_id}/calls             — звонки лида, поле "record" = ссылка на mp3
  4. скачивает mp3 и кладёт в папку на Google Drive:
       <папка на Drive>/<Сейлз>/<ГГГГ-ММ>/   (или <Проект>/... с --layout project)
       <дата>_<тип>_<телефон>_lead<id>_<linkedid>.mp3
  5. ведёт реестр calls_manifest.csv (все звонки + метаданные) и state.json —
     скрипт можно прервать и перезапустить, уже загруженное повторно не качается.

Документация API: https://docs.direct.lptracker.ru/
Лимит API: 3 запроса в секунду (при превышении — 503), скрипт держит паузу сам.

Запуск — см. README.md рядом.
"""

from __future__ import annotations

import argparse
import csv
import json
import logging
import os
import re
import sys
import tempfile
import time
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, Iterator, List, Optional

import requests

API_BASE = "https://direct.lptracker.ru"
MIN_INTERVAL = 0.4  # сек между запросами к API (лимит 3 rps)
LEAD_PAGE_SIZE = 100
# https://drive.google.com/drive/folders/10CzYMqXhzuMir3n1D0Q2tB4Q1sVgoPbe
DEFAULT_DRIVE_FOLDER_ID = "10CzYMqXhzuMir3n1D0Q2tB4Q1sVgoPbe"

log = logging.getLogger("lpt")


# =========================
# LPTracker API
# =========================
class LPTrackerError(RuntimeError):
    pass


class LPTracker:
    def __init__(self, token: str):
        self.s = requests.Session()
        self.s.headers.update({"token": token, "Accept": "application/json"})
        self._last = 0.0

    def _throttle(self) -> None:
        wait = MIN_INTERVAL - (time.monotonic() - self._last)
        if wait > 0:
            time.sleep(wait)
        self._last = time.monotonic()

    def get(self, path: str, params: Optional[dict] = None) -> Any:
        url = f"{API_BASE}/{path.lstrip('/')}"
        for attempt in range(8):
            self._throttle()
            try:
                r = self.s.get(url, params=params, timeout=60)
            except requests.RequestException as e:
                log.warning("Сеть: %s (%s), повтор %d", url, e, attempt + 1)
                time.sleep(min(60, 2 ** attempt))
                continue
            if r.status_code in (429, 500, 502, 503, 504):
                log.warning("HTTP %s на %s, повтор %d", r.status_code, url, attempt + 1)
                time.sleep(min(60, 2 ** attempt))
                continue
            try:
                data = r.json()
            except ValueError:
                raise LPTrackerError(f"Не JSON от {url}: HTTP {r.status_code} {r.text[:300]}")
            if isinstance(data, dict) and data.get("status") == "error":
                errs = data.get("errors") or []
                codes = {e.get("code") for e in errs if isinstance(e, dict)}
                if 503 in codes or 500 in codes:
                    log.warning("API %s на %s, повтор %d", errs, url, attempt + 1)
                    time.sleep(min(60, 2 ** attempt))
                    continue
                raise LPTrackerError(f"{url}: {errs}")
            if isinstance(data, dict) and "result" in data:
                return data["result"]
            return data
        raise LPTrackerError(f"Не удалось получить {url} после повторов")

    def projects(self) -> List[dict]:
        return self.get("projects") or []

    def leads(self, project_id: int, created_from: Optional[int] = None) -> Iterator[dict]:
        offset = 0
        while True:
            params: Dict[str, Any] = {
                "offset": offset,
                "limit": LEAD_PAGE_SIZE,
                "sort[created_at]": 4,  # по возрастанию — стабильная пагинация
            }
            if created_from:
                params["filter[created_at_from]"] = created_from
            page = self.get(f"lead/{project_id}/list", params) or []
            if not isinstance(page, list):
                raise LPTrackerError(f"Неожиданный ответ lead/list: {str(page)[:300]}")
            for lead in page:
                yield lead
            if len(page) < LEAD_PAGE_SIZE:
                return
            offset += len(page)

    def staff(self) -> Dict[int, str]:
        """id сотрудника -> ФИО (GET /staff)."""
        res = self.get("staff") or []
        return {int(x["id"]): str(x.get("name") or "") for x in res if isinstance(x, dict) and "id" in x}

    def calls(self, lead_id: int) -> List[dict]:
        return self.get(f"lead/{lead_id}/calls") or []

    def download(self, url: str, dest: Path) -> None:
        """Скачать запись. Сначала без токена; если не отдало аудио — с токеном."""
        last_err = ""
        for attempt in range(6):
            for with_token in (False, True):
                try:
                    with requests.get(
                        url,
                        headers=self.s.headers if with_token else None,
                        stream=True,
                        timeout=120,
                    ) as r:
                        ctype = r.headers.get("Content-Type", "")
                        if r.status_code == 200 and "html" not in ctype and "json" not in ctype:
                            tmp = dest.with_suffix(dest.suffix + ".part")
                            with open(tmp, "wb") as f:
                                for chunk in r.iter_content(1 << 16):
                                    f.write(chunk)
                            if tmp.stat().st_size > 0:
                                tmp.replace(dest)
                                return
                            tmp.unlink(missing_ok=True)
                            last_err = "пустой файл"
                        else:
                            last_err = f"HTTP {r.status_code} {ctype}"
                            if r.status_code == 404:
                                raise LPTrackerError(f"Запись не найдена (404): {url}")
                except requests.RequestException as e:
                    last_err = str(e)
            time.sleep(min(60, 2 ** attempt))
        raise LPTrackerError(f"Не удалось скачать {url}: {last_err}")


# =========================
# Google Drive
# =========================
class Drive:
    SCOPES = ["https://www.googleapis.com/auth/drive"]
    FOLDER = "application/vnd.google-apps.folder"

    def __init__(self, credentials_file: Path, token_file: Path, service_account: bool):
        from googleapiclient.discovery import build

        if service_account:
            from google.oauth2 import service_account as sa

            creds = sa.Credentials.from_service_account_file(str(credentials_file), scopes=self.SCOPES)
        else:
            from google.auth.transport.requests import Request
            from google.oauth2.credentials import Credentials
            from google_auth_oauthlib.flow import InstalledAppFlow

            creds = None
            if token_file.exists():
                creds = Credentials.from_authorized_user_file(str(token_file), self.SCOPES)
            if not creds or not creds.valid:
                if creds and creds.expired and creds.refresh_token:
                    creds.refresh(Request())
                else:
                    flow = InstalledAppFlow.from_client_secrets_file(str(credentials_file), self.SCOPES)
                    # Откроется браузер — войдите в нужный Google-аккаунт
                    creds = flow.run_local_server(port=0)
                token_file.write_text(creds.to_json())
        self.svc = build("drive", "v3", credentials=creds, cache_discovery=False)
        self._folders: Dict[tuple, str] = {}

    def whoami(self) -> str:
        about = self.svc.about().get(fields="user(emailAddress)").execute()
        return about["user"]["emailAddress"]

    @staticmethod
    def _q(s: str) -> str:
        return s.replace("\\", "\\\\").replace("'", "\\'")

    def folder(self, name: str, parent: str) -> str:
        key = (parent, name)
        if key in self._folders:
            return self._folders[key]
        q = (
            f"name = '{self._q(name)}' and mimeType = '{self.FOLDER}' "
            f"and '{parent}' in parents and trashed = false"
        )
        res = self._exec(
            self.svc.files().list(
                q=q, fields="files(id)", supportsAllDrives=True, includeItemsFromAllDrives=True
            )
        )
        if res.get("files"):
            fid = res["files"][0]["id"]
        else:
            fid = self._exec(
                self.svc.files().create(
                    body={"name": name, "mimeType": self.FOLDER, "parents": [parent]},
                    fields="id",
                    supportsAllDrives=True,
                )
            )["id"]
        self._folders[key] = fid
        return fid

    def exists(self, name: str, parent: str) -> Optional[str]:
        q = f"name = '{self._q(name)}' and '{parent}' in parents and trashed = false"
        res = self._exec(
            self.svc.files().list(
                q=q, fields="files(id)", supportsAllDrives=True, includeItemsFromAllDrives=True
            )
        )
        files = res.get("files") or []
        return files[0]["id"] if files else None

    def upload(self, path: Path, parent: str, name: Optional[str] = None, mime: str = "audio/mpeg",
               replace: bool = False) -> str:
        from googleapiclient.http import MediaFileUpload

        name = name or path.name
        media = MediaFileUpload(str(path), mimetype=mime, resumable=True)
        existing = self.exists(name, parent) if replace else None
        if existing:
            req = self.svc.files().update(fileId=existing, media_body=media, fields="id",
                                          supportsAllDrives=True)
        else:
            req = self.svc.files().create(body={"name": name, "parents": [parent]}, media_body=media,
                                          fields="id", supportsAllDrives=True)
        return self._exec(req)["id"]

    @staticmethod
    def _exec(req):
        from googleapiclient.errors import HttpError

        for attempt in range(8):
            try:
                return req.execute(num_retries=3)
            except HttpError as e:
                if e.resp.status in (403, 429, 500, 502, 503, 504) and attempt < 7:
                    time.sleep(min(64, 2 ** attempt))
                    continue
                raise


# =========================
# Вспомогательное
# =========================
def safe(s: Any, maxlen: int = 80) -> str:
    s = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", str(s or "")).strip(" ._")
    return s[:maxlen] or "-"


def lead_phone(lead: dict) -> str:
    contact = lead.get("contact") or {}
    for d in (contact.get("details") or contact.get("contacts") or []):
        if isinstance(d, dict) and d.get("type") == "phone" and d.get("data"):
            return re.sub(r"[^\d+]", "", str(d["data"]))
    return ""


def lead_owner_id(lead: dict) -> Optional[int]:
    """Владелец лида: поле owner_id или кастомное поле типа owner («Владелец лида»)."""
    if lead.get("owner_id") is not None:
        return int(lead["owner_id"])
    for c in lead.get("custom") or []:
        v = c.get("value") if isinstance(c, dict) else None
        if c.get("type") == "owner" and isinstance(v, dict) and v.get("id") is not None:
            return int(v["id"])
    return None


def seller_name(call: dict, lead_owner: Optional[int], staff: Dict[int, str]) -> tuple:
    """(папка сейлза, источник). Сначала ответственный за звонок, если его нет — владелец лида."""
    owner = call.get("owner") or {}
    oid = call.get("owner_id")
    if owner.get("name"):
        return safe(owner["name"]), "call"
    if oid is not None:
        return safe(staff.get(int(oid)) or f"Сотрудник {oid}"), "call"
    if lead_owner is not None:
        return safe(staff.get(lead_owner) or f"Сотрудник {lead_owner}"), "lead"
    return "Без ответственного", "-"


TYPE_RU = {"incomming": "вход", "incoming": "вход", "outgoing": "исх", "redirect": "переадр"}

MANIFEST_FIELDS = [
    "project_id", "project", "lead_id", "lead_name", "phone", "linkedid", "datetime",
    "duration_sec", "type", "disposition", "owner_id", "owner_name", "lead_owner_id", "seller_folder", "seller_source", "record_url",
    "file_name", "drive_path", "drive_file_id", "status",
]


class State:
    """state.json: какие лиды уже обработаны и какие записи уже загружены."""

    def __init__(self, path: Path):
        self.path = path
        data = json.loads(path.read_text()) if path.exists() else {}
        self.done_leads = set(data.get("done_leads", []))
        self.uploaded = dict(data.get("uploaded", {}))  # linkedid -> drive_file_id / local path
        self._dirty = 0

    def save(self, force: bool = False) -> None:
        self._dirty += 1
        if force or self._dirty >= 20:
            tmp = self.path.with_suffix(".tmp")
            tmp.write_text(json.dumps({"done_leads": sorted(self.done_leads),
                                       "uploaded": self.uploaded}, ensure_ascii=False))
            tmp.replace(self.path)
            self._dirty = 0


# =========================
# Основной процесс
# =========================
def main() -> int:
    p = argparse.ArgumentParser(description="Выгрузка записей звонков LPTracker на Google Drive")
    p.add_argument("--token", default=os.environ.get("LPTRACKER_TOKEN"),
                   help="API-токен LPTracker (или переменная LPTRACKER_TOKEN)")
    p.add_argument("--projects", default="", help="ID проектов через запятую (по умолчанию все)")
    p.add_argument("--months", type=int, default=24,
                   help="Брать лиды, созданные не раньше N месяцев назад (0 = все). По умолчанию 24")
    p.add_argument("--work-dir", default="lptracker_export", help="Папка для state/реестра/временных файлов")
    p.add_argument("--local-only", action="store_true",
                   help="Не загружать на Drive, сохранить mp3 в work-dir/records")
    p.add_argument("--drive-parent-id", default=DEFAULT_DRIVE_FOLDER_ID,
                   help="ID папки Google Drive, куда грузить (по умолчанию — папка CreditFlow для записей)")
    p.add_argument("--drive-folder-name", default="",
                   help="Если задано — создать внутри неё подпапку с этим именем и грузить туда")
    p.add_argument("--google-credentials", default="credentials.json",
                   help="OAuth client (Desktop app) JSON или ключ сервисного аккаунта")
    p.add_argument("--service-account", action="store_true",
                   help="--google-credentials — ключ сервисного аккаунта (папка должна быть ему расшарена)")
    p.add_argument("--layout", choices=["seller", "project"], default="seller",
                   help="Раскладка папок: seller = <Сейлз>/<ГГГГ-ММ> (по умолчанию), "
                        "project = <Проект>/<ГГГГ-ММ>")
    p.add_argument("--all-calls", action="store_true",
                   help="Брать все записи (по умолчанию — только состоявшиеся разговоры, disposition=ANSWER)")
    p.add_argument("--min-duration", type=int, default=0,
                   help="Пропускать разговоры короче N секунд (по умолчанию 0 — не пропускать)")
    p.add_argument("--dry-run", action="store_true", help="Только посчитать звонки с записями, ничего не качать")
    p.add_argument("-v", "--verbose", action="store_true")
    a = p.parse_args()

    logging.basicConfig(level=logging.DEBUG if a.verbose else logging.INFO,
                        format="%(asctime)s %(levelname)s %(message)s", datefmt="%H:%M:%S")
    if not a.token:
        p.error("нужен --token или переменная окружения LPTRACKER_TOKEN")

    work = Path(a.work_dir)
    work.mkdir(parents=True, exist_ok=True)
    state = State(work / "state.json")
    manifest_path = work / "calls_manifest.csv"
    new_manifest = not manifest_path.exists()
    mf = open(manifest_path, "a", newline="", encoding="utf-8-sig")
    writer = csv.DictWriter(mf, fieldnames=MANIFEST_FIELDS, delimiter=";")
    if new_manifest:
        writer.writeheader()

    api = LPTracker(a.token)
    drive: Optional[Drive] = None
    root_id = ""
    if not (a.local_only or a.dry_run):
        drive = Drive(Path(a.google_credentials), work / "google_token.json", a.service_account)
        log.info("Google Drive: вход выполнен как %s", drive.whoami())
        root_id = (drive.folder(a.drive_folder_name, a.drive_parent_id)
                   if a.drive_folder_name else a.drive_parent_id)
        log.info("Корневая папка на Drive: https://drive.google.com/drive/folders/%s", root_id)

    created_from = None
    if a.months > 0:
        created_from = int((datetime.now(timezone.utc) - timedelta(days=31 * a.months)).timestamp())

    staff = api.staff()
    staff.setdefault(0, "Главный аккаунт")
    log.info("Сотрудников: %d", len(staff))
    projects = api.projects()
    if a.projects:
        wanted = {int(x) for x in a.projects.split(",") if x.strip()}
        projects = [pr for pr in projects if int(pr["id"]) in wanted]
    log.info("Проектов: %d — %s", len(projects), ", ".join(f"{pr['id']}:{pr.get('name')}" for pr in projects))

    stats = {"leads": 0, "calls": 0, "with_record": 0, "uploaded": 0, "skipped": 0, "errors": 0}
    tmpdir = Path(tempfile.mkdtemp(prefix="lpt_"))
    local_dir = work / "records"

    try:
        for pr in projects:
            pid, pname = int(pr["id"]), safe(pr.get("name") or pr["id"])
            log.info("== Проект %s (%s)", pname, pid)
            for lead in api.leads(pid, created_from):
                lid = int(lead["id"])
                stats["leads"] += 1
                if stats["leads"] % 100 == 0:
                    log.info("лидов: %d, звонков с записью: %d, загружено: %d, ошибок: %d",
                             stats["leads"], stats["with_record"], stats["uploaded"], stats["errors"])
                if lid in state.done_leads:
                    continue
                phone = lead_phone(lead)
                lead_owner = lead_owner_id(lead)
                lead_ok = True
                for c in api.calls(lid):
                    stats["calls"] += 1
                    url = c.get("record")
                    if not url:
                        continue
                    if not a.all_calls and str(c.get("disposition") or "").upper() != "ANSWER":
                        continue
                    if int(c.get("duration") or 0) < a.min_duration:
                        continue
                    stats["with_record"] += 1
                    linkedid = str(c.get("linkedid") or "")
                    ts = int(c.get("time") or 0)
                    dt = datetime.fromtimestamp(ts) if ts else None
                    ext = Path(url.split("?")[0]).suffix or ".mp3"
                    parts = [
                        f"{dt:%Y-%m-%d_%H-%M-%S}" if dt else "без-даты",
                        TYPE_RU.get(c.get("type"), c.get("type") or "звонок"),
                        phone or "нет-тел",
                        f"lead{lid}",
                        linkedid,
                    ]
                    fname = safe("_".join(p for p in parts if p), 150) + ext
                    month = f"{dt:%Y-%m}" if dt else "без-даты"
                    owner = c.get("owner") or {}
                    seller, seller_src = seller_name(c, lead_owner, staff)
                    top = seller if a.layout == "seller" else pname
                    row = {
                        "project_id": pid, "project": pname, "lead_id": lid,
                        "lead_name": lead.get("name") or (lead.get("contact") or {}).get("name") or "",
                        "phone": phone, "linkedid": linkedid,
                        "datetime": f"{dt:%Y-%m-%d %H:%M:%S}" if dt else "",
                        "duration_sec": c.get("duration"), "type": c.get("type"),
                        "disposition": c.get("disposition"), "owner_id": c.get("owner_id"),
                        "owner_name": owner.get("name", ""), "seller_folder": seller,
                        "seller_source": seller_src, "lead_owner_id": lead_owner, "record_url": url, "file_name": fname,
                        "drive_path": "/".join(x for x in (a.drive_folder_name, top, month, fname) if x),
                        "drive_file_id": "", "status": "",
                    }
                    key = linkedid or url
                    if key in state.uploaded:
                        stats["skipped"] += 1
                        continue
                    if a.dry_run:
                        row["status"] = "dry-run"
                        writer.writerow(row)
                        continue
                    try:
                        if a.local_only:
                            dest_dir = local_dir / top / month
                            dest_dir.mkdir(parents=True, exist_ok=True)
                            api.download(url, dest_dir / fname)
                            state.uploaded[key] = str(dest_dir / fname)
                            row["status"] = "saved-local"
                        else:
                            assert drive is not None
                            tmpf = tmpdir / fname
                            api.download(url, tmpf)
                            folder_id = drive.folder(month, drive.folder(top, root_id))
                            fid = drive.exists(fname, folder_id) or drive.upload(tmpf, folder_id, fname)
                            tmpf.unlink(missing_ok=True)
                            state.uploaded[key] = fid
                            row["drive_file_id"] = fid
                            row["status"] = "uploaded"
                        stats["uploaded"] += 1
                    except Exception as e:  # noqa: BLE001 — одна битая запись не должна останавливать выгрузку
                        lead_ok = False
                        stats["errors"] += 1
                        row["status"] = f"error: {e}"[:300]
                        log.error("lead %s call %s: %s", lid, linkedid, e)
                    writer.writerow(row)
                    mf.flush()
                    state.save()
                if lead_ok and not a.dry_run:
                    state.done_leads.add(lid)
                    state.save()
    except KeyboardInterrupt:
        log.warning("Прервано — прогресс сохранён, перезапустите ту же команду, чтобы продолжить")
    finally:
        state.save(force=True)
        mf.close()
        if drive and manifest_path.exists():
            try:
                drive.upload(manifest_path, root_id, "calls_manifest.csv", mime="text/csv", replace=True)
            except Exception as e:  # noqa: BLE001
                log.error("Не удалось загрузить реестр на Drive: %s", e)

    log.info("Готово: %s", stats)
    log.info("Реестр звонков: %s", manifest_path.resolve())
    return 1 if stats["errors"] else 0


if __name__ == "__main__":
    sys.exit(main())
