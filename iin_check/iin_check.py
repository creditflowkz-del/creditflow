#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Проверка контактов директоров по ИИН через API нашей базы — параллельно.

Python-версия скрипта из Apps Script (лист «work» в Check-contact):
  A — БИН (пустая ячейка = конец данных), C — ФИО директора,
  D — ИИН директора, E — контакт из базы (сюда пишем результат).

Что пишется в E — как раньше:
  телефоны через «; »        — нашлись;
  «—»                        — нормальный ответ ({"List…), но телефонов нет;
  пусто                      — ответ нестандартный или сервер так и не ответил
                               (ИИН запросится при следующем запуске).

Команды (из корня репозитория):
  python iin_check/iin_check.py run   --sheet --dry-run   # только посчитать, сколько ИИН к проверке
  python iin_check/iin_check.py run   --sheet --limit 20  # первый пробный прогон на 20 ИИН
  python iin_check/iin_check.py run   --sheet             # всё, что не проверено, прямо в таблицу
  python iin_check/iin_check.py bench --sheet             # тест скорости API: 1/3/6/10 запросов в секунду
  python iin_check/iin_check.py run   --file work.xlsx    # по выгрузке листа (xlsx/csv) → *_results.csv

Секреты — переменные окружения (или файл .env в корне репозитория, он в .gitignore):
  DB_API_URL, DB_API_TOKEN               — адрес и токен базы (обязательно)
  GOOGLE_SERVICE_ACCOUNT_JSON            — ключ сервисного аккаунта Google целиком (для --sheet)
    или GOOGLE_APPLICATION_CREDENTIALS   — путь к файлу ключа (для --sheet при запуске на своём компьютере)
  IIN_PARALLEL, IIN_RPS                  — необязательно: потоки и запросов/сек по умолчанию
Подробности — iin_check/README.md.
"""
from __future__ import annotations

import argparse
import asyncio
import base64
import csv
import io
import json
import math
import os
import re
import signal
import sys
import time
from collections import Counter, deque
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple
from urllib.parse import quote

HERE = Path(__file__).resolve().parent
REPO_ROOT = HERE.parent
OUT_DIR = HERE / "out"          # журналы и результаты (в .gitignore: там телефоны)

DEFAULT_SPREADSHEET_ID = "1gKOlge1_VVa9kv-RAfg-877mLXHufOkNkSLmH7SThPI"   # Check-contact
WORK_SHEET = "work"
CONTROL_SHEET = "control"
START_ROW = 2                   # строка 1 — шапка
COL_BIN, COL_IIN, COL_PHONE = 0, 3, 4   # A, D, E (с нуля)

DEFAULT_PARALLEL = 6            # одновременных запросов
DEFAULT_RPS = 6.0               # стартов запросов в секунду, суммарно на все потоки (0 = без ограничения)
HARD_MAX_PARALLEL = 50          # защита от опечатки
REQUEST_TIMEOUT = 60            # сек на один запрос

# Лесенка пауз при ошибке на один ИИН (сек): 5, 10, 20, 60, затем 4×60 — как в Apps Script.
RETRY_DELAYS = [5, 10, 20, 60, 60, 60, 60, 60]
SOFT_RETRIES = 2                # для прочих 4xx (кроме 401/403/408/429) — две попытки, без снижения скорости

# Автоснижение скорости: сразу — на явные признаки перегрузки (429, 503, 504, 408, таймаут/сеть);
# на прочие 5xx — только если их много среди последних ответов (единичная 500 по одному ИИН не тормозит всех).
OVERLOAD_CODES = (0, 408, 429, 503, 504)
ERR_WINDOW = 30                 # последних ответов в окне
ERR_WINDOW_MIN = 3              # и в нём не меньше 3 ошибок…
ERR_WINDOW_SHARE = 0.25         # …и не меньше 25%
RAMP_UP_AFTER = 20              # успешных ответов после снижения — и добавляем один поток обратно
BACKOFF_COOLDOWN = 5.0          # сек: после снижения скорости следующее снижение не раньше
PROGRESS_EVERY = 10.0           # сек между строками прогресса
SHEET_FLUSH_EVERY = 10.0        # сек между записями в таблицу
SHEET_FLUSH_BATCH = 200         # или раньше, если накопилось столько ИИН
ERR_TEXT_MAX = 5000             # обрезка ответа сервера в журнале ошибок

FOUND, EMPTY, NONSTD, GAVEUP = "found", "empty", "nonstd", "gaveup"


# ============================================================
#  Вывод
# ============================================================
_log_file = None


def log(msg: str) -> None:
    line = f"[{datetime.now().strftime('%H:%M:%S')}] {msg}"
    print(line, flush=True)
    if _log_file:
        _log_file.write(line + "\n")
        _log_file.flush()


def die(msg: str, code: int = 1) -> None:
    print(f"ОШИБКА: {msg}", file=sys.stderr, flush=True)
    sys.exit(code)


def mask_digits(text: str) -> str:
    """Для вывода в консоль: длинные числа (телефоны, ИИН) заменяем на #."""
    return re.sub(r"\d{6,}", lambda m: "#" * len(m.group()), text)


def plural_threads(n: int) -> str:
    """«до 1 потока», «до 3 потоков»."""
    return "потока" if n % 10 == 1 and n % 100 != 11 else "потоков"


def fmt_duration(sec: float) -> str:
    sec = int(round(sec))
    if sec < 60:
        return f"{sec} с"
    if sec < 3600:
        return f"{sec // 60} мин {sec % 60} с"
    return f"{sec // 3600} ч {sec % 3600 // 60} мин"


# ============================================================
#  Секреты и настройки
# ============================================================
def load_dotenv() -> None:
    """Читает .env (корень репозитория, папка скрипта, текущая папка). Переменные окружения важнее."""
    for p in dict.fromkeys([REPO_ROOT / ".env", HERE / ".env", Path.cwd() / ".env"]):
        if not p.is_file():
            continue
        for line in p.read_text(encoding="utf-8-sig").splitlines():
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            k = k.strip()
            if k.startswith("export "):
                k = k[len("export "):].strip()
            v = v.strip()
            if len(v) >= 2 and v[0] == v[-1] and v[0] in "'\"":
                v = v[1:-1]
            os.environ.setdefault(k, v)


@dataclass
class ApiConfig:
    url: str
    token: str


def api_config() -> ApiConfig:
    url = os.environ.get("DB_API_URL", "").strip()
    token = os.environ.get("DB_API_TOKEN", "").strip()
    missing = [n for n, v in (("DB_API_URL", url), ("DB_API_TOKEN", token)) if not v]
    if missing:
        die("не заданы " + ", ".join(missing) + ". Добавьте их в переменные окружения "
            "(облачная среда Claude Code: меню среды → Edit → Environment variables) "
            "или в файл .env в корне репозитория. См. iin_check/README.md.")
    return ApiConfig(url, token)


def env_number(name: str, default: float) -> float:
    raw = os.environ.get(name, "").strip()
    try:
        return float(raw) if raw else default
    except ValueError:
        die(f"{name}={raw!r} — не число")
    return default


# ============================================================
#  Разбор ответа базы (перенесено из Apps Script один в один)
# ============================================================
def is_list_response(text: Optional[str]) -> bool:
    return text is not None and str(text).strip().startswith('{"List')


def contains_not_enough(text: Optional[str]) -> bool:
    return text is not None and "There is not enough" in str(text)


def _js_str(v: Any) -> str:
    """String(v) как в JavaScript — чтобы телефоны-числа выглядели так же, как в Apps Script."""
    if isinstance(v, bool):
        return "true" if v else "false"
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def extract_phones(obj: Any, out: Optional[list] = None) -> list:
    """Все значения из ключей, в названии которых есть «phone» (без учёта регистра), на любой глубине."""
    if out is None:
        out = []
    if isinstance(obj, list):
        for x in obj:
            extract_phones(x, out)
    elif isinstance(obj, dict):
        for k, v in obj.items():
            if "phone" in str(k).lower():
                if v is not None and not isinstance(v, (dict, list)):
                    is_zero = isinstance(v, (int, float)) and not isinstance(v, bool) and v == 0
                    if v != "" and not is_zero:
                        out.append(v)
                else:
                    extract_phones(v, out)
            else:
                extract_phones(v, out)
    return out


_PHONE_JUNK = re.compile(r"[+\-()\s,]")


def clean_phone(phone: Any) -> str:
    return _PHONE_JUNK.sub("", _js_str(phone))


def result_to_cell(text: str) -> Optional[str]:
    """Что записать в E по успешному (2xx) ответу: телефоны, «—» или None (ответ нестандартный)."""
    phones = ""
    try:
        data = json.loads(text)
        parts: List[str] = []
        for p in extract_phones(data):
            parts.extend(_js_str(p).split(","))
        clean = [c for c in (clean_phone(x) for x in parts) if c]
        phones = "; ".join(dict.fromkeys(clean))      # уникальные, порядок сохраняется
    except (ValueError, TypeError, RecursionError):
        phones = ""
    if phones:
        return phones
    if is_list_response(text):
        return "—"
    return None


# ============================================================
#  ИИН и план проверки
# ============================================================
_IIN_RE = re.compile(r"\d{12}")


def norm_iin(raw: Any, pad_text: bool = False) -> Optional[str]:
    """12 цифр или None. ИИН может начинаться с 0 (родившиеся в 2000-х): у числовой ячейки
    ведущий ноль теряется — восстанавливаем. Для текста — только если pad_text (выгрузка CSV)."""
    if raw is None or isinstance(raw, bool):
        return None
    if isinstance(raw, (int, float)):
        if isinstance(raw, float) and (not math.isfinite(raw) or not raw.is_integer()):
            return None
        s = str(int(raw))
        if len(s) == 11:
            s = "0" + s
    else:
        s = re.sub(r"\s", "", str(raw))
        if re.fullmatch(r"\d{11,12}\.0", s):        # «123456789012.0» из выгрузок
            s = s[:-2]
        if pad_text and re.fullmatch(r"\d{11}", s):
            s = "0" + s
    return s if _IIN_RE.fullmatch(s) else None


def is_blank(v: Any) -> bool:
    return v is None or v == ""


@dataclass
class Item:
    iin: str
    rows: List[int]
    attempt: int = 0


@dataclass
class Plan:
    items: List[Item]
    first_row: int
    end_row: int            # последняя строка с данными (до первой пустой A)
    data_rows: int = 0      # строк с БИН в диапазоне
    filled: int = 0         # E уже заполнен — пропускаем
    bad_iin: int = 0        # в D не 12 цифр — пропускаем
    skipped_done: int = 0   # ИИН уже есть в results.csv (режим --file)

    @property
    def rows_to_check(self) -> int:
        return sum(len(i.rows) for i in self.items)


def build_plan(rows: Iterable[Tuple[int, Any, Any, Any]], first_row: int, pad_text: bool) -> Plan:
    """rows: (номер строки, A, D, E). Останавливаемся на первой пустой A — как в Apps Script.
    Одинаковые ИИН запрашиваем один раз и пишем во все их строки."""
    plan = Plan(items=[], first_row=first_row, end_row=first_row - 1)
    by_iin: Dict[str, Item] = {}
    for rownum, a, d, e in rows:
        if is_blank(a):
            break
        plan.end_row = rownum
        plan.data_rows += 1
        if not is_blank(e):
            plan.filled += 1
            continue
        iin = norm_iin(d, pad_text)
        if not iin:
            plan.bad_iin += 1
            continue
        if iin in by_iin:
            by_iin[iin].rows.append(rownum)
        else:
            by_iin[iin] = Item(iin, [rownum])
            plan.items.append(by_iin[iin])
    return plan


def print_plan(plan: Plan, where: str) -> None:
    log(f"Источник: {where}")
    if plan.data_rows == 0:
        log(f"Нет данных (БИН) начиная со строки {plan.first_row}.")
        return
    log(f"Строки {plan.first_row}–{plan.end_row}: с БИН {plan.data_rows}, E уже заполнен {plan.filled}, "
        f"ИИН не 12 цифр {plan.bad_iin}" + (f", уже в results {plan.skipped_done}" if plan.skipped_done else ""))
    log(f"К проверке: {len(plan.items)} уникальных ИИН ({plan.rows_to_check} строк)")


# ============================================================
#  Google Sheets (сервисный аккаунт)
# ============================================================
class SheetsError(Exception):
    pass


class SheetsClient:
    SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]

    def __init__(self, spreadsheet_id: str):
        try:
            from google.oauth2 import service_account
            from google.auth.transport.requests import AuthorizedSession
        except ImportError:
            die("нет библиотеки google-auth. Установите: pip install -r iin_check/requirements.txt")
        raw = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
        path = os.environ.get("GOOGLE_APPLICATION_CREDENTIALS", "").strip()
        try:
            if raw:
                if not raw.startswith("{"):                      # допускаем ключ в base64
                    raw = base64.b64decode(raw).decode("utf-8")
                creds = service_account.Credentials.from_service_account_info(json.loads(raw), scopes=self.SCOPES)
            elif path:
                creds = service_account.Credentials.from_service_account_file(path, scopes=self.SCOPES)
            else:
                die("для --sheet нужен ключ сервисного аккаунта Google: переменная GOOGLE_SERVICE_ACCOUNT_JSON "
                    "(содержимое JSON-ключа) или GOOGLE_APPLICATION_CREDENTIALS (путь к файлу). "
                    "Без ключа используйте --file. См. iin_check/README.md.")
        except SystemExit:
            raise
        except Exception as e:
            die(f"не удалось прочитать ключ сервисного аккаунта: {type(e).__name__}: {e}")
        self.email = creds.service_account_email
        self.session = AuthorizedSession(creds)
        self.spreadsheet_id = spreadsheet_id
        self.base = f"https://sheets.googleapis.com/v4/spreadsheets/{spreadsheet_id}"

    def _request(self, method: str, url: str, **kw) -> dict:
        delays = [2, 4, 8, 16, 32]
        for attempt in range(len(delays) + 1):
            try:
                r = self.session.request(method, url, timeout=60, **kw)
            except Exception as e:                                  # сеть
                if attempt == len(delays):
                    raise SheetsError(f"сеть: {type(e).__name__}: {e}")
                time.sleep(delays[attempt])
                continue
            if r.status_code in (429, 500, 502, 503, 504) and attempt < len(delays):
                time.sleep(delays[attempt])
                continue
            if r.status_code in (403, 404):
                raise SheetsError(
                    f"HTTP {r.status_code}: нет доступа к таблице {self.spreadsheet_id}. Откройте таблицу → "
                    f"«Настройки доступа» и добавьте {self.email} с правами редактора. Ответ: {r.text[:300]}")
            if r.status_code >= 300:
                raise SheetsError(f"HTTP {r.status_code}: {r.text[:500]}")
            return r.json()
        raise SheetsError("не удалось выполнить запрос")

    def sheet_titles(self) -> List[str]:
        data = self._request("GET", self.base, params={"fields": "sheets.properties.title"})
        return [s["properties"]["title"] for s in data.get("sheets", [])]

    def get(self, a1: str) -> List[list]:
        data = self._request("GET", f"{self.base}/values/{quote(a1, safe='')}",
                             params={"valueRenderOption": "UNFORMATTED_VALUE", "majorDimension": "ROWS"})
        return data.get("values", [])

    def batch_update(self, data: List[dict]) -> None:
        # RAW — значения пишутся как текст, без разбора: телефоны не превратятся в числа/формулы.
        self._request("POST", f"{self.base}/values:batchUpdate", json={"valueInputOption": "RAW", "data": data})


def q(sheet: str) -> str:
    return "'" + sheet.replace("'", "''") + "'"


def read_sheet_plan(client: SheetsClient, start_row: int) -> Plan:
    values = client.get(f"{q(WORK_SHEET)}!A{start_row}:E")

    def gen():
        for i, r in enumerate(values):
            r = list(r) + [""] * (5 - len(r))
            yield start_row + i, r[COL_BIN], r[COL_IIN], r[COL_PHONE]
        yield start_row + len(values), "", "", ""          # конец данных
    return build_plan(gen(), start_row, pad_text=False)


# ============================================================
#  Куда пишем результаты
# ============================================================
class Sink:
    def add(self, item: Item, status: str, cell: Optional[str]) -> None:
        raise NotImplementedError

    def wants_flush(self) -> bool:
        return False

    async def flush(self, status_text: str = "") -> None:
        return None

    async def close(self, status_text: str = "") -> None:
        await self.flush(status_text)

    def summary(self) -> str:
        return ""


class CsvJournal(Sink):
    """results.csv: строка на каждую строку листа. Пишется сразу — оплаченные ответы не теряются."""
    FIELDS = ["row", "iin", "result", "status", "time"]

    def __init__(self, path: Path):
        self.path = path
        self.f = None
        self.w = None

    def _open(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        new = not self.path.exists() or self.path.stat().st_size == 0
        self.f = open(self.path, "a", newline="", encoding="utf-8-sig" if new else "utf-8")
        self.w = csv.writer(self.f)
        if new:
            self.w.writerow(self.FIELDS)

    def add(self, item: Item, status: str, cell: Optional[str]) -> None:
        if self.f is None:
            self._open()
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        for r in item.rows:
            self.w.writerow([r, item.iin, cell or "", status, ts])
        self.f.flush()

    async def close(self, status_text: str = "") -> None:
        if self.f is not None:
            self.f.close()
            self.f = None

    @staticmethod
    def done_iins(path: Path) -> set:
        """ИИН, по которым в файле уже есть окончательный ответ (телефоны или «—»)."""
        done = set()
        if not path.is_file():
            return done
        with open(path, newline="", encoding="utf-8-sig") as f:
            for rec in csv.DictReader(f):
                if rec.get("status") in (FOUND, EMPTY) and rec.get("iin"):
                    done.add(rec["iin"])
        return done


class SheetSink(Sink):
    """Пишет E прямо в таблицу пачками. Перед записью перечитывает D:E и пишет только в строки,
    где ИИН совпадает, а E всё ещё пуст: вставка/удаление строк во время прогона и ручные правки
    не приведут к записи не туда."""

    def __init__(self, client: SheetsClient, start_row: int, has_control: bool):
        self.client = client
        self.start_row = start_row
        self.has_control = has_control
        self.buf: Dict[str, str] = {}
        self.last_flush = time.monotonic()
        self.written_rows = 0
        self.not_written = 0
        self.failures = 0
        self._busy = False

    def add(self, item: Item, status: str, cell: Optional[str]) -> None:
        if cell is not None:
            self.buf[item.iin] = cell

    def wants_flush(self) -> bool:
        return bool(self.buf) and (len(self.buf) >= SHEET_FLUSH_BATCH
                                   or time.monotonic() - self.last_flush >= SHEET_FLUSH_EVERY)

    async def flush(self, status_text: str = "") -> None:
        if self._busy or (not self.buf and not status_text):
            return
        self._busy = True
        batch = dict(self.buf)
        try:
            written, missed = await asyncio.to_thread(self._write, batch, status_text)
            for k in batch:
                self.buf.pop(k, None)
            self.written_rows += written
            self.not_written += missed
            self.failures = 0
        except Exception as e:
            self.failures += 1
            log(f"Не удалось записать в таблицу ({type(e).__name__}: {e}). Повторю позже; "
                f"всё уже сохранено в локальном журнале.")
        finally:
            self.last_flush = time.monotonic()
            self._busy = False

    def _write(self, batch: Dict[str, str], status_text: str) -> Tuple[int, int]:
        data = []
        hit = set()
        if batch:
            values = self.client.get(f"{q(WORK_SHEET)}!D{self.start_row}:E")
            for i, r in enumerate(values):
                d = r[0] if len(r) > 0 else ""
                e = r[1] if len(r) > 1 else ""
                if not is_blank(e):
                    continue
                iin = norm_iin(d)
                if iin in batch:
                    row = self.start_row + i
                    data.append({"range": f"{q(WORK_SHEET)}!E{row}", "values": [[batch[iin]]]})
                    hit.add(iin)
        written = len(data)
        if status_text and self.has_control:
            data.append({"range": f"{q(CONTROL_SHEET)}!A2", "values": [[status_text]]})
        if data:
            self.client.batch_update(data)
        return written, len(set(batch) - hit)

    async def close(self, status_text: str = "") -> None:
        for attempt in range(4):
            await self.flush(status_text)
            if not self.buf:
                return
            await asyncio.sleep(5 * (attempt + 1))
        log(f"ВНИМАНИЕ: {len(self.buf)} результатов не записаны в таблицу — они есть в локальном журнале.")

    def summary(self) -> str:
        s = f"записано в таблицу: {self.written_rows} строк"
        if self.not_written:
            s += f"; не записано {self.not_written} ИИН (строку успели заполнить или переместить)"
        return s


# ============================================================
#  Сеть: параллельные запросы с ограничением скорости
# ============================================================
@dataclass
class Response:
    code: int               # 0 — сетевая ошибка/таймаут
    text: str
    ms: float
    retry_after: Optional[float] = None


class Pacer:
    """Не больше rps стартов запросов в секунду на все потоки, равномерно (0 = без ограничения)."""

    def __init__(self, rps: float):
        self.rps = rps
        self._next = 0.0

    async def wait(self) -> None:
        if self.rps <= 0:
            return
        now = time.monotonic()
        t = max(now, self._next)
        self._next = t + 1.0 / self.rps
        if t > now:
            await asyncio.sleep(t - now)


def parse_retry_after(v: Optional[str]) -> Optional[float]:
    if not v:
        return None
    try:
        return max(0.0, float(v))
    except ValueError:
        return None


@dataclass
class Stats:
    total: int = 0
    found: int = 0
    empty: int = 0
    nonstd: int = 0
    gaveup: int = 0
    sent: int = 0
    errors: Counter = field(default_factory=Counter)
    latencies: List[float] = field(default_factory=list)
    started: float = field(default_factory=time.monotonic)
    finished: Optional[float] = None

    @property
    def done(self) -> int:
        return self.found + self.empty + self.nonstd + self.gaveup

    @property
    def elapsed(self) -> float:
        return (self.finished or time.monotonic()) - self.started

    def errors_text(self) -> str:
        if not self.errors:
            return "нет"
        return ", ".join(f"{'сеть/таймаут' if c == 0 else 'HTTP ' + str(c)}×{n}"
                         for c, n in sorted(self.errors.items()))


class Engine:
    def __init__(self, api: ApiConfig, sinks: List[Sink], parallel: int, rps: float,
                 adaptive: bool = True, ladder: Optional[List[float]] = None, error_log: Optional[Path] = None):
        self.api = api
        self.sinks = sinks
        self.parallel_max = parallel
        self.level = parallel
        self.rps_max = rps
        self.pacer = Pacer(rps)
        self.adaptive = adaptive
        self.ladder = RETRY_DELAYS if ladder is None else ladder
        self.error_log = error_log
        self.stats = Stats()
        self.stopping = False
        self.stop_reason: Optional[str] = None      # funds | auth | user
        self.stop_item: Optional[Item] = None
        self.stop_text = ""
        self.retry_waiting = 0
        self.fetching = 0
        self.max_fetching = 0
        self.outstanding = 0
        self.ok_since_backoff = 0
        self.window: deque = deque(maxlen=ERR_WINDOW)   # 1 — ошибка сервера, 0 — успешный ответ
        self.last_backoff = 0.0
        self.shown_errors: set = set()
        self.all_done = asyncio.Event()
        self.error_log_used = False

    # ---------- управление скоростью ----------
    def _set_level(self, level: int) -> None:
        self.level = level
        if self.rps_max > 0:
            self.pacer.rps = self.rps_max * level / self.parallel_max

    def _on_server_error(self, code: int) -> None:
        self.window.append(1)
        errs = sum(self.window)
        if code in OVERLOAD_CODES or (errs >= ERR_WINDOW_MIN and errs / len(self.window) >= ERR_WINDOW_SHARE):
            self._backoff(code)

    def _backoff(self, code: int) -> None:
        self.ok_since_backoff = 0
        if not self.adaptive:
            return
        now = time.monotonic()
        if now - self.last_backoff < BACKOFF_COOLDOWN:
            return
        self.last_backoff = now
        self.window.clear()
        new = max(1, self.level // 2)
        if new < self.level:
            self._set_level(new)
            why = "сеть/таймаут" if code == 0 else f"HTTP {code}"
            log(f"Сервер не справляется ({why}) — снижаю до {new} {plural_threads(new)}")

    def _success_tick(self) -> None:
        self.window.append(0)
        self.ok_since_backoff += 1
        if self.adaptive and self.level < self.parallel_max and self.ok_since_backoff >= RAMP_UP_AFTER:
            self._set_level(self.level + 1)
            self.ok_since_backoff = 0

    def request_stop(self, reason: str = "user") -> None:
        if not self.stopping:
            self.stopping = True
            self.stop_reason = reason
            if reason == "user":
                log("Остановка: доделываю запросы, которые уже в пути, и сохраняю результаты…")
            self.all_done.set()

    # ---------- запрос ----------
    async def _fetch(self, iin: str) -> Response:
        payload = {"token": self.api.token, "request": iin, "limit": 100, "lang": "ru"}
        t0 = time.monotonic()
        try:
            async with self.session.post(self.api.url, json=payload) as r:
                body = await r.read()
                text = body.decode(r.charset or "utf-8", errors="replace")
                return Response(r.status, text, (time.monotonic() - t0) * 1000,
                                parse_retry_after(r.headers.get("Retry-After")))
        except asyncio.CancelledError:
            raise
        except Exception as e:
            return Response(0, f"Ошибка запроса: {type(e).__name__}: {e}", (time.monotonic() - t0) * 1000)

    # ---------- разбор ответа ----------
    def _log_error(self, item: Item, resp: Response, kind: str) -> None:
        text = resp.text.replace(self.api.token, "***") if self.api.token else resp.text
        if self.error_log:
            self.error_log_used = True
            with open(self.error_log, "a", encoding="utf-8") as f:
                f.write(json.dumps({"time": datetime.now().isoformat(timespec="seconds"), "kind": kind,
                                    "rows": item.rows, "iin": item.iin, "code": resp.code,
                                    "attempt": item.attempt, "text": text[:ERR_TEXT_MAX]},
                                   ensure_ascii=False) + "\n")
        key = (kind, resp.code)
        if key not in self.shown_errors:            # в консоль — первый случай каждого вида, без цифр
            self.shown_errors.add(key)
            what = "нестандартный ответ" if kind == NONSTD else (
                "сеть/таймаут" if resp.code == 0 else f"HTTP {resp.code}")
            log(f"Первый случай «{what}» (строка {item.rows[0]}): {mask_digits(text[:300])!r}")

    def _finish(self, item: Item, status: str, cell: Optional[str]) -> None:
        for s in self.sinks:
            s.add(item, status, cell)
        self.outstanding -= 1
        if self.outstanding <= 0:
            self.all_done.set()

    def _requeue(self, item: Item) -> None:
        self.retry_waiting -= 1
        if not self.stopping:
            self.queue.put_nowait(item)

    def _handle(self, item: Item, resp: Response) -> None:
        st = self.stats
        st.sent += 1
        st.latencies.append(resp.ms)

        if contains_not_enough(resp.text):
            if not self.stopping:
                self.stop_item, self.stop_text = item, resp.text
            self.request_stop("funds")
            return

        code = resp.code
        if not (200 <= code < 300):
            st.errors[code] += 1
            self._log_error(item, resp, "error")
            if code in (401, 403):
                if not self.stopping:
                    self.stop_item, self.stop_text = item, resp.text
                self.request_stop("auth")
                return
            hard = code in OVERLOAD_CODES or code >= 500
            if hard:
                self._on_server_error(code)
            limit = len(self.ladder) if hard else min(SOFT_RETRIES, len(self.ladder))
            if item.attempt < limit and not self.stopping:
                delay = self.ladder[item.attempt]
                if resp.retry_after is not None:
                    delay = max(delay, min(resp.retry_after, 300))
                item.attempt += 1
                self.retry_waiting += 1
                asyncio.get_running_loop().call_later(delay, self._requeue, item)
            else:
                st.gaveup += 1
                self._finish(item, GAVEUP, None)
            return

        self._success_tick()
        cell = result_to_cell(resp.text)
        if cell is None:
            st.nonstd += 1
            self._log_error(item, resp, NONSTD)
            self._finish(item, NONSTD, None)
        elif cell == "—":
            st.empty += 1
            self._finish(item, EMPTY, cell)
        else:
            st.found += 1
            self._finish(item, FOUND, cell)

    # ---------- потоки ----------
    async def _worker(self, idx: int) -> None:
        while not self.stopping:
            if idx >= self.level:                    # поток «припаркован» после снижения скорости
                await asyncio.sleep(0.5)
                continue
            item = await self.queue.get()
            if self.stopping:
                break
            await self.pacer.wait()
            if self.stopping:
                break
            self.fetching += 1
            self.max_fetching = max(self.max_fetching, self.fetching)
            try:
                resp = await self._fetch(item.iin)
            finally:
                self.fetching -= 1
            self._handle(item, resp)

    def progress_text(self) -> str:
        st = self.stats
        el = st.elapsed
        rate = st.sent / el if el > 0 else 0.0
        left = max(self.outstanding, 0)
        done_rate = st.done / el if el > 0 else 0.0
        eta = fmt_duration(left / done_rate) if done_rate > 0 and left else "—"
        return (f"готово {st.done}/{st.total} | найдено {st.found}, без тел. {st.empty}, нестанд. {st.nonstd}, "
                f"пропущено {st.gaveup} | ошибок {sum(st.errors.values())}, ждут повтора {self.retry_waiting} | "
                f"потоков {self.level}, {rate:.1f} зап/с | осталось ~{eta}")

    async def _ticker(self, quiet: bool) -> None:
        last_progress = time.monotonic()
        while not self._ticker_stop:
            await asyncio.sleep(1)
            for s in self.sinks:
                if s.wants_flush():
                    await s.flush("Python: " + self.progress_text())
            if not quiet and time.monotonic() - last_progress >= PROGRESS_EVERY:
                last_progress = time.monotonic()
                log(self.progress_text())

    async def run(self, items: List[Item], quiet: bool = False) -> Stats:
        import aiohttp

        self.queue: asyncio.Queue = asyncio.Queue()
        for it in items:
            self.queue.put_nowait(it)
        self.outstanding = len(items)
        self.stats = Stats(total=len(items))
        if not items:
            self.stats.finished = time.monotonic()
            return self.stats

        timeout = aiohttp.ClientTimeout(total=REQUEST_TIMEOUT)
        connector = aiohttp.TCPConnector(limit=self.parallel_max + 2, ttl_dns_cache=300)
        # trust_env — чтобы работали HTTPS_PROXY и сертификаты прокси в облачной среде.
        async with aiohttp.ClientSession(timeout=timeout, connector=connector, trust_env=True) as session:
            self.session = session
            self._ticker_stop = False
            workers = [asyncio.create_task(self._worker(i)) for i in range(self.parallel_max)]
            ticker = asyncio.create_task(self._ticker(quiet))
            await self.all_done.wait()
            # Запросы, которые уже в пути, оплачены — дожидаемся их и записываем.
            deadline = time.monotonic() + REQUEST_TIMEOUT + 5
            while self.fetching and time.monotonic() < deadline:
                await asyncio.sleep(0.1)
            self.stopping = True
            for t in workers:
                t.cancel()
            await asyncio.gather(*workers, return_exceptions=True)
            self._ticker_stop = True
            await ticker
        self.stats.finished = time.monotonic()
        return self.stats


def install_signal_handlers(engine: Engine) -> None:
    loop = asyncio.get_running_loop()
    for sig in (signal.SIGINT, signal.SIGTERM):
        try:
            loop.add_signal_handler(sig, engine.request_stop, "user")
        except (NotImplementedError, RuntimeError, ValueError):   # Windows
            pass


# ============================================================
#  Подготовка источника
# ============================================================
@dataclass
class Setup:
    plan: Plan
    sinks: List[Sink]
    where: str
    main_out: Path


def read_file_rows(path: Path, start_row: int) -> Tuple[List[Tuple[int, Any, Any, Any]], bool, str]:
    """Возвращает (строки, pad_text, описание). Форматы:
       - xlsx/xlsm — выгрузка листа: лист «work» (или первый), колонки A–E;
       - csv с колонкой iin (и, по желанию, row) — готовый список на проверку;
       - csv без такой колонки — выгрузка листа, колонки A–E, строка 1 — шапка."""
    suffix = path.suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb[WORK_SHEET] if WORK_SHEET in wb.sheetnames else wb.worksheets[0]
        rows = []
        for i, r in enumerate(ws.iter_rows(min_row=start_row, max_col=5, values_only=True), start=start_row):
            r = list(r) + [None] * (5 - len(r))
            rows.append((i, r[COL_BIN], r[COL_IIN], r[COL_PHONE]))
        rows.append((start_row + len(rows), None, None, None))
        wb.close()
        return rows, False, f"{path} (лист «{ws.title}»)"

    text = path.read_text(encoding="utf-8-sig")
    try:
        dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t")
    except csv.Error:
        dialect = csv.excel
    table = list(csv.reader(io.StringIO(text), dialect))
    if not table:
        return [], True, str(path)
    header = [h.strip().lower() for h in table[0]]
    if "iin" in header or "иин" in header:
        ii = header.index("iin") if "iin" in header else header.index("иин")
        ri = header.index("row") if "row" in header else None
        rows = []
        for n, rec in enumerate(table[1:], start=2):
            if not any(c.strip() for c in rec):
                continue
            iin = rec[ii] if ii < len(rec) else ""
            row = int(rec[ri]) if ri is not None and ri < len(rec) and rec[ri].strip().isdigit() else n
            rows.append((row, "x", iin, ""))
        rows.append((0, None, None, None))
        return rows, True, f"{path} (список ИИН)"
    rows = []
    for n, rec in enumerate(table[start_row - 1:], start=start_row):
        rec = list(rec) + [""] * (5 - len(rec))
        rows.append((n, rec[COL_BIN], rec[COL_IIN], rec[COL_PHONE]))
    rows.append((start_row + len(rows), "", "", ""))
    return rows, True, f"{path} (выгрузка листа)"


def prepare(args: argparse.Namespace, ts: str) -> Setup:
    if args.sheet:
        client = SheetsClient(args.spreadsheet)
        try:
            titles = client.sheet_titles()
            if WORK_SHEET not in titles:
                die(f"в таблице нет листа «{WORK_SHEET}». Листы: {', '.join(titles)}")
            plan = read_sheet_plan(client, args.start_row)
        except SheetsError as e:
            die(str(e))
        journal_path = OUT_DIR / f"results_{ts}.csv"
        sinks: List[Sink] = [SheetSink(client, args.start_row, CONTROL_SHEET in titles),
                             CsvJournal(journal_path)]
        where = f"Google-таблица {args.spreadsheet}, лист «{WORK_SHEET}» (доступ: {client.email})"
        return Setup(plan, sinks, where, journal_path)

    path = Path(args.file).expanduser()
    if not path.is_file():
        die(f"файл не найден: {path}")
    rows, pad_text, where = read_file_rows(path, args.start_row)
    plan = build_plan(rows, args.start_row, pad_text)
    out = Path(args.out).expanduser() if args.out else OUT_DIR / f"{path.stem}_results.csv"
    done = CsvJournal.done_iins(out)
    if done:
        before = len(plan.items)
        plan.items = [it for it in plan.items if it.iin not in done]
        plan.skipped_done = before - len(plan.items)
    return Setup(plan, [CsvJournal(out)], where, out)


def open_run_log(ts: str, kind: str) -> Path:
    global _log_file
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    path = OUT_DIR / f"{kind}_{ts}.log"
    _log_file = open(path, "a", encoding="utf-8")
    return path


def stop_message(engine: Engine) -> str:
    it = engine.stop_item
    where = f" (строка {it.rows[0]})" if it else ""
    text = mask_digits(engine.stop_text[:500]) if engine.stop_text else ""
    if engine.stop_reason == "funds":
        return f"ОСТАНОВЛЕНО: недостаточно средств/лимита на балансе{where}. Ответ сервера: {text}"
    if engine.stop_reason == "auth":
        return f"ОСТАНОВЛЕНО: сервер отклонил токен (HTTP 401/403){where}. Проверьте DB_API_TOKEN. Ответ: {text}"
    if engine.stop_reason == "user":
        return "ОСТАНОВЛЕНО пользователем. Непроверенные ИИН запросятся при следующем запуске."
    return ""


# ============================================================
#  Команды
# ============================================================
async def cmd_run(args: argparse.Namespace) -> int:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_path = open_run_log(ts, "run")
    setup = prepare(args, ts)
    print_plan(setup.plan, setup.where)
    items = setup.plan.items[: args.limit] if args.limit else setup.plan.items
    if args.limit and len(items) < len(setup.plan.items):
        log(f"Ограничение --limit {args.limit}: проверю {len(items)} ИИН")
    if args.dry_run or not items:
        for s in setup.sinks:
            await s.close()
        log("Запросов не было (--dry-run)." if args.dry_run else "Проверять нечего.")
        return 0

    api = api_config()
    parallel, rps = args.parallel, args.rps
    log(f"Старт: до {parallel} потоков, " + (f"не более {rps:g} запросов/сек" if rps > 0 else "без ограничения запросов/сек")
        + ("" if not args.no_adaptive else ", без автоснижения"))
    engine = Engine(api, setup.sinks, parallel, rps, adaptive=not args.no_adaptive,
                    error_log=OUT_DIR / f"errors_{ts}.jsonl")
    install_signal_handlers(engine)
    st = await engine.run(items)

    short = {"funds": "ОСТАНОВЛЕНО — недостаточно средств/лимита.", "auth": "ОСТАНОВЛЕНО — токен отклонён.",
             "user": "Остановлено пользователем."}.get(engine.stop_reason or "", "Готово.")
    status = f"Python {datetime.now().strftime('%d.%m %H:%M')}: {short} {engine.progress_text()}"
    for s in setup.sinks:
        await s.close(status)

    plan_rows = sum(len(i.rows) for i in items)
    log("=" * 70)
    if engine.stop_reason:
        log(stop_message(engine))
    rate = st.sent / st.elapsed if st.elapsed > 0 else 0
    log(f"Итог: обработано {st.done} из {len(items)} ИИН ({plan_rows} строк в плане) за {fmt_duration(st.elapsed)}, "
        f"запросов {st.sent} ({rate:.1f}/с)")
    log(f"  найден телефон: {st.found}, без телефона («—»): {st.empty}, нестандартный ответ: {st.nonstd}, "
        f"пропущено после всех повторов: {st.gaveup}")
    if st.latencies:
        lat = sorted(st.latencies)
        log(f"  время ответа: медиана {percentile(lat, 0.5):.0f} мс, 95% {percentile(lat, 0.95):.0f} мс")
    log(f"  ошибки: {st.errors_text()}")
    for s in setup.sinks:
        if s.summary():
            log("  " + s.summary())
    log(f"Результаты: {setup.main_out}")
    log(f"Журнал: {log_path}" + (f"; ответы с ошибками: {engine.error_log}" if engine.error_log_used else ""))
    return {"funds": 2, "auth": 3, "user": 130}.get(engine.stop_reason or "", 0)


def percentile(sorted_vals: List[float], p: float) -> float:
    if not sorted_vals:
        return 0.0
    k = min(len(sorted_vals) - 1, max(0, int(math.ceil(p * len(sorted_vals))) - 1))
    return sorted_vals[k]


async def cmd_bench(args: argparse.Namespace) -> int:
    """Уровень N = N потоков, каждый ~1 запрос в секунду (то есть N запросов/сек), ~--seconds секунд.
    Одновременно в пути разрешаем до 2N запросов — чтобы медленные ответы (до ~2 с) не занижали темп.
    Поднимаемся, пока сервер не начнёт отвечать 429/503/504/таймаутами или ошибок не станет 10%+."""
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_path = open_run_log(ts, "bench")
    setup = prepare(args, ts)
    print_plan(setup.plan, setup.where)
    try:
        levels = [int(x) for x in args.levels.split(",") if x.strip()]
    except ValueError:
        levels = []
    if not levels or any(l < 1 or 2 * l > HARD_MAX_PARALLEL for l in levels):
        die(f"--levels: числа от 1 до {HARD_MAX_PARALLEL // 2} через запятую")
    per = {l: max(5, math.ceil(l * args.seconds)) for l in levels}
    need = sum(per.values())
    pool = list(setup.plan.items)
    if not pool:
        for s in setup.sinks:
            await s.close()
        log("Нет непроверенных ИИН — тестировать не на чем.")
        return 0
    if len(pool) < need:
        log(f"Непроверенных ИИН {len(pool)} — меньше, чем нужно для полного теста ({need}); тест будет короче.")
    api = api_config()
    log(f"Тест скорости: уровни {', '.join(f'{l} зап/с' for l in levels)} по ~{args.seconds:g} с, "
        f"до {min(need, len(pool))} платных запросов по реальным непроверенным строкам.")
    log("Ответы записываются как при обычном прогоне — запросы не пропадают. Внутри теста повторов нет: "
        "ИИН с ошибкой останутся на обычный прогон.")

    results = []
    stopped: Optional[Engine] = None
    for li, level in enumerate(levels):
        batch, pool = pool[:per[level]], pool[per[level]:]
        if not batch:
            break
        eng = Engine(api, setup.sinks, min(2 * level, HARD_MAX_PARALLEL), float(level), adaptive=False,
                     ladder=[], error_log=OUT_DIR / f"errors_{ts}.jsonl")
        install_signal_handlers(eng)
        st = await eng.run(batch, quiet=True)
        lat = sorted(st.latencies)
        overload = sum(n for c, n in st.errors.items() if c in OVERLOAD_CODES)
        errors = sum(st.errors.values())
        res = {"level": level, "sent": st.sent, "wall": st.elapsed,
               "rps": st.sent / st.elapsed if st.elapsed > 0 else 0.0,
               "p50": percentile(lat, 0.5), "p95": percentile(lat, 0.95), "max": lat[-1] if lat else 0.0,
               "inflight": eng.max_fetching, "errors": errors, "overload": overload}
        results.append(res)
        log(f"{level:>2} зап/с: {res['sent']:>3} запросов за {res['wall']:.1f} с → факт {res['rps']:.2f} зап/с; "
            f"ответ медиана {res['p50']:.0f} мс, 95% {res['p95']:.0f} мс, макс {res['max']:.0f} мс; "
            f"одновременно до {res['inflight']}; ошибок {errors} ({st.errors_text()})")
        if eng.stop_reason:
            stopped = eng
            break
        if overload or (res["sent"] and errors / res["sent"] >= 0.1):
            log("Сервер начал отказывать (429/503/таймауты или 10%+ ошибок) — выше не поднимаемся, потолок найден.")
            break
        if li < len(levels) - 1:
            await asyncio.sleep(3)

    for s in setup.sinks:
        await s.close("Python: тест скорости API завершён")

    log("=" * 70)
    if stopped:
        log(stop_message(stopped))
    clean = [r for r in results if r["sent"] and r["overload"] == 0 and r["errors"] / r["sent"] < 0.1]
    if clean:
        best = max(clean, key=lambda r: r["level"])
        rps = best["level"]
        parallel = min(HARD_MAX_PARALLEL, max(rps, math.ceil(rps * best["p95"] / 1000 * 1.3)))
        real = min(best["rps"], float(rps)) or float(rps)
        log(f"Рекомендация: --parallel {parallel} --rps {rps}  "
            f"(≈{real:.1f} ИИН/с, 1000 ИИН ≈ {fmt_duration(1000 / real)})")
        if best["rps"] < 0.8 * rps:
            log(f"Факт {best['rps']:.1f} зап/с ниже заданных {rps}: сервер отвечает медленно — "
                f"при обычном прогоне это покроет --parallel {parallel}.")
        if best is results[-1] and not stopped and best["level"] == max(levels):
            nxt = [best["level"] + d for d in (5, 10, 15) if 2 * (best["level"] + d) <= HARD_MAX_PARALLEL]
            if nxt:
                log("Ошибок нет даже на максимальном уровне — можно проверить выше: --levels "
                    + ",".join(str(x) for x in nxt))
        log("Сохранить по умолчанию: переменные окружения IIN_PARALLEL и IIN_RPS.")
    elif results:
        log("Сервер отказывал уже на первом уровне — посмотрите журнал ошибок и начните с --parallel 1 --rps 1.")
    log(f"Результаты: {setup.main_out}")
    log(f"Журнал: {log_path}")
    return {"funds": 2, "auth": 3, "user": 130}.get(stopped.stop_reason if stopped else "", 0)


# ============================================================
#  CLI
# ============================================================
def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        description="Проверка контактов директоров по ИИН через API базы (параллельно).",
        formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = p.add_subparsers(dest="cmd", required=True)

    def common(sp: argparse.ArgumentParser) -> None:
        src = sp.add_mutually_exclusive_group(required=True)
        src.add_argument("--sheet", action="store_true",
                         help="читать и писать прямо в Google-таблицу (нужен сервисный аккаунт)")
        src.add_argument("--file", help="выгрузка листа work (xlsx/csv) или csv со столбцом iin")
        sp.add_argument("--spreadsheet", default=os.environ.get("IIN_SPREADSHEET_ID", DEFAULT_SPREADSHEET_ID),
                        help="ID таблицы (по умолчанию Check-contact)")
        sp.add_argument("--out", help="для --file: куда писать результаты (по умолчанию iin_check/out/<имя>_results.csv)")
        sp.add_argument("--start-row", type=int, default=START_ROW, help="начать со строки (по умолчанию 2)")

    r = sub.add_parser("run", help="проверить все непроверенные ИИН")
    common(r)
    r.add_argument("--parallel", type=int, default=int(env_number("IIN_PARALLEL", DEFAULT_PARALLEL)),
                   help=f"одновременных запросов (по умолчанию {DEFAULT_PARALLEL} или IIN_PARALLEL)")
    r.add_argument("--rps", type=float, default=env_number("IIN_RPS", DEFAULT_RPS),
                   help=f"запросов в секунду на все потоки, 0 — без ограничения (по умолчанию {DEFAULT_RPS:g} или IIN_RPS)")
    r.add_argument("--limit", type=int, default=0, help="проверить не больше N ИИН (для пробного прогона)")
    r.add_argument("--dry-run", action="store_true", help="только показать, сколько ИИН к проверке")
    r.add_argument("--no-adaptive", action="store_true", help="не снижать скорость при ошибках сервера")

    b = sub.add_parser("bench", help="тест скорости API на реальных непроверенных строках")
    common(b)
    b.add_argument("--levels", default="1,3,6,10",
                   help="уровни, запросов/сек (= потоков по 1 запросу в секунду); по умолчанию 1,3,6,10")
    b.add_argument("--seconds", type=float, default=10, help="длительность уровня, сек (по умолчанию 10)")
    return p


def main() -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    load_dotenv()
    args = build_parser().parse_args()
    if args.start_row < START_ROW:
        die(f"--start-row не меньше {START_ROW}")
    if args.cmd == "run":
        if not 1 <= args.parallel <= HARD_MAX_PARALLEL:
            die(f"--parallel от 1 до {HARD_MAX_PARALLEL}")
        if args.rps < 0:
            die("--rps не может быть отрицательным")
    try:
        import aiohttp  # noqa: F401
    except ImportError:
        die("нет библиотеки aiohttp. Установите: pip install -r iin_check/requirements.txt")
    code = asyncio.run(cmd_run(args) if args.cmd == "run" else cmd_bench(args))
    sys.exit(code)


if __name__ == "__main__":
    main()
