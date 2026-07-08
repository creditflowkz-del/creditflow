# новый таск: расширенная выгрузка по лидам. тот же кэш и клиент что в run_async,
# но другой набор модулей на бин и другая схема выхода (без вердикта)
# запуск: python run_leads.py [сколько первых бинов]   (без числа это весь лист Заявки)
import sys
import asyncio
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font
import aiohttp

import config
import scoring
import adata_api          # кэш и помощники из синхронной версии, чтобы не дублировать
import adata_async
import run                # normalize_bin и поиск колонки берём оттуда

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

# что должно быть готово по бину: info, налоги, история директора, статусы и список контрактов
NEEDED_LEADS = ("info", "taxes", "director", "contracts", "contracts_list")


def read_bins_sheet(path, sheet):
    # читаем БИНы с конкретного листа (в файле Кирилла первым идёт лист со спекой)
    if not Path(path).exists():
        raise SystemExit(f"нет входного файла {path}")
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet] if sheet in wb.sheetnames else wb.active
    rows = list(ws.iter_rows(values_only=True))
    if len(rows) < 2:
        raise SystemExit("в файле нет строк с данными")
    col = run._find_bin_col(rows[0], rows[1:])
    print(f"лист {ws.title!r}, колонка с БИН: {rows[0][col]!r} (индекс {col})")
    bins, seen = [], set()
    for r in rows[1:]:
        b = run.normalize_bin(r[col]) if col < len(r) else ""
        if len(b) == 12 and b not in seen:
            seen.add(b)
            bins.append(b)
    return bins


def _done_leads(bin_):
    blob = adata_api.load_cache(bin_)
    if blob.get("not_found"):
        return True
    st = blob.get("_status", {})
    return all(st.get(p) in ("ready", "skip") for p in NEEDED_LEADS)


async def fetch_bin_leads(session, bin_):
    # один заход по бину: дотягиваем недокачанные модули нового таска
    blob = adata_api.load_cache(bin_)
    st = blob.setdefault("_status", {})
    if blob.get("not_found"):
        return

    # info обязателен и первый, по нему же ловим несуществующий бин
    if st.get("info") != "ready":
        status, data = await adata_async.fetch_module(session, "info", bin_)
        if status == "not_found":
            blob["not_found"] = True
            adata_api.save_cache(bin_, blob)
            return
        if status == "ready":
            blob["info"], st["info"] = data, "ready"
        else:
            st["info"] = "wait"
            adata_api.save_cache(bin_, blob)
            return  # без info остальное тянуть смысла нет

    ip = scoring.is_ip(blob["info"])

    # помесячные налоги, для ИП пропускаем; плюс общий тумблер FETCH_TAXES (коробка)
    if ip or not config.FETCH_TAXES:
        st["taxes"] = "skip"
    elif st.get("taxes") != "ready":
        status, rows = await adata_async.fetch_extended_taxes(session, bin_)
        if status == "ready":
            blob["taxes"], st["taxes"] = rows, "ready"
        elif status == "not_found":
            blob["taxes"], st["taxes"] = [], "ready"
        else:
            st["taxes"] = "wait"

    # дата смены директора, в info её нет (director_start_date пуст)
    if config.FETCH_DIRECTOR_HISTORY:
        if st.get("director") != "ready":
            status, data = await adata_async.fetch_module(session, "director-history", bin_)
            if status in ("ready", "not_found"):
                blob["director"] = data if status == "ready" else None
                st["director"] = "ready"
            else:
                st["director"] = "wait"
    else:
        st["director"] = "skip"

    # госконтракты: сперва сводка по статусам, потом по необходимости расширенный список
    if config.FETCH_CONTRACTS:
        if st.get("contracts") != "ready":
            status, data = await adata_async.fetch_contract_status(session, bin_)
            if status == "ready":
                blob["contracts"], st["contracts"] = data, "ready"
            elif status == "not_found":
                blob["contracts"], st["contracts"] = {}, "ready"
            else:
                st["contracts"] = "wait"
        # расширенный список только если контракты вообще есть
        if st.get("contracts") == "ready" and st.get("contracts_list") not in ("ready", "skip"):
            total = (blob.get("contracts") or {}).get("total_count") or 0
            if not total:
                blob["contracts_list"], st["contracts_list"] = [], "skip"
            elif total > config.CONTRACT_LIST_SKIP_OVER:
                # гигант, весь список адата не отдаёт (сотни страниц), не тянем, поле уйдёт маркером
                blob["contracts_list"], st["contracts_list"] = [], "skip"
            else:
                s2, details = await adata_async.fetch_contracts_extended(session, bin_)
                if s2 == "ready":
                    blob["contracts_list"], st["contracts_list"] = details, "ready"
                elif s2 == "not_found":
                    blob["contracts_list"], st["contracts_list"] = [], "ready"
                else:
                    st["contracts_list"] = "wait"
    else:
        st["contracts"] = st["contracts_list"] = "skip"

    adata_api.save_cache(bin_, blob)


async def collect_async_leads(bins):
    # многопроходный сбор кругами, как в run_async
    opened = 0
    for b in bins:
        blob = adata_api.load_cache(b)
        if blob.get("_status", {}).get("info") != "ready" and not blob.get("not_found"):
            opened += 1
    print(f"бинов всего: {len(bins)}, открываем новых (трата квоты): {opened}")

    sem = asyncio.Semaphore(config.CONCURRENCY)
    timeout = aiohttp.ClientTimeout(total=config.HTTP_TIMEOUT)

    async def worker(b):
        async with sem:
            try:
                await fetch_bin_leads(session, b)
            except Exception as e:
                # сеть моргнула или таймаут, не валим весь прогон, бин добьётся следующим кругом
                print(f"  ! {b}: {e}")

    async with aiohttp.ClientSession(timeout=timeout) as session:
        pending = list(bins)
        for rnd in range(1, config.MAX_ROUNDS + 1):
            if not pending:
                break
            await asyncio.gather(*(worker(b) for b in pending))
            pending = [b for b in pending if not _done_leads(b)]
            print(f"круг {rnd}: осталось недокачанных {len(pending)}")
            if pending and rnd < config.MAX_ROUNDS:
                await asyncio.sleep(config.ROUND_PAUSE)


def make_row_leads(bin_):
    # строка выхода с учётом полноты данных
    blob = adata_api.load_cache(bin_)
    st = blob.get("_status", {})
    if blob.get("not_found"):
        return {"БИН": bin_, "Статус загрузки": "БИН не найден"}
    if st.get("info") != "ready":
        return {"БИН": bin_, "Статус загрузки": "не загрузилось"}

    row = scoring.build_leads_row(bin_, blob)
    ip = scoring.is_ip(blob["info"])
    taxes_ok = st.get("taxes") in ("ready", "skip")
    contracts_ok = st.get("contracts") in ("ready", "skip") and st.get("contracts_list") in ("ready", "skip")

    if not ip and not taxes_ok:
        row["Статус загрузки"] = "частично, нет налогов"
    elif not contracts_ok:
        row["Статус загрузки"] = "частично, нет контрактов"
    else:
        row["Статус загрузки"] = "готово"
    return row


def write_output_leads(bins):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Лиды"
    ws.append(scoring.HEADERS_LEADS)
    for b in bins:
        row = make_row_leads(b)
        ws.append([row.get(h, "") for h in scoring.HEADERS_LEADS])
    # бин текстом, чтобы не слетал ведущий ноль
    bin_col = scoring.HEADERS_LEADS.index("БИН") + 1
    for cell in ws[get_column_letter(bin_col)]:
        cell.number_format = "@"
    # маркер "слишком большой контракт" красным жирным
    red = Font(color="FFCC0000", bold=True)
    for row_cells in ws.iter_rows(min_row=2):
        for cell in row_cells:
            if cell.value == scoring.TOO_BIG_CONTRACT:
                cell.font = red
    out = Path(config.LEADS_OUTPUT_XLSX)
    out.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(out)
        print(f"готово, результат в {out}")
    except PermissionError:
        # файл открыт (в экселе) и залочен. не валим длинный прогон, пишем в запасной
        alt = out.with_name(out.stem + "_tmp" + out.suffix)
        wb.save(alt)
        print(f"! {out} занят (открыт?), сохранил в {alt}")


async def _run_all(bins):
    # все проходы внутри одного event loop, чтобы rate-лок жил весь прогон
    prev = -1
    for sweep in range(1, 15):
        pending = [b for b in bins if not _done_leads(b)]
        done = len(bins) - len(pending)
        print(f"проход {sweep}: готово {done}/{len(bins)}, осталось {len(pending)}", flush=True)
        if not pending or done == prev:
            break
        prev = done
        await collect_async_leads(pending)
        write_output_leads(bins)  # сохраняем после каждого прохода, на случай обрыва


def main(n=None):
    bins = read_bins_sheet(config.LEADS_INPUT_XLSX, config.LEADS_INPUT_SHEET)
    if n:
        bins = bins[:n]
    print(f"к проверке: {len(bins)} БИНов")
    asyncio.run(_run_all(bins))
    write_output_leads(bins)
    final = sum(1 for b in bins if _done_leads(b))
    print(f"ФИНАЛ: готово {final}/{len(bins)}, файл {config.LEADS_OUTPUT_XLSX}", flush=True)


if __name__ == "__main__":
    n = int(sys.argv[1]) if len(sys.argv) > 1 else None
    main(n)
