# точка входа: читаем эксель с бинами, гоняем по адате кругами, пишем результат
# тестовый режим: python run.py 190640019544 ... (бины прямо в аргументах, печать в консоль)
import re
import sys
from concurrent.futures import ThreadPoolExecutor

import openpyxl
from openpyxl.utils import get_column_letter

import config
import adata_api
import scoring

# порядок колонок выхода. build_row отдаёт первые 13, статус добиваем тут
HEADERS = [
    "Клиент", "БИН", "Директор ФИО", "Телефон", "Email", "Вебсайт",
    "Контракты текущего года (млн)", "Налоги last 12 months (млн)",
    "Налоги 2025 (млн)", "Налоги 2026 (млн)",
    "Вердикт", "Стопы", "Criterias", "Статус загрузки",
]


def normalize_bin(raw):
    # только цифры, добиваем нулём слева до 12 (бины с ведущим нулём теряют его в экселе)
    digits = re.sub(r"\D", "", str(raw or ""))
    if not digits:
        return ""
    if len(digits) < 12:
        digits = digits.rjust(12, "0")
    return digits[:12]


def _find_bin_col(header, data_rows):
    # сначала по заголовку, если не нашли то по колонке где больше всего 12-значных
    for i, h in enumerate(header):
        if h and ("бин" in str(h).lower() or "bin" in str(h).lower()):
            return i
    ncols = max((len(r) for r in data_rows), default=len(header))
    best_i, best_n = 0, -1
    for i in range(ncols):
        n = 0
        for r in data_rows:
            if i < len(r):
                raw_len = len(re.sub(r"\D", "", str(r[i] or "")))
                if raw_len in (11, 12):
                    n += 1
        if n > best_n:
            best_i, best_n = i, n
    return best_i


def read_bins(path):
    if not path.exists():
        raise SystemExit(f"нет входного файла {path}, положи туда эксель с бинами")
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    rows = list(wb.active.iter_rows(values_only=True))
    if len(rows) < 2:
        raise SystemExit("в файле нет строк с данными")

    col = _find_bin_col(rows[0], rows[1:])
    print(f"колонка с БИН: {rows[0][col]!r} (индекс {col})")

    bins, seen = [], set()
    for r in rows[1:]:
        b = normalize_bin(r[col]) if col < len(r) else ""
        if len(b) == 12 and b not in seen:
            seen.add(b)
            bins.append(b)
    return bins


def process_bin(bin_):
    # один заход по бину: дотягиваем недокачанные модули, возвращаем готов или нет
    blob = adata_api.load_cache(bin_)
    st = blob.setdefault("_status", {})

    if blob.get("not_found"):
        return True

    # info обязателен и идёт первым, по нему же ловим несуществующий бин
    if st.get("info") != "ready":
        status, data = adata_api.fetch_module("info", bin_)
        if status == "not_found":
            blob["not_found"] = True
            adata_api.save_cache(bin_, blob)
            return True
        if status == "ready":
            blob["info"], st["info"] = data, "ready"
        else:
            st["info"] = "wait"
            adata_api.save_cache(bin_, blob)
            return False  # без info остальное тянуть смысла нет

    ip = scoring.is_ip(blob["info"])

    # помесячные налоги: для ИП их не считаем (как в апскрипте)
    if ip:
        st["taxes"] = "skip"
    elif st.get("taxes") != "ready":
        status, rows = adata_api.fetch_extended_taxes(bin_)
        if status == "ready":
            blob["taxes"], st["taxes"] = rows, "ready"
        elif status == "not_found":
            blob["taxes"], st["taxes"] = [], "ready"  # данных нет, считаем пустыми
        else:
            st["taxes"] = "wait"

    # история директора и учредителя по флагу, нужна и для ИП
    if config.FETCH_HISTORY:
        for piece, module in (("director", "director-history"), ("founder", "founder-history")):
            if st.get(piece) != "ready":
                status, data = adata_api.fetch_module(module, bin_)
                if status in ("ready", "not_found"):
                    blob[piece] = data if status == "ready" else None
                    st[piece] = "ready"
                else:
                    st[piece] = "wait"
    else:
        st["director"] = st["founder"] = "skip"

    adata_api.save_cache(bin_, blob)

    return all(st.get(p) in ("ready", "skip") for p in ("info", "taxes", "director", "founder"))


def collect(bins):
    # многопроходный сбор. круг по всем, потом только по недокачанным, до потолка кругов
    already = 0
    for b in bins:
        s = adata_api.load_cache(b).get("_status", {})
        if s.get("info") == "ready" or adata_api.load_cache(b).get("not_found"):
            already += 1
    print(f"бинов всего: {len(bins)}, из них уже в кэше: {already}")
    print(f"открыто уникальных БИНов (трата квоты): {len(bins) - already}")

    pending = list(bins)
    for rnd in range(1, config.MAX_ROUNDS + 1):
        if not pending:
            break
        with ThreadPoolExecutor(max_workers=config.WORKERS) as ex:
            done_flags = list(ex.map(process_bin, pending))
        pending = [b for b, done in zip(pending, done_flags) if not done]
        print(f"круг {rnd}: осталось недокачанных {len(pending)}")
    if pending:
        print(f"после {config.MAX_ROUNDS} кругов не добили: {len(pending)} (помечу как частично)")


def make_row(bin_):
    # собираем строку выхода с учётом полноты данных
    blob = adata_api.load_cache(bin_)
    st = blob.get("_status", {})

    if blob.get("not_found"):
        return {"БИН": bin_, "Статус загрузки": "БИН не найден"}
    if st.get("info") != "ready":
        return {"БИН": bin_, "Статус загрузки": "не загрузилось"}

    row = scoring.build_row(bin_, blob)
    ip = scoring.is_ip(blob["info"])
    taxes_ok = st.get("taxes") in ("ready", "skip")
    hist_ok = st.get("director") in ("ready", "skip") and st.get("founder") in ("ready", "skip")

    if not ip and not taxes_ok:
        # без налогов вердикт недостоверный (LTM посчитается нулём), не показываем его
        row["Вердикт"] = row["Стопы"] = row["Criterias"] = ""
        row["Статус загрузки"] = "частично, нет налогов"
    elif not hist_ok:
        row["Статус загрузки"] = "частично, нет истории"
    else:
        row["Статус загрузки"] = "готово"
    return row


def read_input_contracts(path):
    # во входном файле уже есть колонка контрактов (госзакупки). адата это поле отдаёт нулём,
    # поэтому контракты берём из входа: bin -> млн
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    rows = list(wb.active.iter_rows(values_only=True))
    if len(rows) < 2:
        return {}
    header = rows[0]
    bin_col = _find_bin_col(header, rows[1:])
    c_col = next((i for i, h in enumerate(header) if h and "контракт" in str(h).lower()), None)
    if c_col is None:
        return {}
    out = {}
    for r in rows[1:]:
        b = normalize_bin(r[bin_col]) if bin_col < len(r) else ""
        if len(b) == 12 and c_col < len(r) and r[c_col] is not None:
            try:
                out[b] = round(float(r[c_col]) / 1e6, 2)
            except (TypeError, ValueError):
                pass
    return out


def write_output(bins, contracts_mln=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Результат"
    ws.append(HEADERS)
    for b in bins:
        row = make_row(b)
        if contracts_mln and b in contracts_mln:
            row["Контракты текущего года (млн)"] = contracts_mln[b]  # из входа, адата тут пустая
        ws.append([row.get(h, "") for h in HEADERS])
    # бин текстом, чтобы не слетал ведущий ноль
    bin_col = HEADERS.index("БИН") + 1
    for cell in ws[get_column_letter(bin_col)]:
        cell.number_format = "@"
    config.OUTPUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(config.OUTPUT_XLSX)
    print(f"готово, результат в {config.OUTPUT_XLSX}")


def main():
    bins = read_bins(config.INPUT_XLSX)
    collect(bins)
    write_output(bins, read_input_contracts(config.INPUT_XLSX))


def test(raw_bins):
    # тестовый прогон по бинам из аргументов, печать в консоль без экселя
    bins = [normalize_bin(x) for x in raw_bins]
    collect(bins)
    for b in bins:
        row = make_row(b)
        print("-" * 60)
        for k, v in row.items():
            print(f"  {k}: {v}")


if __name__ == "__main__":
    if len(sys.argv) > 1:
        test(sys.argv[1:])
    else:
        main()
