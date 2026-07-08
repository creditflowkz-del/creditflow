# -*- coding: utf-8 -*-
# adata_box.py — коробка creditflow2: сбор данных Adata по списку БИНов.
# Отдельное Streamlit-приложение, с app.py (creditflow1) никак не связано.
# Вход: список БИНов (текстом или Excel). Выход: xlsx со всеми полями Adata.
# Квоту бережём: перед запуском показываем предпросмотр (сколько уже в кэше = бесплатно,
# сколько новых = трата), контракты по умолчанию выключены.

import os
import sys
import io
import re
import time
import threading
import asyncio
from pathlib import Path
from datetime import date

# вендоренный пакет лежит рядом, кладём его в путь ДО импорта (плоские импорты внутри)
sys.path.insert(0, os.path.join(os.path.dirname(__file__), "adata_check"))
import config          # noqa: E402
import scoring         # noqa: E402
import adata_api       # noqa: E402
import adata_async     # noqa: E402  (нужен, чтобы rate-gate жил в пакете)
import run             # noqa: E402
import run_leads       # noqa: E402

import aiohttp                     # noqa: E402
import pandas as pd                # noqa: E402
import streamlit as st            # noqa: E402
import openpyxl                    # noqa: E402
from openpyxl.utils import get_column_letter   # noqa: E402
from openpyxl.styles import Font               # noqa: E402

# кэш держим внутри репозитория: сид (закоммиченные БИНы) переживает рестарт и даёт
# бесплатные хиты, добытое в сессии эфемерно на Streamlit Cloud (это ок, см. README)
CACHE_DIR = Path(__file__).parent / "adata_check" / "_cache"
CACHE_DIR.mkdir(parents=True, exist_ok=True)
config.CACHE_DIR = CACHE_DIR

BATCH_WARN_OVER = 25   # выше этого числа НОВЫХ БИНов просим явное подтверждение

st.set_page_config(page_title="Adata: выгрузка по БИНам", layout="wide",
                   initial_sidebar_state="collapsed")
# тёмная тема задаётся только тут, внутри этого приложения (creditflow1 не затрагиваем)
st.markdown(
    """
    <style>
    #MainMenu, footer, header {visibility: hidden;}
    .stApp {background: #0E1520; color: #E9EEF5;}
    .block-container {padding-top: 2.2rem; max-width: 1150px;}
    h1, h2, h3, h4, h5, p, span, label, div, li {color: #E9EEF5;}
    .stButton > button, .stDownloadButton > button {
        background: #163042; color: #E9EEF5;
        border: 1px solid #24425a; border-radius: 8px;
    }
    .stButton > button:hover, .stDownloadButton > button:hover {border-color: #ADD6FF;}
    textarea, input {background: #16202E !important; color: #E9EEF5 !important;}
    [data-testid="stMetricValue"] {color: #ADD6FF;}
    </style>
    """,
    unsafe_allow_html=True,
)


# ============================ хелперы ============================
def _clean_bin(raw):
    # только цифры; принимаем 11 или 12 знаков (11 это потерянный ведущий ноль), паддим до 12
    d = re.sub(r"\D", "", str(raw or ""))
    return d.rjust(12, "0") if len(d) in (11, 12) else ""


def parse_bins_text(text):
    out, seen = [], set()
    for tok in re.split(r"[\s,;]+", (text or "").strip()):
        b = _clean_bin(tok)
        if b and b not in seen:
            seen.add(b)
            out.append(b)
    return out


def parse_bins_xlsx(file_bytes):
    try:
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
    except Exception as e:
        st.error(f"Не смог прочитать файл: {e}")
        return []
    rows = list(wb.active.iter_rows(values_only=True))
    if not rows:
        return []
    header = rows[0]
    data = rows[1:] if len(rows) > 1 else rows
    col = run._find_bin_col(header, data)
    out, seen = [], set()
    for r in rows:  # включаем и первую строку: заголовок сам отсеется (не 11-12 цифр)
        if col < len(r):
            b = _clean_bin(r[col])
            if b and b not in seen:
                seen.add(b)
                out.append(b)
    return out


def get_secret_token():
    try:
        return st.secrets.get("ADATA_API_KEY", "") or ""
    except Exception:
        return ""


def modules_to_open(b):
    # какие модули РЕАЛЬНО потребуют новый токен при текущих тумблерах (оценка квоты, без сети)
    blob = adata_api.load_cache(b)
    if blob.get("not_found"):
        return []
    stt = blob.get("_status", {})
    info = blob.get("info")
    mods = []
    if stt.get("info") != "ready":
        mods.append("info")
    ip = scoring.is_ip(info) if info else False
    if config.FETCH_TAXES and not ip and stt.get("taxes") != "ready":
        mods.append("налоги")
    if config.FETCH_DIRECTOR_HISTORY and stt.get("director") != "ready":
        mods.append("директор")
    if config.FETCH_CONTRACTS and stt.get("contracts") != "ready":
        mods.append("контракты")
    return mods


def build_xlsx_bytes(bins):
    year = str(date.today().year)
    labels = [h.replace("2026", year) for h in scoring.HEADERS_LEADS]  # динамический год контрактов
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Лиды"
    ws.append(labels)
    for b in bins:
        row = run_leads.make_row_leads(b)
        ws.append([row.get(h, "") for h in scoring.HEADERS_LEADS])
    bin_col = scoring.HEADERS_LEADS.index("БИН") + 1
    for cell in ws[get_column_letter(bin_col)]:
        cell.number_format = "@"   # БИН текстом, чтобы не слетал ведущий ноль
    red = Font(color="FFCC0000", bold=True)
    for rr in ws.iter_rows(min_row=2):
        for cell in rr:
            if cell.value == scoring.TOO_BIG_CONTRACT:
                cell.font = red
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


def build_preview_df(bins, limit=20):
    cols = ["Клиент", "БИН", "Регион", "Отрасль", "Налоги L12M (млн)", "Статус загрузки"]
    data = []
    for b in bins[:limit]:
        r = run_leads.make_row_leads(b)
        data.append({c: r.get(c, "") for c in cols})
    return pd.DataFrame(data, columns=cols)


# ==================== async-сбор в отдельном потоке ====================
def run_collection(all_bins, progress):
    # поток НЕ трогает st.*, только пишет в общий словарь progress
    loop = asyncio.new_event_loop()
    asyncio.set_event_loop(loop)
    try:
        loop.run_until_complete(_drive(all_bins, progress))
    except Exception as e:
        progress.setdefault("errors", []).append(f"движок: {e}")
    finally:
        loop.close()
        progress["finished"] = True


async def _drive(all_bins, progress):
    prev = -1
    for sweep in range(1, 15):
        pending = [b for b in all_bins if not run_leads._done_leads(b)]
        done = len(all_bins) - len(pending)
        progress["done"] = done
        progress["phase"] = f"проход {sweep}, осталось {len(pending)}"
        if not pending or done == prev:
            break
        prev = done
        sem = asyncio.Semaphore(config.CONCURRENCY)
        timeout = aiohttp.ClientTimeout(total=config.HTTP_TIMEOUT)
        async with aiohttp.ClientSession(timeout=timeout) as session:
            async def worker(b):
                async with sem:
                    try:
                        await run_leads.fetch_bin_leads(session, b)
                    except Exception as e:
                        progress.setdefault("errors", []).append(f"{b}: {e}")
            await asyncio.gather(*(worker(b) for b in pending))
        if sweep < 14:
            await asyncio.sleep(config.ROUND_PAUSE)
    progress["done"] = sum(1 for b in all_bins if run_leads._done_leads(b))
    progress["phase"] = "готово"


# ================================ UI ================================
st.markdown("### Adata: выгрузка по списку БИНов")
st.caption("Вход это список БИНов, выход это Excel со всеми полями из Adata. "
           "Квоту бережём: смотри предпросмотр перед запуском, контракты по умолчанию выключены.")

# --- токен ---
secret_token = get_secret_token()
with st.expander("Токен Adata", expanded=not secret_token):
    if secret_token:
        st.success("Токен взят из секретов приложения (Settings, Secrets: ADATA_API_KEY).")
        token = secret_token
    else:
        token = st.text_input("Токен Adata (API key)", type="password",
                              help="Надёжнее положить в Secrets приложения как ADATA_API_KEY.")
config.API_KEY = (token or "").strip()

# --- ввод БИНов ---
st.markdown("#### 1. БИНы")
tab_text, tab_file = st.tabs(["Вставить списком", "Загрузить Excel"])
with tab_text:
    txt = st.text_area("БИНы через пробел, запятую или с новой строки", height=150, key="bins_text")
with tab_file:
    up = st.file_uploader("Excel с БИНами (.xlsx)", type=["xlsx"], key="bins_file")

if up is not None:
    bins = parse_bins_xlsx(up.getvalue())
elif txt:
    bins = parse_bins_text(txt)
else:
    bins = []

# --- тумблеры модулей ---
st.markdown("#### 2. Что тянем")
c1, c2, c3 = st.columns(3)
with c1:
    t_tax = st.checkbox("Налоги L12M/6M/3M", value=True)
with c2:
    t_dir = st.checkbox("Дата смены директора", value=True)
with c3:
    t_con = st.checkbox("Госконтракты (медленно, +токен)", value=False)
config.FETCH_TAXES = t_tax
config.FETCH_DIRECTOR_HISTORY = t_dir
config.FETCH_CONTRACTS = t_con
st.caption("Info тянется всегда (34 поля, условно бесплатно в рамках БИНа). "
           "Токен тратят только налоги, директор и контракты.")

# --- предпросмотр квоты ---
if bins:
    st.markdown("#### 3. Предпросмотр (без трат)")
    per_bin_new = {b: modules_to_open(b) for b in bins}
    new_bins = [b for b in bins if per_bin_new[b]]
    free = len(bins) - len(new_bins)
    tok_min = len(new_bins)
    tok_max = sum(len(m) for m in per_bin_new.values())

    cA, cB, cC = st.columns(3)
    cA.metric("Уникальных БИНов", len(bins))
    cB.metric("Уже в кэше (бесплатно)", free)
    cC.metric("Новых (трата квоты)", len(new_bins))

    if tok_max == 0:
        st.success("Всё уже в кэше. Прогон бесплатный, ноль запросов к Adata.")
    else:
        st.warning(
            f"Оценка трат квоты: от {tok_min} (если Adata считает поштучно) "
            f"до {tok_max} запросов (если по модулям). "
            "Точный множитель определим калибровкой на 1 БИНе."
        )

    confirm = True
    if len(new_bins) > BATCH_WARN_OVER:
        confirm = st.checkbox(
            f"Понимаю, будет открыто {len(new_bins)} новых БИНов (больше {BATCH_WARN_OVER})",
            value=False,
        )

    if not config.API_KEY:
        st.info("Укажи токен Adata выше, чтобы запустить сбор.")

    can_run = bool(config.API_KEY) and confirm
    if st.button("Собрать данные", type="primary", disabled=not can_run):
        progress = {"total": len(bins), "done": 0, "phase": "старт", "finished": False, "errors": []}
        th = threading.Thread(target=run_collection, args=(list(bins), progress), daemon=True)
        th.start()
        bar = st.progress(0.0)
        status = st.empty()
        while not progress.get("finished"):
            d, t = progress.get("done", 0), progress.get("total", 1)
            status.info(f'{progress.get("phase", "...")}: готово {d}/{t}')
            bar.progress(min(1.0, d / max(1, t)))
            time.sleep(0.4)
        th.join(timeout=2)
        d, t = progress.get("done", 0), progress.get("total", 1)
        bar.progress(min(1.0, d / max(1, t)))
        status.success(f"Готово: {d}/{t}")

        st.session_state["xlsx"] = build_xlsx_bytes(list(bins))
        st.session_state["xlsx_bins"] = list(bins)
        errs = progress.get("errors") or []
        if errs:
            st.warning(f"Сетевых ошибок по бинам: {len(errs)}. "
                       "Добьются повторным запуском в тот же день бесплатно.")
            with st.expander("Показать ошибки"):
                st.write(errs[:50])

# --- результат ---
if st.session_state.get("xlsx"):
    st.markdown("#### 4. Результат")
    st.download_button(
        "Скачать Excel",
        data=st.session_state["xlsx"],
        file_name=f"adata_leads_{date.today().isoformat()}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
    try:
        st.dataframe(build_preview_df(st.session_state.get("xlsx_bins", [])), use_container_width=True)
    except Exception:
        pass
