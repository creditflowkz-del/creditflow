# асинхронный клиент к адате на aiohttp
# логика та же что в adata_api, но без блокировки: пока один бин ждёт готовности данных,
# параллельно крутятся ещё десятки. это и даёт ускорение, работа почти вся это ожидание
import asyncio
import time

import aiohttp

import config

# ограничитель скорости заявок. у адаты есть лимит по скорости, за ним идут отказы,
# поэтому новые токены выпускаем не чаще RATE_PER_SEC в секунду. поллинг не ограничиваем
_rate_lock = None
_rate_loop = None
_last_req = 0.0


async def _rate_gate():
    # лок привязан к текущему event loop. если запускают несколько asyncio.run подряд, loop
    # меняется и старый лок кидает "bound to a different event loop", поэтому при смене пересоздаём
    global _rate_lock, _rate_loop, _last_req
    loop = asyncio.get_running_loop()
    if _rate_loop is not loop:
        _rate_lock = asyncio.Lock()
        _rate_loop = loop
        _last_req = 0.0
    async with _rate_lock:
        gap = 1.0 / config.RATE_PER_SEC
        wait = _last_req + gap - time.monotonic()
        if wait > 0:
            await asyncio.sleep(wait)
        _last_req = time.monotonic()


async def _get_token_at(session, url):
    # выпуск токена по готовому url, под тем же rate-лимитом. нужно для путей вне BASE_URL
    await _rate_gate()
    async with session.get(url, headers={"Accept": "application/json"}) as r:
        data = await r.json(content_type=None)
    msg = data.get("message")
    if isinstance(msg, str) and "not found" in msg:
        return None, "not_found"
    if not data.get("token"):
        return None, "no_token"
    return data["token"], None


async def _get_token(session, module, bin_):
    url = f"{config.BASE_URL}/{module}/{config.API_KEY}?iinBin={bin_}"
    return await _get_token_at(session, url)


async def _check(session, token, extra=""):
    url = f"{config.BASE_URL}/info/check/{config.API_KEY}?token={token}{extra}"
    async with session.get(url, headers={"Accept": "application/json"}) as r:
        return await r.json(content_type=None)


async def fetch_module(session, module, bin_):
    # тянем один модуль: токен и несколько попыток check. wait значит вернёмся следующим кругом
    try:
        token, err = await _get_token(session, module, bin_)
        if err == "not_found":
            return "not_found", None
        if err:
            return "wait", None

        for i in range(config.POLLS_PER_ROUND):
            if i:
                await asyncio.sleep(config.POLL_PAUSE)
            data = await _check(session, token)
            msg = data.get("message")
            if msg == "ready" and data.get("data") is not None:
                return "ready", data["data"]
            if isinstance(msg, str) and "not found" in msg:
                return "not_found", None
        return "wait", None

    except Exception as e:
        # таймаут или обрыв, не валимся, вернёмся к бину позже
        print(f"  ! {bin_} {module}: {e}")
        return "error", None


async def fetch_extended_taxes(session, bin_):
    # помесячные налоги с пагинацией по годам, складываем все детали в кучу
    from datetime import date

    year_now = date.today().year
    years = [year_now - 1, year_now]

    token, err = await _get_token(session, "tax-deduction/extended", bin_)
    if err == "not_found":
        return "not_found", []
    if err:
        return "wait", []

    all_rows = []
    for year in years:
        page, last_page = 1, 1
        while page <= last_page:
            got = False
            for i in range(config.POLLS_PER_ROUND):
                if i:
                    await asyncio.sleep(config.POLL_PAUSE)
                try:
                    data = await _check(session, token, f"&page={page}&year={year}")
                except Exception as e:
                    print(f"  ! {bin_} taxes {year} стр {page}: {e}")
                    continue
                msg = data.get("message")
                if msg == "ready" and data.get("data") is not None:
                    d = data["data"]
                    all_rows.extend(d.get("details", []))
                    last_page = d.get("last_page", last_page)
                    got = True
                    break
                if isinstance(msg, str) and "not found" in msg:
                    return "not_found", []
            if not got:
                return "wait", all_rows
            page += 1

    return "ready", all_rows


async def fetch_contract_status(session, bin_):
    # сводка госконтрактов по году и статусу. путь обычный, поэтому идём через общий fetch_module
    # ответ это {total_count, total_sum, years:[{year, count, sum, statuses:[{name, count, sum}]}]}
    return await fetch_module(session, "contract/status", bin_)


async def fetch_contracts_extended(session, bin_):
    # расширенный список контрактов, пагинация по page. путь /api/contract/ без /company/,
    # поэтому токен берём по полному url. check тот же что у всех, с добавкой &page=
    url = f"{config.ROOT_URL}/contract/{config.API_KEY}?iinBin={bin_}"
    token, err = await _get_token_at(session, url)
    if err == "not_found":
        return "not_found", []
    if err:
        return "wait", []

    all_rows = []
    page, last_page = 1, 1
    while page <= last_page and page <= config.CONTRACT_MAX_PAGES:
        got = False
        for i in range(config.POLLS_PER_ROUND):
            if i:
                await asyncio.sleep(config.POLL_PAUSE)
            try:
                data = await _check(session, token, f"&page={page}")
            except Exception as e:
                print(f"  ! {bin_} contracts стр {page}: {e}")
                continue
            msg = data.get("message")
            if msg == "ready" and data.get("data") is not None:
                d = data["data"]
                all_rows.extend(d.get("details", []))
                last_page = d.get("last_page", last_page)
                got = True
                break
            if isinstance(msg, str) and "not found" in msg:
                return "not_found", all_rows
        if not got:
            return "wait", all_rows
        page += 1

    if last_page > config.CONTRACT_MAX_PAGES:
        # у гиганта контрактов больше потолка, максимум мог недосчитаться. помечаем в лог
        print(f"  ! {bin_} контрактов очень много: {last_page} стр, обрезал до {config.CONTRACT_MAX_PAGES}")
    return "ready", all_rows
