# клиент к API адаты
# принцип у них такой: сначала get отдаёт токен заявки, потом дёргаешь общий check
# пока не придёт message == ready с данными. лимита на сами запросы нет,
# платим только за факт открытия бина (доступ на сутки), поэтому поллим спокойно
import json
import time

import requests

import config


def _get_token(module, bin_):
    # get запрос регистрирует заявку и возвращает токен
    url = f"{config.BASE_URL}/{module}/{config.API_KEY}?iinBin={bin_}"
    r = requests.get(url, headers={"Accept": "application/json"}, timeout=config.HTTP_TIMEOUT)
    data = r.json()
    # бин может просто не существовать, это нормальный ответ а не ошибка
    msg = data.get("message")
    if isinstance(msg, str) and "not found" in msg:
        return None, "not_found"
    if not data.get("token"):
        return None, "no_token"
    return data["token"], None


def _check(token, extra=""):
    # один опрос статуса заявки
    url = f"{config.BASE_URL}/info/check/{config.API_KEY}?token={token}{extra}"
    r = requests.get(url, headers={"Accept": "application/json"}, timeout=config.HTTP_TIMEOUT)
    return r.json()


def fetch_module(module, bin_, extra=""):
    # тянем один модуль: берём токен и несколько раз пробуем check
    # возвращаем (статус, данные). статус один из: ready / not_found / wait / error
    # wait значит адата ещё думает, бросим этот бин и вернёмся к нему следующим кругом
    try:
        token, err = _get_token(module, bin_)
        if err == "not_found":
            return "not_found", None
        if err:
            return "wait", None  # токена нет, попробуем позже

        for i in range(config.POLLS_PER_ROUND):
            if i:
                time.sleep(config.POLL_PAUSE)
            data = _check(token, extra)
            msg = data.get("message")
            if msg == "ready" and data.get("data") is not None:
                return "ready", data["data"]
            if isinstance(msg, str) and "not found" in msg:
                return "not_found", None
            # иначе message == wait, крутимся дальше
        return "wait", None

    except Exception as e:
        # сеть моргнула или адата отвалилась. не падаем, вернёмся к бину позже
        print(f"  ! {bin_} {module}: {e}")
        return "error", None


def fetch_extended_taxes(bin_):
    # налоги по месяцам лежат с пагинацией и разбиты по годам
    # как в исходном скрипте берём прошлый и текущий год, складываем все детали в кучу
    from datetime import date

    year_now = date.today().year
    years = [year_now - 1, year_now]

    token, err = _get_token("tax-deduction/extended", bin_)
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
                    time.sleep(config.POLL_PAUSE)
                try:
                    data = _check(token, f"&page={page}&year={year}")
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
                # этот год не отдался, пусть бин уйдёт в недокачанные
                return "wait", all_rows
            page += 1

    return "ready", all_rows


def cache_path(bin_):
    return config.CACHE_DIR / f"{bin_}.json"


def load_cache(bin_):
    # если бин уже качали в этих сутках, не открываем заново (это сэкономит квоту)
    p = cache_path(bin_)
    if p.exists():
        try:
            return json.loads(p.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}


def save_cache(bin_, blob):
    config.CACHE_DIR.mkdir(exist_ok=True)
    cache_path(bin_).write_text(json.dumps(blob, ensure_ascii=False), encoding="utf-8")
