# весь скоринг и сборка полей выхода
# это порт функции CALCULATE_SCORING_RESULT из апскрипта Кирилла, пороги один в один
import re
import json
from datetime import date

# какие статусы госконтракта считаем действующими (решение с Кириллом, строго эти два)
CONTRACT_ACTIVE_STATUSES = ("Действует", "Создано доп.соглашение")
CONTRACT_EXECUTED_STATUS = "Исполнен"   # для самого крупного исполненного за всё время
TOO_BIG_CONTRACT = "слишком большой контракт"   # маркер в ячейках максимума, когда список не вытащить целиком

# пороги по деньгам (тенге)
TAX_DEBT_MED = 500_000          # выше этого налоговый долг идёт в мягкие
DEBT_MED = 250_000              # выше этого любой исполнительный долг в мягкие
DEBT_HIGH = 25_000_000          # выше этого долг становится жёстким отказом
TAX_DEBT_HIGH = 50_000_000      # налоговый долг свой потолок
LTM_MIN = 10_000_000            # меньше этого LTM это сразу залог
LTM_STANDARD = 100_000_000      # от этого LTM даём стандартный пакет, ниже отчётность


class ScoringError(Exception):
    pass


def get_path(obj, path):
    # достаём вложенное значение по пути вида "riskFactor.company.bankrupt"
    cur = obj
    for key in path.split("."):
        if isinstance(cur, dict) and key in cur:
            cur = cur[key]
        else:
            return None
    return cur


def to_num(v):
    # адата иногда отдаёт числа строкой ("225.00"), приводим к флоат на всякий
    if v is None:
        return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def is_true(v):
    # факторы у них где true, где 1, где "true", сводим к булю
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return v != 0
    if isinstance(v, str):
        return v.strip().lower() == "true"
    return False


# простые булевы факторы: (номер, путь в info, жёсткий ли, текст для стопов)
# триггерят когда значение истинно
BOOL_FACTORS = [
    (6,  "riskFactor.company.bankrupt", True,  "банкрот"),
    (7,  "riskFactor.company.liquidating_taxpayer", True, "на стадии ликвидации"),
    (14, "riskFactor.company.bankruptcy_decision", True, "решение суда о банкротстве"),
    (15, "riskFactor.company.bankruptcy_liquidation", True, "решение суда о ликвидации"),
    (16, "riskFactor.company.bankruptcy_rehabilitation", True, "реабилитационная процедура"),
    (25, "trustworthyExtended.finished", True, "банкротство завершено"),
    (26, "trustworthyExtended.force_entered", True, "решение о банкротстве в силе"),
    (29, "trustworthyExtended.rehabilitation", True, "реабилитационный период"),
    (2,  "basic.is_non_resident", False, "нерезидент"),
    (4,  "status.inactive", False, "бездействующее предприятие"),
    (8,  "riskFactor.company.ban_leaving", False, "запрет выезда (компания)"),
    (9,  "riskFactor.company.enforcement_debt", False, "должник по исполнительным (компания)"),
    (11, "riskFactor.company.seized_property", False, "арест имущества (компания)"),
    (12, "riskFactor.company.seized_bank_account", False, "арест счетов (компания)"),
    (13, "riskFactor.company.ban_registration_actions_legal_ent", False, "запрет регдействий ЮЛ"),
    (17, "riskFactor.head.ban_leaving", False, "запрет выезда (руководитель)"),
    (18, "riskFactor.head.enforcement_debt", False, "должник по исполнительным (руководитель)"),
    (20, "riskFactor.head.seized_property", False, "арест имущества (руководитель)"),
    (21, "riskFactor.head.seized_bank_account", False, "арест счетов (руководитель)"),
    (22, "trustworthyExtended.debtor_on_executive_docs", False, "в розыске должников"),
    (30, "trustworthyExtended.restriction_on_leaving", False, "временное ограничение выезда"),
    (31, "trustworthyExtended.transport_arrest", False, "арест транспорта"),
    (39, "riskFactorExtended.company.zakup.unreliable_suppliers_register.samruk", False, "недобросовестный поставщик"),
]

# денежные факторы с двумя порогами: (номер, путь, текст)
# средний долг это мягкий флаг, большой это отказ. для налога 5 свои пороги, поэтому он отдельно
MONEY_FACTORS = [
    (10, "riskFactor.company.enforcement_debt_sum", "сумма долга компании"),
    (19, "riskFactor.head.enforcement_debt_sum", "сумма долга руководителя"),
    (23, "trustworthyExtended.enforcement_debt.amount", "сумма по исполнительным"),
    (27, "trustworthyExtended.leaving_restriction.amount", "долг с запретом выезда"),
]

# счётчики: больше нуля это мягкий флаг
COUNT_FACTORS = [
    (24, "trustworthyExtended.enforcement_debt.count", "исполнительных производств"),
    (28, "trustworthyExtended.leaving_restriction.count", "ограничений на выезд"),
    (32, "trustworthyExtended.sanction_count", "санкций"),
]


def _format_company_name(name):
    # длинные организационные формы режем до аббревиатуры, как в апскрипте
    if not name:
        return "--"
    repl = {
        "ИНДИВИДУАЛЬНЫЙ ПРЕДПРИНИМАТЕЛЬ": "ИП",
        "ТОВАРИЩЕСТВО С ОГРАНИЧЕННОЙ ОТВЕТСТВЕННОСТЬЮ": "ТОО",
        "АКЦИОНЕРНОЕ ОБЩЕСТВО": "АО",
        "ЧАСТНОЕ ПРЕДПРИЯТИЕ": "ЧП",
        "ПРОИЗВОДСТВЕННЫЙ КООПЕРАТИВ": "ПК",
    }
    for long, short in repl.items():
        if long in name:
            return name.replace(long, short).strip()
    return name


def norm_phone(raw):
    # приводим к виду 7XXXXXXXXXX. казахские номера это 8XXXXXXXXXX или +7XXXXXXXXXX
    digits = re.sub(r"\D", "", raw or "")
    if len(digits) == 11 and digits[0] == "8":
        digits = "7" + digits[1:]
    elif len(digits) == 10:
        digits = "7" + digits
    return digits


def _collect_contacts(info, key):
    # kzCoContact это список карточек, в каждой phones/emails/websites со своими contact
    out = []
    for card in (get_path(info, "kzCoContact") or []):
        for item in (card.get(key) or []):
            val = item.get("contact")
            if val:
                out.append(val)
    return out


def is_ip(info):
    # ИП тянем отдельной веткой: у них почти нет факторов риска и нет помесячных налогов
    name = (get_path(info, "basic.name_ru") or "").upper()
    if get_path(info, "basic.counterparty_type") == "individual":
        return True
    return "ИНДИВИДУАЛЬНЫЙ ПРЕДПРИНИМАТЕЛЬ" in name or "ИП" in name


def _window_sums(rows, today, months_list):
    # суммируем платежи по месяцам, потом берём окна на нужное число завершённых месяцев
    # конец окна это прошлый месяц (текущий ещё не закрыт), ровно как в апскрипте
    monthly = {}
    for it in rows:
        rd = it.get("receipt_date")
        amt = it.get("amount")
        if not rd or amt in (None, ""):
            continue
        parts = str(rd).split("-")
        if len(parts) < 2:
            continue
        try:
            y, m = int(parts[0]), int(parts[1])
        except ValueError:
            continue
        monthly[(y, m)] = monthly.get((y, m), 0.0) + to_num(amt)

    end_y, end_m = today.year, today.month - 1
    if end_m == 0:
        end_m, end_y = 12, today.year - 1

    def window_sum(months):
        start_y, start_m = end_y, end_m - (months - 1)
        while start_m <= 0:
            start_m += 12
            start_y -= 1
        total = 0.0
        y, m = start_y, start_m
        while (y < end_y) or (y == end_y and m <= end_m):
            total += monthly.get((y, m), 0.0)
            m += 1
            if m > 12:
                m, y = 1, y + 1
        return total

    return [window_sum(n) for n in months_list]


def compute_ltm_lsm(rows, today):
    # старый таск: окна на 12 и 6 месяцев (LTM и LSM)
    l12, l6 = _window_sums(rows, today, [12, 6])
    return l12, l6


def compute_tax_windows(rows, today):
    # новый таск: три окна, за 12, 6 и 3 завершённых месяца
    l12, l6, l3 = _window_sums(rows, today, [12, 6, 3])
    return l12, l6, l3


def _one_year_ago(today):
    # сегодня минус год, 29 февраля подстрахуем
    try:
        return today.replace(year=today.year - 1)
    except ValueError:
        return today.replace(year=today.year - 1, day=28)


def _parse_period_date(period):
    # период приходит строкой "24.02.2022 - настоящее время", берём первую дату
    m = re.search(r"(\d{2})\.(\d{2})\.(\d{4})", period or "")
    if not m:
        return None
    d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
    try:
        return date(y, mo, d)
    except ValueError:
        return None


def history_last_change(hist, take_max=False):
    # дата последней смены. для директора берём первую запись (она же текущая),
    # для учредителей максимум по всем периодам (так делал апскрипт)
    if not hist:
        return None
    details = hist.get("details") or []
    if not details:
        return None
    if not take_max:
        return _parse_period_date(details[0].get("period"))
    best = None
    for row in details:
        dt = _parse_period_date(row.get("period"))
        if dt and (best is None or dt > best):
            best = dt
    return best


def calculate(info, tax_rows, director_hist, founder_hist, today=None):
    # главный расчёт: возвращает вердикт, список стопов и номера сработавших факторов
    today = today or date.today()
    ip = is_ip(info)

    rejection = []   # жёсткие триггеры, любой из них это Залог
    prescoring = []  # мягкие, на категорию не влияют, только в стопы и Criterias
    factors = []     # номера факторов для колонки Criterias

    def rej(num, text):
        rejection.append(text)
        factors.append(num)

    def pre(num, text):
        prescoring.append(text)
        factors.append(num)

    ltm, lsm = (compute_ltm_lsm(tax_rows, today) if not ip else (0.0, 0.0))

    if not ip:
        if to_num(get_path(info, "basic.employee_count")) < 5:
            pre(1, "сотрудников меньше 5")

        # фактор 3 перевёрнут: триггерит когда статус ложь
        if not is_true(get_path(info, "status.company_status")):
            rej(3, "не действующее предприятие")

        for num, path, hard, text in BOOL_FACTORS:
            if is_true(get_path(info, path)):
                (rej if hard else pre)(num, text)

        # налоговый долг, свои пороги
        tax_debt = to_num(get_path(info, "status.tax_debt"))
        if tax_debt > TAX_DEBT_HIGH:
            rej(5, "налоговый долг больше 50 млн")
        elif tax_debt > TAX_DEBT_MED:
            pre(5, "налоговый долг больше 500 тыс")

        # денежные долги: средний в мягкие, большой в отказ
        for num, path, text in MONEY_FACTORS:
            amount = to_num(get_path(info, path))
            if amount > DEBT_HIGH:
                rej(num, f"{text} больше 25 млн")
            elif amount > DEBT_MED:
                pre(num, f"{text} больше 250 тыс")

        for num, path, text in COUNT_FACTORS:
            cnt = to_num(get_path(info, path))
            if cnt > 0:
                pre(num, f"{text}: {int(cnt)}")

        # налоги: маленький LTM это отказ, проседание LSM относительно LTM тоже сигнал
        if ltm < LTM_MIN:
            rej(33, f"LTM меньше 10 млн ({ltm / 1e6:.1f} млн)")
        if ltm > 0 and lsm < ltm * 0.25:
            pre(38, "LSM меньше 25% от LTM")
        if ltm > 0 and lsm < ltm * 0.10:
            rej(40, "LSM меньше 10% от LTM")

    # эти три проверяются и для ИП тоже
    year_ago = _one_year_ago(today)

    reg = get_path(info, "basic.date_registration")
    reg_date = _parse_iso(reg)
    if reg_date and reg_date > year_ago:
        rej(35, "компания моложе года")

    dir_change = history_last_change(director_hist, take_max=False)
    if dir_change and dir_change > year_ago:
        pre(36, "смена директора меньше года назад")

    fnd_change = history_last_change(founder_hist, take_max=True)
    if fnd_change and fnd_change > year_ago:
        pre(37, "смена учредителя меньше года назад")

    # сам вердикт. жёсткий триггер перевешивает всё, иначе смотрим на размер LTM
    if rejection:
        verdict = "Залог"
    elif ltm < LTM_STANDARD:
        verdict = "Отчетность"
    else:
        verdict = "Стандартный"

    stops = "; ".join(rejection)
    if prescoring:
        stops = (stops + " | мягкие: " if stops else "мягкие: ") + "; ".join(prescoring)

    criterias = ", ".join(str(n) for n in sorted(set(factors)))

    return {
        "verdict": verdict,
        "stops": stops,
        "criterias": criterias,
        "ltm": ltm,
        "lsm": lsm,
        "is_ip": ip,
    }


def _parse_iso(s):
    # дата регистрации приходит как "2019-06-18"
    if not s:
        return None
    try:
        y, m, d = (int(x) for x in str(s).split("-")[:3])
        return date(y, m, d)
    except (ValueError, TypeError):
        return None


def _year_amount(info, year):
    # годовые налоги лежат в info, ищем нужный год среди деталей
    for row in (get_path(info, "taxDeductions.details") or []):
        if str(row.get("year")) == str(year):
            return to_num(row.get("amount"))
    return None


def _contract_sum(info, year):
    # госзакупки по годам, берём сумму за нужный год
    for row in (get_path(info, "contract.details") or []):
        if str(row.get("year")) == str(year):
            return to_num(row.get("sum"))
    return 0.0


def build_row(bin_, blob, today=None):
    # собираем итоговую строку выхода из кэша одного бина
    today = today or date.today()
    info = blob.get("info")
    if not info:
        return None  # без info делать нечего, обрабатывается выше как not_found

    res = calculate(info, blob.get("taxes") or [], blob.get("director"), blob.get("founder"), today)

    name = get_path(info, "basic.short_name") or _format_company_name(get_path(info, "basic.name_ru"))
    phones = ";".join(dict.fromkeys(norm_phone(p) for p in _collect_contacts(info, "phones")))
    emails = ";".join(dict.fromkeys(_collect_contacts(info, "emails")))
    sites = ";".join(dict.fromkeys(_collect_contacts(info, "websites")))

    def mln(v):
        return round(v / 1e6, 2) if v else 0.0

    # для ИП помесячный LTM мы не считали, честнее показать прочерк
    ltm_out = "--" if res["is_ip"] else mln(res["ltm"])

    return {
        "Клиент": name,
        "БИН": bin_,
        "Директор ФИО": get_path(info, "basic.fullname_director") or "",
        "Телефон": phones,
        "Email": emails,
        "Вебсайт": sites,
        "Контракты текущего года (млн)": mln(_contract_sum(info, today.year)),
        "Налоги last 12 months (млн)": ltm_out,
        "Налоги 2025 (млн)": mln(_year_amount(info, 2025) or 0),
        "Налоги 2026 (млн)": mln(_year_amount(info, 2026) or 0),
        "Вердикт": res["verdict"],
        "Стопы": res["stops"],
        "Criterias": res["criterias"],
    }


# ================= экстракция нового таска (выгрузка по лидам) =================

_REPUBLIC_CITIES = ("алматы", "астана", "шымкент", "нур-султан", "нурсултан")


def _city_of(seg):
    # имя города из сегмента: "город Алматы", "Г.АЛМАТЫ", "г. Алматы"
    s = seg.strip()
    low = s.lower()
    if low.startswith("город "):
        return s[len("город "):].strip()
    if low.startswith("г.") or low.startswith("г "):
        return s[2:].strip(" .").strip()
    return ""


def parse_region_city(addr):
    # регион и город из свободной строки legal_address, best-effort
    # формы: "город Алматы, ..." (республиканский город), "Х область, ..., город Y, ..."
    if not addr:
        return "", ""
    parts = [p.strip() for p in str(addr).split(",") if p.strip()]
    if not parts:
        return "", ""
    region = parts[0]
    # республиканский город (или форма Г.X) первым сегментом сам себе и регион, и город
    first_city = _city_of(region)
    if first_city:
        return region, first_city
    if region.lower() in _REPUBLIC_CITIES:   # бывает просто "АЛМАТЫ" без приставки
        return region, region
    # иначе регион это область, город ищем отдельным сегментом
    city = ""
    for p in parts[1:]:
        c = _city_of(p)
        if c:
            city = c
            break
    # города нет, берём населённый пункт (село, поселок и т.п.)
    if not city:
        for p in parts[1:]:
            for pref in ("село ", "поселок ", "посёлок ", "аул ", "станция ", "разъезд "):
                if p.lower().startswith(pref):
                    city = p[len(pref):].strip()
                    break
            if city:
                break
    return region, city


def affiliations(info):
    # три направления связей из connectedDiagram, считаем числа и отдаём сырые массивы
    cd = get_path(info, "connectedDiagram") or {}
    by_company = cd.get("affiliation_by_company")
    by_head = cd.get("affiliation_by_head")
    by_founder = cd.get("affiliation_by_founder")

    company_arr = by_company if isinstance(by_company, list) else []
    # по директору это dict с companies, подстрахуемся если придёт списком
    if isinstance(by_head, dict):
        head_arr = by_head.get("companies") or []
    elif isinstance(by_head, list):
        head_arr = by_head
    else:
        head_arr = []
    founder_list = by_founder if isinstance(by_founder, list) else []
    # по учредителям число это сумма компаний по всем учредителям
    founder_count = sum(len(f.get("companies") or []) for f in founder_list if isinstance(f, dict))

    return {
        "company_n": len(company_arr), "company_arr": by_company,
        "head_n": len(head_arr), "head_arr": by_head,
        "founder_n": founder_count, "founder_arr": by_founder,
    }


def contracts_active_summary(status_data, year):
    # сумма и количество действующих контрактов за год из модуля contract/status
    if not isinstance(status_data, dict):
        return 0.0, 0
    total_sum, total_count = 0.0, 0
    for y in status_data.get("years") or []:
        if str(y.get("year")) != str(year):
            continue
        for s in y.get("statuses") or []:
            if s.get("name") in CONTRACT_ACTIVE_STATUSES:
                total_sum += to_num(s.get("sum"))
                total_count += int(to_num(s.get("count")))
    return total_sum, total_count


def _contract_year(d):
    # sign_date приходит как ДД-ММ-ГГГГ, год это последняя часть
    parts = str(d.get("sign_date") or "").split("-")
    if len(parts) == 3 and len(parts[-1]) == 4:
        return parts[-1]
    return None


def contracts_extremes(details, year):
    # самый крупный действующий за год и самый крупный исполненный за всё время
    biggest_active, biggest_done = 0.0, 0.0
    for d in details or []:
        amt = to_num(d.get("sum"))
        status = d.get("status")
        if status == CONTRACT_EXECUTED_STATUS and amt > biggest_done:
            biggest_done = amt
        if str(_contract_year(d)) == str(year) and status in CONTRACT_ACTIVE_STATUSES and amt > biggest_active:
            biggest_active = amt
    return biggest_active, biggest_done


def founder_last_change(info):
    # дата последней смены учредителя, максимум start_date среди учредителей (ISO даты)
    best = None
    for f in (get_path(info, "founders.founders_dtl") or []):
        dt = _parse_iso(f.get("start_date"))
        if dt and (best is None or dt > best):
            best = dt
    return best


def _bool_ru(v):
    # булевы признаки выводим словами, так читабельнее в экселе
    return "да" if is_true(v) else "нет"


# порядок колонок выхода нового таска. build_leads_row отдаёт всё кроме статуса, его добивает оркестратор
HEADERS_LEADS = [
    "Клиент", "БИН", "ОПФ", "Форма собственности", "Дата регистрации",
    "Регион", "Город", "Отрасль код ОКЭД", "Отрасль",
    "Кол-во сотрудников", "КРП", "Плательщик НДС",
    "ФИО директора", "Телефоны", "Email", "Вебсайт",
    "КБЕ", "Расчётный счёт", "Банк",
    "Степень налогового риска (Adata)",
    "Налоги L12M (млн)", "Налоги L6M (млн)", "Налоги L3M (млн)",
    "Аффил. по компании (число)", "Аффил. по компании (массив)",
    "Аффил. по директору (число)", "Аффил. по директору (массив)",
    "Аффил. по учредителям (число)", "Аффил. по учредителям (массив)",
    "Сумма действующих контрактов 2026 (млн)", "Кол-во действующих контрактов 2026",
    "Самый крупный действующий контракт 2026 (млн)",
    "Самый крупный исполненный контракт за всё время (млн)",
    "Недобросовестный участник закупок", "Налоговая задолженность",
    "Компания: сумма исп. производств", "Компания: арест имущества", "Компания: арест счетов",
    "Компания: арест транспорта",
    "Директор: сумма исп. производств", "Директор: арест имущества", "Директор: арест счетов",
    "Директор: запрет на выезд",
    "Суд. дела гражданские", "Суд. дела уголовные", "Суд. дела административные",
    "Кол-во лицензий", "Массовый адрес", "Директор в проблемной компании",
    "Дата смены директора", "Дата смены учредителя", "Статус загрузки",
]


def build_leads_row(bin_, blob, today=None):
    # собираем строку нового выхода из кэша одного бина
    today = today or date.today()
    info = blob.get("info")
    if not info:
        return None

    ip = is_ip(info)
    region, city = parse_region_city(get_path(info, "basic.legal_address"))
    phones = ";".join(dict.fromkeys(norm_phone(p) for p in _collect_contacts(info, "phones")))
    emails = ";".join(dict.fromkeys(_collect_contacts(info, "emails")))
    sites = ";".join(dict.fromkeys(_collect_contacts(info, "websites")))
    kbe = get_path(info, "requisites.kbe_code")

    # помесячные налоги для ИП не считаем, ставим прочерк
    if ip:
        l12 = l6 = l3 = None
    else:
        l12, l6, l3 = compute_tax_windows(blob.get("taxes") or [], today)

    aff = affiliations(info)
    status_data = blob.get("contracts") or {}
    details = blob.get("contracts_list") or []
    act_sum, act_count = contracts_active_summary(status_data, today.year)
    total_contracts = int(to_num(status_data.get("total_count")))
    # список вытащен не целиком (гигант, потолок страниц), максимум по нему недостоверен
    contracts_truncated = total_contracts > 0 and len(details) < total_contracts
    dir_change = history_last_change(blob.get("director"), take_max=False)
    fnd_change = founder_last_change(info)

    def mln(v):
        return round(v / 1e6, 2) if v else 0.0

    def mln_or_dash(v):
        return "--" if v is None else mln(v)

    def as_json(v):
        return json.dumps(v, ensure_ascii=False) if v else ""

    # у гигантов с обрезанным списком вместо возможно неверного максимума ставим маркер (он будет красным)
    if contracts_truncated:
        big_active_out = big_done_out = TOO_BIG_CONTRACT
    else:
        ba, bd = contracts_extremes(details, today.year)
        big_active_out, big_done_out = mln(ba), mln(bd)

    return {
        "Клиент": get_path(info, "basic.short_name") or _format_company_name(get_path(info, "basic.name_ru")),
        "БИН": bin_,
        "Регион": region,
        "Город": city,
        "Отрасль код ОКЭД": get_path(info, "basic.oked_id") or "",
        "Отрасль": get_path(info, "basic.oked") or "",
        "Кол-во сотрудников": get_path(info, "basic.employee_count") or 0,
        "ФИО директора": get_path(info, "basic.fullname_director") or "",
        "Телефоны": phones,
        "Email": emails,
        "Вебсайт": sites,
        "ОПФ": get_path(info, "basic.legal_form") or "",
        "Форма собственности": get_path(info, "basic.type_of_ownership") or "",
        "Дата регистрации": get_path(info, "basic.date_registration") or "",
        "КРП": get_path(info, "basic.krp") or "",
        "Плательщик НДС": _bool_ru(get_path(info, "basic.is_nds_payer")),
        "КБЕ": "" if kbe is None else kbe,
        "Расчётный счёт": get_path(info, "requisites.iik") or "",
        "Банк": get_path(info, "requisites.bank") or "",
        "Степень налогового риска (Adata)": get_path(info, "riskFactor.company.tax_risk_degree") or "",
        "Налоги L12M (млн)": mln_or_dash(l12),
        "Налоги L6M (млн)": mln_or_dash(l6),
        "Налоги L3M (млн)": mln_or_dash(l3),
        "Аффил. по компании (число)": aff["company_n"],
        "Аффил. по компании (массив)": as_json(aff["company_arr"]),
        "Аффил. по директору (число)": aff["head_n"],
        "Аффил. по директору (массив)": as_json(aff["head_arr"]),
        "Аффил. по учредителям (число)": aff["founder_n"],
        "Аффил. по учредителям (массив)": as_json(aff["founder_arr"]),
        "Сумма действующих контрактов 2026 (млн)": mln(act_sum),
        "Кол-во действующих контрактов 2026": act_count,
        "Самый крупный действующий контракт 2026 (млн)": big_active_out,
        "Самый крупный исполненный контракт за всё время (млн)": big_done_out,
        "Недобросовестный участник закупок": _bool_ru(get_path(info, "basic.unreliable_zakup")),
        "Налоговая задолженность": to_num(get_path(info, "status.tax_debt")),
        "Компания: сумма исп. производств": to_num(get_path(info, "riskFactor.company.enforcement_debt_sum")),
        "Компания: арест имущества": _bool_ru(get_path(info, "riskFactor.company.seized_property")),
        "Компания: арест счетов": _bool_ru(get_path(info, "riskFactor.company.seized_bank_account")),
        "Компания: арест транспорта": _bool_ru(get_path(info, "trustworthyExtended.transport_arrest")),
        "Директор: сумма исп. производств": to_num(get_path(info, "riskFactor.head.enforcement_debt_sum")),
        "Директор: арест имущества": _bool_ru(get_path(info, "riskFactor.head.seized_property")),
        "Директор: арест счетов": _bool_ru(get_path(info, "riskFactor.head.seized_bank_account")),
        "Директор: запрет на выезд": _bool_ru(get_path(info, "riskFactor.head.ban_leaving")),
        "Суд. дела гражданские": int(to_num(get_path(info, "litigation.total_civil_count"))),
        "Суд. дела уголовные": int(to_num(get_path(info, "litigation.total_criminal_count"))),
        "Суд. дела административные": int(to_num(get_path(info, "litigation.total_administrative_count"))),
        "Кол-во лицензий": int(to_num(get_path(info, "licenseGeneral.total_licenses_count"))),
        "Массовый адрес": _bool_ru(get_path(info, "kzCoTrustworthyPlus.mass_address")),
        "Директор в проблемной компании": _bool_ru(get_path(info, "kzCoTrustworthyPlus.same_director_problem_company")),
        "Дата смены директора": dir_change.isoformat() if dir_change else "",
        "Дата смены учредителя": fnd_change.isoformat() if fnd_change else "",
    }
