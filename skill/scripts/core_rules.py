# -*- coding: utf-8 -*-
"""Ядро правил сверки начислений с нормативами.

Детерминированная функция decide(): по одной строке начислений и доступным
нормативам возвращает словарь с полями результата (13 колонок) или решение
отправить строку в реестр исключений.

Используется и в движке агента (sverka.py), и в генераторе эталона, чтобы
эталон и фактический результат соответствовали одним и тем же правилам.
Сторонних библиотек не использует.
"""
from decimal import Decimal, ROUND_HALF_UP


def norm_pct(x):
    return Decimal("0.00") if x is None else Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def r2(x):
    return Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def normalize_id(raw):
    """Приведение идентификатора магазина к единому каноническому виду.

    Приводим к верхнему регистру, убираем краевые пробелы, схлопываем внутренние
    пробелы, а вслед за конструкцией 'M-0007' нормализуем числовую часть без
    ведущих нулей. Канон хранится в справочнике магазинов.
    """
    if raw is None:
        return None
    s = str(raw)
    s = " ".join(s.split())          # убрать лишние пробелы
    s = s.strip().upper()            # регистр
    if "-" in s:
        pre, _, num = s.partition("-")
        if num.isdigit():
            s = pre + "-" + str(int(num))
    return s


def pick_normative(normatives, shop_id, month_key):
    """Выбор действующей версии норматива для магазина и периода.

    Среди нормативов магазина на этот месяц (по Период == month_key) берём тот,
    чья 'Действует с' не позже первого дня периода; из таких — последнюю по дате
    начала. Возвращает dict норматива или None.
    """
    candidates = [n for n in normatives
                  if n.get("shop") == shop_id and n.get("period") == month_key]
    if not candidates:
        return None
    # 'Действует с' — строка даты 'YYYY-MM-DD'; сравниваем как даты (лейксикографически валидно в ISO)
    active = [n for n in candidates if n.get("start", "") <= month_key_first_day(month_key)]
    if not active:
        return None
    active.sort(key=lambda n: n.get("start", ""))
    return active[-1]


def month_key_first_day(month_key):
    """Первый день месяца по ключу периода 'Январь 2025' -> '2025-01-01'."""
    try:
        parts = str(month_key).split()
        y = parts[-1]
        name = " ".join(parts[:-1])
        m = {"Январь": "01", "Февраль": "02", "Март": "03", "Апрель": "04", "Май": "05",
             "Июнь": "06", "Июль": "07", "Август": "08", "Сентябрь": "09", "Октябрь": "10",
             "Ноябрь": "11", "Декабрь": "12"}[name]
        return f"{y}-{m}-01"
    except Exception:
        return ""


def is_full_month(start, end):
    """Полный ли календарный месяц покрывает период (даты с обоих концов по 1-е и концу)."""
    try:
        d1 = str(start).strip()
        d2 = str(end).strip()
        if len(d1) < 8 or len(d2) < 8:
            return False
        y1, m1, day1 = d1[:4], d1[5:7], d1[8:10]
        y2, m2, day2 = d2[:4], d2[5:7], d2[8:10]
        if day1 == "" or day2 == "":
            return False
        return day1 == "01" and day2 == end_of_month(y2, m2)
    except Exception:
        return False


def end_of_month(y, m):
    return ("31", "28", "31", "30", "31", "30", "31", "31", "30", "31", "30", "31")[int(m) - 1]


def _float(v):
    try:
        f = float(str(v).replace(" ", "").replace("\u00a0", "").replace(",", "."))
        if f != f:  # nan
            return None
        return f
    except Exception:
        return None


def decide(row, normatives, shops_map, params):
    """Применяет правила 1–8 к строке начислений.

    Возвращает dict:
      {"status": ..., "rule": <int|None>, "to_exception": bool,
       "exception_reason": ..., "action": ...,
       "out": {13 колонок}|None}  # out только для строк со сверкой (статус Превышение/В норме)
    """
    porog = float(params.get("porog_prevysheniya", 0.10))
    # нормализуем ключи строки (устойчивость к вариантам заголовков)
    def g(*names):
        for n in names:
            if n in row and row[n] is not None:
                return row[n]
        return None

    shop_raw = g("shop", "shop_id", "ID магазина", "id_магазина", "магазин")
    period = g("period", "Период", "месяц")
    kw = g("kw", "consumption", "Потребление", "потребление")
    unit = str(g("unit", "Единица измерения", "единица") or "").strip()

    shop_id = normalize_id(shop_raw)

    # --- Правило 1: нет ID магазина, периода или потребления ---
    missing = []
    if shop_raw is None or str(shop_raw).strip() == "":
        missing.append("ID магазина")
    if period is None or str(period).strip() == "":
        missing.append("периода")
    if kw is None or str(kw).strip() == "":
        missing.append("потребления")
    if missing:
        return {"status": "Требуется уточнение", "rule": 1, "to_exception": True,
                "exception_reason": "нет " + ", ".join(missing),
                "action": "Проверить исходный документ и восполнить данные",
                "out": None}

    # --- Правило 2: магазин не найден в справочнике ---
    if shop_id not in shops_map:
        return {"status": "Требуется уточнение", "rule": 2, "to_exception": True,
                "exception_reason": "магазин не найден",
                "action": "Проверить ID магазина и справочник магазинов",
                "out": None}

    # --- Правило 3: дубль (магазин, период, номер документа, тип начисления) ---
    # Обрабатывается на уровне набора строк в движке; здесь сигнализируем.
    # (см. sverka.py: повторная строка помечается до вызова decide)

    # --- Правило 4: перерасчёт ---
    if str(g("type", "Тип начисления", "тип") or "").strip().lower() == "перерасчёт":
        return {"status": "Исключение: перерасчёт", "rule": 4, "to_exception": True,
                "exception_reason": "перерасчёт",
                "action": "Сверить вручную: корректировка за ранее оплаченный период",
                "out": None}

    # --- Правило 5: неполный месяц ---
    start = g("start", "Начало периода")
    end = g("end", "Конец периода")
    if not is_full_month(start, end):
        return {"status": "Исключение: неполный месяц", "rule": 5, "to_exception": True,
                "exception_reason": "неполный месяц",
                "action": "Проверить период: открытие/закрытие ТТ или смена счётчика",
                "out": None}

    # --- Правило 6: нет норматива на магазин и период (с учётом версии) ---
    norm = pick_normative(normatives, shop_id, str(period).strip())
    if norm is None:
        return {"status": "Требуется уточнение", "rule": 6, "to_exception": True,
                "exception_reason": "нет норматива",
                "action": "Дополнить нормативную базу на магазин и период",
                "out": None}

    # --- Правило 7: единицы не совпадают ---
    norm_unit = str(norm.get("unit") or "").strip()
    if norm_unit and unit and NormUnit(_u(unit)) != NormUnit(_u(norm_unit)):
        return {"status": "Требуется уточнение", "rule": 7, "to_exception": True,
                "exception_reason": "несовпадение единиц",
                "action": "Уточнить корректную единицу измерения",
                "out": None}

    # --- Правило 8: сверка ---
    n_kw = _float(norm.get("n_kw"))
    n_rub = _float(norm.get("n_rub"))
    f_kw = _float(kw)
    # сумма без НДС
    f_rub = _float(g("snds", "Сумма без НДС")) or _float(g("snds_all", "Сумма с НДС"))

    if n_kw is None or f_kw is None:
        return {"status": "Требуется уточнение", "rule": 6, "to_exception": True,
                "exception_reason": "нет норматива",
                "action": "Дополнить нормативную базу",
                "out": None}

    dev_kw = norm_pct((f_kw - n_kw) / n_kw * 100)
    dev_rub = None
    if n_rub and f_rub:
        dev_rub = norm_pct((f_rub - n_rub) / n_rub * 100)

    # превышение, если отклонение по кВт·ч ИЛИ по сумме строго больше порога
    exceeded = (dev_kw is not None and dev_kw > porog * 100) or \
               (dev_rub is not None and dev_rub > porog * 100)
    status = "Превышение" if exceeded else "В норме"

    def _fmt(v):
        return "—" if v is None else f"{v:g}"

    out = {
        "ID магазина": shop_id,
        "Период": str(period).strip(),
        "Потребление, кВт·ч": f_kw,
        "Начислено без НДС, руб.": f_rub if f_rub is not None else "",
        "Норматив, кВт·ч": n_kw,
        "Норматив, руб.": n_rub if n_rub is not None else "",
        "Версия норматива": str(norm.get("version") or ""),
        "Отклонение, кВт·ч": norm_pct(f_kw - n_kw),
        "Отклонение, % (кВт·ч)": dev_kw,
        "Отклонение, руб.": norm_pct(f_rub - n_rub) if (n_rub and f_rub) else "",
        "Отклонение, % (руб.)": dev_rub if dev_rub is not None else "",
        "Статус": status,
        "Обоснование": f"Начисление {_fmt(f_kw)} кВт·ч / {_fmt(f_rub)} руб. сравнено с "
                       f"нормативом {_fmt(n_kw)} кВт·ч / {_fmt(n_rub)} руб. "
                       f"(версия {norm.get('version')}), отклонение {_fmt(dev_kw)}% / {_fmt(dev_rub)}%",
    }
    return {"status": status, "rule": 8, "to_exception": False,
            "exception_reason": "", "action": "", "out": out}


class NormUnit:
    """Сравнение единиц физически: кВт и кВт·ч — разные величины."""
    _CANON = {
        "квт": "квт·ч" if False else "квт",  # специальный случай
    }

    def __init__(self, s):
        self.s = s

    def __eq__(self, other):
        return self.canon(other.s) == self.canon(self.s)

    @staticmethod
    def canon(s):
        t = "".join(ch.lower() for ch in s if ch.isalnum() and ch not in "·м2м³")
        # 'кВт' -> 'квт', 'кВт·ч' -> 'квтч', 'кВтч' -> 'квтч'
        if t == "квт":
            return "квт"
        if t in ("квтч", "квт·ч"):
            return "квтч"
        # м2, м3
        m = {"м2": "м2", "м3": "м3", "квадр": "м2"}
        return t


def _u(v):
    return str(v or "").strip()