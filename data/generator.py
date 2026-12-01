# -*- coding: utf-8 -*-
"""Генератор синтетических данных и эталона для агента сверки коммунальных платежей.

Создаёт три .xlsx файла:
  * charges.xlsx      — начисления за электроэнергию;
  * normatives.xlsx   — нормативы потребления по магазинам и периодам;
  * shops.xlsx        — справочник магазинов.
и эталон expected_result.xlsx с правильным результатом по каждой строке
(лист «Отклонения», «Реестр исключений», «Журнал решений»).

Эталон строится тем же ядром правил (core_rules.decide), что и движок агента,
поэтому соответствует описанным в задании правилам.  Данные детерминированы
(фиксированный seed) — файлы пересоздаются идентично.

Использует только openpyxl из внешних библиотек и стандартную библиотеку.
"""
import os
import random
import sys
from decimal import Decimal, ROUND_HALF_UP

from openpyxl import Workbook

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "out")
sys.path.insert(0, os.path.join(HERE, "..", "skill", "scripts"))
from core_rules import (normalize_id, pick_normative, decide)  # noqa: E402

os.makedirs(OUT, exist_ok=True)

rng = random.Random(20261201)


def r2(x):
    return Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


# ----------------------------------------------------------------------------
# 1. Справочник магазинов
# ----------------------------------------------------------------------------
SHOPS = [
    {"id": "M-1",  "name": "Магазин «Северный»",   "ls": "LS-1001", "meter": 100011, "area": 320, "hours": "10-22", "state": "работает"},
    {"id": "M-2",  "name": "Магазин «Южный»",       "ls": "LS-1002", "meter": 100012, "area": 410, "hours": "09-23", "state": "работает"},
    {"id": "M-3",  "name": "Магазин «Восточный»",   "ls": "LS-1003", "meter": 100013, "area": 250, "hours": "10-21", "state": "работает"},
    {"id": "M-4",  "name": "Магазин «Западный»",    "ls": "LS-1004", "meter": 100014, "area": 180, "hours": "11-20", "state": "работает"},
    {"id": "M-5",  "name": "Магазин «Центральный»", "ls": "LS-1005", "meter": 100015, "area": 520, "hours": "08-23", "state": "работает"},
    {"id": "M-6",  "name": "Магазин «Парковый»",    "ls": "LS-1006", "meter": 100016, "area": 300, "hours": "10-22", "state": "работает"},
    {"id": "M-0007",  "name": "Магазин «Речной»",   "ls": "LS-1007", "meter": 100017, "area": 390, "hours": "09-22", "state": "работает"},
    {"id": "M-8",  "name": "Магазин «Лесной»",      "ls": "LS-1008", "meter": 100018, "area": 275, "hours": "10-22", "state": "работает"},
    {"id": "M-9",  "name": "Магазин «Солнечный»",   "ls": "LS-1009", "meter": 100019, "area": 445, "hours": "09-21", "state": "закрыт"},
    {"id": "M-10", "name": "Магазин «Звёздный»",    "ls": "LS-1010", "meter": 100020, "area": 210, "hours": "11-21", "state": "работает"},
]

# ----------------------------------------------------------------------------
# 2. Периоды и сезонные коэффициенты
# ----------------------------------------------------------------------------
PERIODS = ["Январь 2025", "Февраль 2025", "Март 2025"]
SEASON = {"Январь 2025": 1.15, "Февраль 2025": 1.05, "Март 2025": 0.95}
MONTH_FULL = {"Январь 2025": "2025-01-01|2025-01-31",
              "Февраль 2025": "2025-02-01|2025-02-28",
              "Март 2025": "2025-03-01|2025-03-31"}

# Базовый норматив (кВт·ч, руб. без НДС) до сезонного коэффициента
BASE_NORM = {
    "M-1": (1200, 9000), "M-2": (1500, 11800), "M-3": (900, 7000), "M-4": (650, 5000),
    "M-5": (1900, 15000), "M-6": (1100, 8600), "M-7": (1400, 10900), "M-8": (1000, 7800),
    "M-10": (760, 5900),
}
# Вторая версия норматива (переопределяет базовую для конкретного периода)
V2 = {
    ("M-3", "Март 2025"): (950, 7400, "2025-03-01"),
    ("M-5", "Февраль 2025"): (2000, 16000, "2025-02-01"),
    ("M-5", "Март 2025"): (2000, 16000, "2025-03-01"),
}

# Параметры правил (как в references/params.json)
PARAMS = {"porog_prevysheniya": 0.10}


# Магазин M-4 закрыл норматив на Март (нет норматива на магазин и период) — ловушка
NO_NORM = {("M-4", "Март 2025")}


def build_normatives():
    """Список dict нормативов."""
    norms = []
    for shop_id, (bk, br) in BASE_NORM.items():
        for p in PERIODS:
            if (shop_id, p) in NO_NORM:
                continue
            start = "2024-01-01"
            nk = bk; nr = br
            if (shop_id, p) in V2:
                nk, nr, start = V2[(shop_id, p)]
            # сезонный коэффициент
            n_kw = round(nk * SEASON[p], 1)
            n_rub = r2(Decimal(str(nr)) * Decimal(str(SEASON[p])))
            norms.append({
                "shop": shop_id, "period": p, "n_kw": n_kw, "unit": "кВт·ч",
                "n_rub": n_rub,
                "version": "v2" if (shop_id, p) in V2 else "v1",
                "start": start, "desc": "сезонный норматив",
            })
    return norms


NORMATIVES = build_normatives()
SHOPS_MAP = {normalize_id(s["id"]): s for s in SHOPS}


# ----------------------------------------------------------------------------
# 3. Начисления
# ----------------------------------------------------------------------------
def dev_values(shop_id, period, dev):
    """Фактические потребление и сумма с отклонением dev (доля) от действующего норматива."""
    norm = pick_normative(NORMATIVES, shop_id, period)
    f_kw = round(float(norm["n_kw"]) * (1 + dev), 1)
    f_rub = r2(Decimal(str(norm["n_rub"])) * Decimal(str(1 + dev)))
    return f_kw, f_rub


def charge(shop, period, doc, ctype, kw, unit, tariff, snds, id_repr=None):
    start, end = MONTH_FULL[period].split("|") if period else ("—", "—")
    shop_data = SHOPS_MAP.get(normalize_id(id_repr if id_repr else shop), {})
    row = {
        "shop": shop, "period": period, "start": start, "end": end,
        "doc": doc, "type": ctype, "kw": kw, "unit": unit, "tariff": tariff,
        "snds": snds,
    }
    if id_repr is not None:
        row["shop"] = id_repr  # исходное написание ID (может отличаться от канонического)
    # сопутствующие поля
    row["ls"] = shop_data.get("ls")
    row["meter"] = shop_data.get("meter")
    row["nds"] = r2(Decimal(str(snds)) * Decimal("0.20")) if snds else None
    row["snds_all"] = r2(Decimal(str(snds)) * Decimal("1.20")) if snds else None
    return row


CHARGES = []
_doc = [5001]


def ndoc():
    _doc[0] += 1
    return f"DOC-{_doc[0]}"


# --- Январь 2025 ---
kw, s = dev_values("M-1", "Январь 2025", 0.05); CHARGES.append(charge("M-1", "Январь 2025", ndoc(), "основное", kw, "кВт·ч", 3.5, s))
kw, s = dev_values("M-2", "Январь 2025", 0.03); CHARGES.append(charge("M-2", "Январь 2025", ndoc(), "основное", kw, "кВт·ч", 3.5, s))
kw, s = dev_values("M-4", "Январь 2025", -0.06); CHARGES.append(charge("M-4", "Январь 2025", ndoc(), "основное", kw, "кВт·ч", 3.5, s))
kw, s = dev_values("M-5", "Январь 2025", 0.25); CHARGES.append(charge("M-5", "Январь 2025", ndoc(), "основное", kw, "кВт·ч", 3.5, s))
kw, s = dev_values("M-10", "Январь 2025", 0.02); CHARGES.append(charge("M-10", "Январь 2025", ndoc(), "основное", kw, "кВт·ч", 3.5, s))
# M-4 второй раз, но ID написан иначе (нижний регистр + пробелы) — проверка приведения ID
kw, s = dev_values("M-4", "Январь 2025", -0.06)
CHARGES.append(charge("m-4 ", "Январь 2025", ndoc(), "основное", kw, "кВт·ч", 3.5, s, id_repr="m-4 "))
# без ID магазина -> требуется уточнение (правило 1)
CHARGES.append(charge(None, "Январь 2025", ndoc(), "основное", 500, "кВт·ч", 3.5, 3800))
# без периода -> требуется уточнение (правило 1)
CHARGES.append(charge("M-7", None, ndoc(), "основное", 1300, "кВт·ч", 3.5, 10000))

# --- Февраль 2025 ---
kw, s = dev_values("M-7", "Февраль 2025", 0.04); CHARGES.append(charge("M-7", "Февраль 2025", ndoc(), "основное", kw, "кВт·ч", 3.5, s))
kw, s = dev_values("M-8", "Февраль 2025", 0.12); CHARGES.append(charge("M-8", "Февраль 2025", ndoc(), "основное", kw, "кВт·ч", 3.5, s))
# на границе порога dev +10% -> в норме (не строго > 10%)
kw, s = dev_values("M-10", "Февраль 2025", 0.10); CHARGES.append(charge("M-10", "Февраль 2025", ndoc(), "основное", kw, "кВт·ч", 3.5, s))
kw, s = dev_values("M-5", "Февраль 2025", 0.18); CHARGES.append(charge("M-5", "Февраль 2025", ndoc(), "основное", kw, "кВт·ч", 3.5, s))
kw, s = dev_values("M-1", "Февраль 2025", 0.06); CHARGES.append(charge("M-1", "Февраль 2025", ndoc(), "основное", kw, "кВт·ч", 3.5, s))
# дубль: тот же магазин, период, документ и тип, что предыдущая M-1 за Февраль
dup_doc = CHARGES[-1]["doc"]
CHARGES.append(charge("M-1", "Февраль 2025", dup_doc, "основное", kw, "кВт·ч", 3.5, s))
# неполный месяц: M-3 открылся 20.02
c = charge("M-3", "Февраль 2025", ndoc(), "основное", 300, "кВт·ч", 3.5, 2280)
c["start"], c["end"] = "2025-02-20", "2025-02-28"; CHARGES.append(c)
# перерасчёт: M-6
kw, s = dev_values("M-6", "Февраль 2025", 0.0); CHARGES.append(charge("M-6", "Февраль 2025", ndoc(), "перерасчёт", kw, "кВт·ч", 3.5, s))
# без потребления -> требуется уточнение (правило 1)
CHARGES.append(charge("M-8", "Февраль 2025", ndoc(), "основное", None, "кВт·ч", 3.5, 7800))

# --- Март 2025 ---
kw, s = dev_values("M-1", "Март 2025", 0.05); CHARGES.append(charge("M-1", "Март 2025", ndoc(), "основное", kw, "кВт·ч", 3.5, s))
kw, s = dev_values("M-3", "Март 2025", 0.15); CHARGES.append(charge("M-3", "Март 2025", ndoc(), "основное", kw, "кВт·ч", 3.5, s))
kw, s = dev_values("M-5", "Март 2025", 0.20); CHARGES.append(charge("M-5", "Март 2025", ndoc(), "основное", kw, "кВт·ч", 3.5, s))
kw, s = dev_values("M-6", "Март 2025", -0.03); CHARGES.append(charge("M-6", "Март 2025", ndoc(), "основное", kw, "кВт·ч", 3.5, s))
# несовпадение единиц: начисление в кВт (норматив в кВт·ч) -> правило 7
CHARGES.append(charge("M-2", "Март 2025", ndoc(), "основное", 1500, "кВт", 3.5, 14250))
# нет норматива на магазин и период (M-4 на Март) -> правило 6
CHARGES.append(charge("M-4", "Март 2025", ndoc(), "основное", 600, "кВт·ч", 3.5, 4560))
# M-9 закрыт и норматива нет -> правило 6
CHARGES.append(charge("M-9", "Март 2025", ndoc(), "основное", 300, "кВт·ч", 3.5, 2280))
# магазин не найден в справочнике (M-99) -> правило 2
CHARGES.append(charge("M-99", "Март 2025", ndoc(), "основное", 800, "кВт·ч", 3.5, 6400))


# ----------------------------------------------------------------------------
# 4. Вычисление эталона (ядро правил)
# ----------------------------------------------------------------------------
def build_expected():
    """Возвращает (deviations, exceptions, journal) по каждой строке начислений."""
    seen = set()
    deviations, exceptions, journal = [], [], []

    def _row_dict(c):
        return {
            "shop": c["shop"], "period": c["period"],
            "start": c.get("start"), "end": c.get("end"),
            "type": c.get("type"), "kw": c.get("kw"), "unit": c.get("unit"),
            "snds": c.get("snds"), "snds_all": c.get("snds_all"),
        }

    for c in CHARGES:
        sid = normalize_id(c["shop"])
        key = (sid, str(c.get("period") or "").strip(), str(c.get("doc") or "").strip(),
               str(c.get("type") or "").strip().lower())
        if key in seen:
            res = {"status": "Исключение: дубль", "rule": 3, "to_exception": True,
                   "exception_reason": "дубль",
                   "action": "Удалить повторную строку, оставить первую", "out": None}
        else:
            seen.add(key)
            res = decide(_row_dict(c), NORMATIVES, SHOPS_MAP, PARAMS)

        journal.append({"id": sid if sid else c.get("shop"), "period": str(c.get("period") or "").strip(),
                        "doc": c.get("doc"), "type": c.get("type"), "rule": res.get("rule"),
                        "status": res.get("status"), "reason": res.get("exception_reason")
                        or (res["out"]["Обоснование"] if res.get("out") else "")})
        if res.get("to_exception"):
            exceptions.append({"id": sid if sid else c.get("shop"), "period": str(c.get("period") or "").strip(),
                               "type": c.get("type"), "doc": c.get("doc"), "status": res.get("status"),
                               "reason": res.get("exception_reason"), "action": res.get("action")})
        else:
            deviations.append(res["out"])
    return deviations, exceptions, journal


EXPECTED = build_expected()


# ----------------------------------------------------------------------------
# 5. Запись файлов
# ----------------------------------------------------------------------------
def write_sheets(wb, deviations, exceptions, journal, with_headers=True):
    dcols = ["ID магазина", "Период", "Потребление, кВт·ч", "Начислено без НДС, руб.",
             "Норматив, кВт·ч", "Норматив, руб.", "Версия норматива", "Отклонение, кВт·ч",
             "Отклонение, % (кВт·ч)", "Отклонение, руб.", "Отклонение, % (руб.)", "Статус", "Обоснование"]
    ws1 = wb.active; ws1.title = "Отклонения"
    if with_headers: ws1.append(dcols)
    for d in deviations:
        ws1.append([d.get(c, "") for c in dcols])

    ws2 = wb.create_sheet("Реестр исключений")
    ecols = ["ID магазина", "Период", "Тип начисления", "Номер документа", "Статус", "Причина", "Действие для человека"]
    if with_headers: ws2.append(ecols)
    for e in exceptions:
        ws2.append([e.get("id", ""), e.get("period", ""), e.get("type", ""),
                    e.get("doc", ""), e.get("status", ""), e.get("reason", ""), e.get("action", "")])

    ws3 = wb.create_sheet("Журнал решений")
    jcols = ["ID магазина", "Период", "Номер документа", "Тип начисления", "Правило", "Статус", "Основание"]
    if with_headers: ws3.append(jcols)
    for j in journal:
        ws3.append([j.get("id", ""), j.get("period", ""), j.get("doc", ""),
                    j.get("type", ""), j.get("rule", ""), j.get("status", ""), j.get("reason", "")])


def write_input_files():
    # Начисления
    wb = Workbook(); ws = wb.active; ws.title = "Начисления"
    ws.append(["ID магазина", "Лицевой счёт", "Счётчик", "Период (месяц)", "Начало периода",
               "Конец периода", "Номер документа", "Тип начисления", "Потребление",
               "Единица измерения", "Тариф", "Сумма без НДС", "НДС", "Сумма с НДС"])
    for c in CHARGES:
        # для строк без ID/периода/потребления пишем прочерк, чтобы колонка осталась
        ws.append([c.get("shop") or "—", c.get("ls") or "—", c.get("meter") or "—",
                   c.get("period") or "—", c.get("start"), c.get("end"), c.get("doc"),
                   c.get("type"), c.get("kw") if c.get("kw") is not None else "—",
                   c.get("unit"), c.get("tariff"), c.get("snds"), c.get("nds"), c.get("snds_all")])
    wb.save(os.path.join(OUT, "charges.xlsx"))

    # Нормативы
    wb = Workbook(); ws = wb.active; ws.title = "Нормативы"
    ws.append(["ID магазина", "Период (месяц)", "Норматив потребления", "Единица измерения",
               "Норматив суммы (руб. без НДС)", "Версия", "Действует с", "Описание расчёта"])
    for n in NORMATIVES:
        ws.append([n["shop"], n["period"], n["n_kw"], n["unit"], n["n_rub"], n["version"], n["start"], n["desc"]])
    wb.save(os.path.join(OUT, "normatives.xlsx"))

    # Справочник
    wb = Workbook(); ws = wb.active; ws.title = "Справочник магазинов"
    ws.append(["ID магазина", "Название", "Лицевой счёт", "Счётчик", "Площадь (м²)", "Режим работы", "Состояние"])
    for s in SHOPS:
        ws.append([s["id"], s["name"], s["ls"], s["meter"], s["area"], s["hours"], s["state"]])
    wb.save(os.path.join(OUT, "shops.xlsx"))


def write_expected():
    wb = Workbook()
    write_sheets(wb, EXPECTED[0], EXPECTED[1], EXPECTED[2])
    wb.save(os.path.join(OUT, "expected_result.xlsx"))


if __name__ == "__main__":
    write_input_files()
    write_expected()
    d, e, j = EXPECTED
    print(f"Магазинов: {len(SHOPS)}; Нормативов: {len(NORMATIVES)}; Начислений: {len(CHARGES)}")
    print(f"Эталон: отклонений {len(d)}, исключений {len(e)}, журнал {len(j)}")
    from collections import Counter
    print("Статусы исключений:", dict(Counter(x["status"] for x in e)))
    print("Файлы записаны в:", OUT)