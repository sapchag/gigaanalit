# -*- coding: utf-8 -*-
"""Движок сверки начислений за электроэнергию с нормативами.

Запуск:
    python sverka.py <каталог_входа> <каталог_выхода>
      или
    python sverka.py --charges=начисления.xlsx --normatives=нормативы.xlsx --shops=справочник.xlsx --out=папка

Вход: три файла Excel (.xlsx). Нужные колонки находятся по заголовкам, а не по
номеру, поэтому порядок колонок и лишние колонки не важны.

Выход: файл result.xlsx с тремя листами:
  * Отклонения         — 13 колонок (заданный порядок);
  * Реестр исключений  — строки без сверки с причиной и действием;
  * Журнал решений     — по каждой исходной строке: номер правила и основание.

Используются только стандартная библиотека и openpyxl.
"""
import argparse
import json
import os
import re
import sys
from decimal import Decimal

from openpyxl import Workbook, load_workbook

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from core_rules import decide, normalize_id, r2  # noqa: E402

REFS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "references")
DEFAULT_PARAMS = os.path.join(REFS_DIR, "params.json")

# Колонки листа «Отклонения» в заданном порядке.
DEVIATION_COLUMNS = [
    "ID магазина", "Период", "Потребление, кВт·ч", "Начислено без НДС, руб.",
    "Норматив, кВт·ч", "Норматив, руб.", "Версия норматива",
    "Отклонение, кВт·ч", "Отклонение, % (кВт·ч)",
    "Отклонение, руб.", "Отклонение, % (руб.)", "Статус", "Обоснование",
]

EXCEPTION_COLUMNS = [
    "ID магазина", "Период", "Тип начисления", "Номер документа",
    "Статус", "Причина", "Действие для человека",
]


# --------------------------------------------------------------------------
# Чтение заголовков
# --------------------------------------------------------------------------
def find_header_row(sheet):
    """Выбрать строку-заголовок: строка, содержащая наибольшее число
    похожих на заголовок ячеек (непустых, по большей части текстовых)."""
    best = None
    best_score = -1
    for r in range(1, min(sheet.max_row, 20) + 1):
        vals = [sheet.cell(row=r, column=c).value for c in range(1, sheet.max_column + 1)]
        nonempty = [v for v in vals if v is not None and str(v).strip() != ""]
        score = len(nonempty)
        if score > best_score:
            best_score = score
            best = r
    return best if best else 1


def normalize_header(s):
    """Приводим заголовок к сопоставимому виду для поиска по имени."""
    if s is None:
        return ""
    t = str(s).lower()
    t = t.replace("\n", " ")
    t = " ".join(t.split())
    return t


# Синонимы заголовков -> канонический ключ строки
HEADER_MAP = {
    "ID магазина": ["ид магазина", "id магазина", "ид то", "id то", "код магазина", "магазин id", "магазин"],
    "Период": ["период", "период (месяц)", "месяц", "расчетный период", "расчётный период", "период начисления"],
    "Начало периода": ["начало периода", "дата начала", "начало", "дата начала периода"],
    "Конец периода": ["конец периода", "дата окончания", "конец", "дата окончания периода"],
    "Номер документа": ["номер документа", "номер счета", "документ", "счет", "номер"],
    "Тип начисления": ["тип начисления", "тип", "вид начисления"],
    "Потребление": ["потребление", "потребление квт·ч", "объем", "расход квт·ч", "потреблено квт·ч", "потребление, квт·ч", "потреблено"],
    "Единица измерения": ["единица измерения", "ед. изм.", "единица", "ед изм"],
    "Тариф": ["тариф", "ставка"],
    "Сумма без НДС": ["сумма без ндс", "сумма без ндс, руб", "без ндс руб", "начислено без ндс", "начислено без ндс, руб"],
    "Сумма с НДС": ["сумма с ндс", "сумма с ндс, руб", "с ндс"],
    "НДС": ["ндс", "сумма ндс"],

    # нормативы
    "Норматив": ["норматив", "норматив потребления", "норма"],
    "Норматив суммы": ["норматив суммы", "норматив, руб", "норматив руб", "норматив суммы, руб"],
    "Версия": ["версия", "версия норматива", "номер версии"],
    "Действует с": ["действует с", "дата начала действия", "действует", "с даты"],
    "Описание расчёта": ["описание расчёта", "описание расчета", "описание"],

    # справочник
    "Название": ["название", "наименование", "имя магазина", "название магазина"],
    "Площадь (м²)": ["площадь (м²)", "площадь", "площадь м2", "площадь квм"],
    "Режим работы": ["режим работы", "график работы", "часы работы"],
    "Состояние": ["состояние", "статус магазина", "состояние магазина"],
    "Лицевой счёт": ["лицевой счёт", "лицевой счет", "л/с", "л/сч", "класс", "лицевой"],
    "Счётчик": ["счётчик", "счетчик", "номер счётчика", "номер счетчика"],
}

REVERSE = {alias: canon for canon, aliases in HEADER_MAP.items() for alias in aliases}
# Сортировка по длине для матчинга по вхождению (самые специфичные первыми)
ALIAS_SORTED = sorted(REVERSE.items(), key=lambda kv: len(kv[0]), reverse=True)

# Значения-плейсхолдеры, означающие «данных нет»
MISSING_VALS = {"", "—", "–", "-", "–", "н/д", "н.д", "н/d", "null", "none", "нет", "-1"}


def is_missing(v):
    if v is None:
        return True
    s = str(v).strip().lower()
    return s in MISSING_VALS


def map_columns(sheet, header_row):
    """Сопоставить номера колонок с каноническими ключами.

    Сначала ищем точное совпадение нормализованного заголовка, затем — вхождение
    наиболее специфичного синонима. Это позволяет находить колонки даже при
    лишних словах в заголовке, например «Норматив суммы (руб. без НДС)».
    """
    mapping = {}
    for c in range(1, sheet.max_column + 1):
        raw = sheet.cell(row=header_row, column=c).value
        h = normalize_header(raw)
        if not h:
            continue
        canon = REVERSE.get(h)
        if canon is None:
            for alias, canonical in ALIAS_SORTED:
                if alias and alias in h:
                    canon = canonical
                    break
        if canon and canon not in mapping:
            mapping[canon] = c
    return mapping


def rows_to_dicts(sheet, mapping, header_row):
    """Прочитать данные построчно как список словарей (по каноническим ключам).

    Значения-плейсхолдеры (прочерк «—» и т.п.) приводятся к None, чтобы правило 1
    корректно определяло отсутствие поля.
    """
    result = []
    for r in range(header_row + 1, sheet.max_row + 1):
        d = {}
        empty = True
        for canon, c in mapping.items():
            v = sheet.cell(row=r, column=c).value
            if v is not None and str(v).strip() != "" and not is_missing(v):
                empty = False
            elif is_missing(v):
                v = None
            d[canon] = v
        if not empty:
            result.append(d)
    return result


def read_excel(path):
    """Открыть xlsx, вернуть (sheet)."""
    wb = load_workbook(path, data_only=True, read_only=True)
    return wb


# --------------------------------------------------------------------------
# Определение типов файлов
# --------------------------------------------------------------------------
def classify_file(path):
    """По заголовкам листа понять тип файла: charges | normatives | shops."""
    wb = read_excel(path)
    ws = wb[wb.sheetnames[0]]
    hr = find_header_row(ws)
    headers = [normalize_header(ws.cell(row=hr, column=c).value) for c in range(1, ws.max_column + 1)]
    joined = " | ".join(headers)
    if any(k in joined for k in ("норматив потребления", "норматив")) and \
       any(k in joined for k in ("версия", "действует с")):
        return "normatives"
    if any(k in joined for k in ("лицевой", "площадь", "режим работы", "название", "справочник")):
        return "shops"
    if any(k in joined for k in ("потребление", "тип начисления", "номер документа", "счетчик")):
        return "charges"
    return "charges"


# --------------------------------------------------------------------------
# Загрузка нормативов и справочника
# --------------------------------------------------------------------------
def load_shops(path):
    wb = read_excel(path)
    ws = wb[wb.sheetnames[0]]
    hr = find_header_row(ws)
    mp = map_columns(ws, hr)
    rows = rows_to_dicts(ws, mp, hr)
    shops = {}
    for row in rows:
        sid = normalize_id(row.get("ID магазина"))
        if not sid:
            continue
        shops[sid] = {
            "id": sid,
            "name": row.get("Название"),
            "ls": row.get("Лицевой счёт"),
            "meter": row.get("Счётчик"),
            "area": row.get("Площадь (м²)"),
            "hours": row.get("Режим работы"),
            "state": row.get("Состояние"),
        }
    return shops


def load_normatives(path):
    wb = read_excel(path)
    ws = wb[wb.sheetnames[0]]
    hr = find_header_row(ws)
    mp = map_columns(ws, hr)
    rows = rows_to_dicts(ws, mp, hr)
    norms = []
    for row in rows:
        sid = normalize_id(row.get("ID магазина"))
        if not sid:
            continue
        norms.append({
            "shop": sid,
            "period": str(row.get("Период") or "").strip(),
            "n_kw": row.get("Норматив"),
            "unit": str(row.get("Единица измерения") or "").strip(),
            "n_rub": row.get("Норматив суммы"),
            "version": str(row.get("Версия") or "").strip(),
            "start": str(row.get("Действует с") or "").strip(),
            "desc": str(row.get("Описание расчёта") or "").strip(),
        })
    return norms


# --------------------------------------------------------------------------
# Основная логика
# --------------------------------------------------------------------------
def run(charges_path, normatives_path, shops_path, out_dir, params_path=DEFAULT_PARAMS,
        params=None):
    os.makedirs(out_dir, exist_ok=True)

    if params is None:
        with open(params_path, "r", encoding="utf-8") as f:
            params = json.load(f)

    shops = load_shops(shops_path)
    normatives = load_normatives(normatives_path)

    # Читаем начисления, детектируем дубли
    wb = read_excel(charges_path)
    ws = wb[wb.sheetnames[0]]
    hr = find_header_row(ws)
    mp = map_columns(ws, hr)
    charge_rows = rows_to_dicts(ws, mp, hr)

    # Обогатим строки начислений полями из справочника (лицевой, счётчик) по ID
    enriched = []
    for row in charge_rows:
        sid = normalize_id(row.get("ID магазина"))
        row["_sid"] = sid
        sh = shops.get(sid)
        if sh:
            row["_shop_name"] = sh["name"]
        enriched.append(row)

    # Обнаружение дублей: ключ = (ID, период, номер документа, тип начисления)
    seen = set()
    dup_flags = {}
    for i, row in enumerate(enriched):
        key = (row.get("_sid"), str(row.get("Период") or "").strip(),
               str(row.get("Номер документа") or "").strip(),
               str(row.get("Тип начисления") or "").strip().lower())
        if key in seen:
            dup_flags[i] = True
        else:
            seen.add(key)
            dup_flags[i] = False

    deviations = []     # 13 колонок, в порядке
    exceptions = []     # реестр исключений
    journal = []        # журнал решений

    for i, row in enumerate(enriched):
        # переносим строку в словарь для decide
        r = {
            "shop": row.get("_sid"), "period": row.get("Период"),
            "start": row.get("Начало периода"), "end": row.get("Конец периода"),
            "type": row.get("Тип начисления"), "kw": row.get("Потребление"),
            "unit": row.get("Единица измерения"),
            "snds": row.get("Сумма без НДС"), "snds_all": row.get("Сумма с НДС"),
        }
        # дубль обрабатывается раньше правил
        if dup_flags[i]:
            res = {"status": "Исключение: дубль", "rule": 3, "to_exception": True,
                   "exception_reason": "дубль",
                   "action": "Удалить повторную строку, оставить первую",
                   "out": None}
        else:
            res = decide(r, normatives, shops, params)

        doc = row.get("Номер документа")
        journal.append({
            "ID магазина": row.get("_sid") if row.get("_sid") else (row.get("ID магазина") or ""),
            "Период": str(row.get("Период") or "").strip(),
            "Номер документа": doc,
            "Тип начисления": row.get("Тип начисления"),
            "Правило": res.get("rule") if res.get("rule") else "",
            "Статус": res.get("status"),
            "Основание": res.get("exception_reason") or (res["out"]["Обоснование"] if res.get("out") else ""),
        })

        if res.get("to_exception"):
            exceptions.append({
                "ID магазина": row.get("_sid") if row.get("_sid") else (row.get("ID магазина") or ""),
                "Период": str(row.get("Период") or "").strip(),
                "Тип начисления": row.get("Тип начисления"),
                "Номер документа": doc,
                "Статус": res.get("status"),
                "Причина": res.get("exception_reason"),
                "Действие для человека": res.get("action"),
            })
        else:
            deviations.append(res["out"])

    # Пишем результат
    out_path = os.path.join(out_dir, "result.xlsx")
    wb_out = Workbook()
    ws1 = wb_out.active
    ws1.title = "Отклонения"
    ws1.append(DEVIATION_COLUMNS)
    for row in deviations:
        vals = [row.get(c, "") for c in DEVIATION_COLUMNS]
        ws1.append(vals)

    ws2 = wb_out.create_sheet("Реестр исключений")
    ws2.append(EXCEPTION_COLUMNS)
    for row in exceptions:
        ws2.append([row.get(c, "") for c in EXCEPTION_COLUMNS])

    ws3 = wb_out.create_sheet("Журнал решений")
    jcols = ["ID магазина", "Период", "Номер документа", "Тип начисления",
             "Правило", "Статус", "Основание"]
    ws3.append(jcols)
    for row in journal:
        ws3.append([row.get(c, "") for c in jcols])

    wb_out.save(out_path)

    return {
        "out_path": out_path,
        "n_charges": len(enriched),
        "n_deviations": len(deviations),
        "n_exceptions": len(exceptions),
        "exceptions": [e["Статус"] for e in exceptions],
    }


def find_input_files(paths, dir_):
    """Распределить переданные файлы по типам."""
    files = [p for p in paths if os.path.isfile(p)]
    if not files and os.path.isdir(dir_):
        files = [os.path.join(dir_, f) for f in os.listdir(dir_)
                 if f.lower().endswith((".xlsx", ".xls"))]
    types = {"charges": None, "normatives": None, "shops": None}
    for f in files:
        t = classify_file(f)
        if types[t] is None:
            types[t] = f
    return types


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input", nargs="*", help="файлы Excel и/или каталог с ними")
    ap.add_argument("--charges", help="путь к файлу начислений")
    ap.add_argument("--normatives", help="путь к файлу нормативов")
    ap.add_argument("--shops", help="путь к справочнику магазинов")
    ap.add_argument("--out", default="out", help="каталог результата")
    ap.add_argument("--params", default=DEFAULT_PARAMS)
    args = ap.parse_args()

    charges = args.charges
    normatives = args.normatives
    shops = args.shops
    if not (charges and normatives and shops) and args.input:
        t = find_input_files(args.input, "")
        charges = charges or t["charges"]
        normatives = normatives or t["normatives"]
        shops = shops or t["shops"]

    missing = [name for name, v in (("начисления", charges), ("нормативы", normatives),
                                    ("справочник", shops)) if not v]
    if missing:
        print("Не найдены файлы: " + ", ".join(missing))
        sys.exit(2)

    res = run(charges, normatives, shops, args.out, args.params)
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()