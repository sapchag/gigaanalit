# -*- coding: utf-8 -*-
"""Сравнение результата агента с эталоном и подсчёт метрик.

Используется для контрольных прогонов: подаём на вход движку те же файлы, что
использовал генератор эталона, затем сравниваем result.xlsx с expected_result.xlsx.

Метрики:
  * доля строк, полностью совпавших с эталоном (по всем полям листа);
  * точность по листам;
  * число выдуманных значений (в эталоне поле пустое/прочерк, а в результате
    заполнено — должно быть 0);
  * воспроизводимость между прогонами.

Только стандартная библиотека и openpyxl.
"""
import os
import sys
from openpyxl import load_workbook

SHEETS = ["Отклонения", "Реестр исключений", "Журнал решений"]


def read_sheet(path, sheet):
    wb = load_workbook(path, data_only=True)
    ws = wb[sheet]
    rows = list(ws.iter_rows(values_only=True))
    header = [str(h).strip() for h in rows[0]]
    data = []
    for r in rows[1:]:
        if all((v is None or str(v).strip() == "") for v in r):
            continue
        norm = []
        for v in r:
            if v is None or str(v).strip() == "":
                norm.append("")
            elif isinstance(v, float):
                norm.append(f"{v:.4f}")
            else:
                norm.append(str(v).strip())
        data.append(norm)
    return header, data


def compare(expected_path, result_path):
    """Сравнить два файла; вернуть словарь с метриками по листам и суммарно."""
    out = {"per_sheet": {}}
    total_rows = 0
    total_matched = 0
    total_invented = 0
    sheets_ok = True
    for sh in SHEETS:
        e_h, e_d = read_sheet(expected_path, sh)
        r_h, r_d = read_sheet(result_path, sh)
        headers_ok = e_h == r_h
        rows_ok = len(e_d) == len(r_d)
        matched = 0
        invented = 0
        if rows_ok:
            for ev, rv in zip(e_d, r_d):
                if ev == rv:
                    matched += 1
                else:
                    # выдуманное значение: в эталоне пусто, в результате заполнено
                    for x, y in zip(ev, rv):
                        if x == "" and y != "":
                            invented += 1
        else:
            sheets_ok = False
        total_rows += len(r_d)
        total_matched += matched
        total_invented += invented
        acc = (matched / len(r_d)) if r_d else 1.0
        out["per_sheet"][sh] = {
            "rows": len(r_d), "headers_ok": headers_ok, "rows_ok": rows_ok,
            "matched": matched, "accuracy": round(acc, 4), "invented": invented,
        }
        if not headers_ok or not rows_ok:
            sheets_ok = False
    out["total_rows"] = total_rows
    out["total_matched"] = total_matched
    out["overall_accuracy"] = round(total_matched / total_rows, 4) if total_rows else 1.0
    out["invented"] = total_invented
    out["form_ok"] = sheets_ok
    return out


def main():
    expected = sys.argv[1]
    results = sys.argv[2:]  # один или несколько прогонов
    if not results:
        print("Usage: compare.py <expected.xlsx> <result1.xlsx> [result2.xlsx ...]")
        sys.exit(1)
    report = {}
    for p in results:
        report[os.path.basename(p)] = compare(expected, p)

    import json
    print(json.dumps(report, ensure_ascii=False, indent=2))

    # Воспроизводимость: одинаковый ли результат у всех прогонов
    if len(results) > 1:
        base = read_sheets_key(results[0])
        same = all(read_sheets_key(p) == base for p in results[1:])
        print("Воспроизводимость между прогонами:", "СОВПАДАЕТ" if same else "ОТЛИЧАЕТСЯ")


def read_sheets_key(path):
    key = []
    for sh in SHEETS:
        h, d = read_sheet(path, sh)
        key.append((h, d))
    return key


if __name__ == "__main__":
    main()