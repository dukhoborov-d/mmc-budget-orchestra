#!/usr/bin/env python3
"""Огляд аркушів бюджетного файлу.

  python3 scripts/dump_sheets.py <файл>                       # список аркушів і розміри
  python3 scripts/dump_sheets.py <файл> --sheet "P&L" --rows 1:60 [--cols A:R] [--formulas]

Без --formulas показує значення (з <назва>.calc.xlsx, якщо він є поруч).
"""
import argparse
import os
import warnings

import openpyxl
from openpyxl.utils import column_index_from_string

warnings.filterwarnings("ignore")


def main():
    p = argparse.ArgumentParser()
    p.add_argument("file")
    p.add_argument("--sheet")
    p.add_argument("--rows", default="1:40")
    p.add_argument("--cols")
    p.add_argument("--formulas", action="store_true")
    a = p.parse_args()

    path = a.file
    calc = os.path.splitext(path)[0] + ".calc.xlsx"
    if not a.formulas and os.path.exists(calc):
        path = calc
    wb = openpyxl.load_workbook(path, data_only=not a.formulas, read_only=False)

    if not a.sheet:
        for ws in wb.worksheets:
            print(f"{ws.title!r}\t{ws.max_row} рядків × {ws.max_column} колонок\t{ws.sheet_state}")
        return

    ws = wb[a.sheet]
    r1, r2 = (int(x) for x in a.rows.split(":"))
    if a.cols:
        c1, c2 = (column_index_from_string(x) for x in a.cols.split(":"))
    else:
        c1, c2 = 1, ws.max_column
    for r in range(r1, min(r2, ws.max_row) + 1):
        vals = []
        for c in range(c1, c2 + 1):
            v = ws.cell(r, c).value
            if v is not None:
                vals.append(f"{ws.cell(r, c).coordinate}={str(v)[:60]}")
        if vals:
            print(r, " | ".join(vals))


if __name__ == "__main__":
    main()
