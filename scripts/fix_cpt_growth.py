#!/usr/bin/env python3
"""ПНП у помісячних CF 2028–2029 — з урахуванням приросту OPEX (+10% / +19%).

  python3 -I scripts/fix_cpt_growth.py <вхід.xlsx> <вихід_openpyxl.xlsx>

У 'CF-YYYY monthly' додаються рядки:
  147 «PBT з приростом OPEX» = PBT помісячної моделі − приріст OPEX місяця
      (приріст статті = CY − YTD, розподілений за часткою місяця; банківські комісії — × AZ4);
  148 «ПНП з приростом OPEX» = рядок 147 × 18%.
Сума рядка 148 за рік = податок річного P&L. Платежі (рядок 48): березень — IV кв. попереднього року,
травень / серпень / листопад — I / II / III кв. поточного; більше нарахованого не сплачується.
"""
import sys
import warnings

import openpyxl
from openpyxl.styles import Font

warnings.filterwarnings("ignore")
MAIN = "' P&L  2027-2029 '"
LINES = [220, 221, 222, 223, 224, 225, 227, 232, 233, 234, 240, 244, 246, 247, 248, 249, 250, 259, 260, 261]
COLS = "DEFGHIJKLMNO"
YEARS = {2028: ("CF-2028 monthly", "' P&L  2028'", "AW"), 2029: ("CF-2029 monthly", "' P&L  2029'", "AX")}


def main():
    src, out = sys.argv[1:3]
    wb = openpyxl.load_workbook(src)
    for year, (cfs, plm, col) in YEARS.items():
        m = wb[cfs]
        m["C147"] = "PBT з приростом OPEX"
        m["C148"] = "ПНП з приростом OPEX (18%)"
        for c in COLS:
            growth = "+".join(
                f"({MAIN}!${col}${r}-{plm}!$P${r})*IFERROR({plm}!{c}{r}/{plm}!$P${r},1/12)" for r in LINES)
            m[f"{c}147"] = f"={plm}!{c}291-({growth})-{plm}!{c}245*{plm}!$AZ$4"
            m[f"{c}148"] = f"={c}147*0.18"
        m["P147"] = "=SUM(D147:O147)"
        m["P148"] = "=SUM(D148:O148)"
        for a in ("C147", "C148"):
            m[a].font = Font(bold=True)
        for c in "GHIJKLMNO":
            m[f"{c}48"] = None
        m["H48"] = "=-SUM(D148:F148)*1000"
        m["K48"] = "=-SUM(G148:I148)*1000"
        m["N48"] = "=-SUM(J148:L148)*1000"
    wb["CF-2029 monthly"]["F48"] = "=-SUM('CF-2028 monthly'!M148:O148)*1000"
    wb.save(out)


if __name__ == "__main__":
    main()
