#!/usr/bin/env python3
"""2029: податок на прибуток у помісячному CF 2029 і узгодження «Other» у P&L 2029.

  python3 -I scripts/fix_2029_cpt.py <вхід.xlsx> <вихід_openpyxl.xlsx>

- CF-2029 monthly, рядок 48 — як у 2028: березень — ПНП за IV кв. 2028, травень/серпень/листопад —
  ПНП за I/II/III кв. 2029 (з помісячної моделі року).
- ' P&L  2029', CY2029: деталі «Other» (251–257) з тим самим приростом, що й підсумок 250 (1 + AZ4).
"""
import sys
import warnings

import openpyxl

warnings.filterwarnings("ignore")


def main():
    src, out = sys.argv[1:3]
    wb = openpyxl.load_workbook(src)
    m = wb["CF-2029 monthly"]
    for c in "DEFGHIJKLMNO":
        m[f"{c}48"] = None
    m["D48"] = 0
    m["F48"] = "=-SUM(' P&L  2028'!M294:O294)*1000"
    m["H48"] = "=-SUM(' P&L  2029'!D294:F294)*1000"
    m["K48"] = "=-SUM(' P&L  2029'!G294:I294)*1000"
    m["N48"] = "=-SUM(' P&L  2029'!J294:L294)*1000"
    p = wb[" P&L  2029"]
    for r in range(251, 258):
        p[f"AW{r}"] = f"=P{r}*(1+$AZ$4)"
    wb.save(out)


if __name__ == "__main__":
    main()
