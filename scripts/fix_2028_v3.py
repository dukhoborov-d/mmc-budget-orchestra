#!/usr/bin/env python3
"""2028 v3 на базі файлу Дмитра «Бюджет_2028_клод»: підсумки й показники P&L 2028 — формулами
в самій колонці; деталі 262–271 — з річної колонки CY2028; оренда офісу в CF/BS — рядки 2028 графіка IFRS 16.

  python3 -I scripts/fix_2028_v3.py <вхід.xlsx> <вихід_openpyxl.xlsx>
"""
import sys
import warnings

import openpyxl

warnings.filterwarnings("ignore")
PLS, CFS, BSS = " P&L  2027-2029 ", "CF-2027-2029", "BS 2027-2029"
PL = f"'{PLS}'"
IFRS = "'МСФЗ16 Модифікація 4'"


def main():
    src, out = sys.argv[1:3]
    wb = openpyxl.load_workbook(src)
    pl, cf, bs = wb[PLS], wb[CFS], wb[BSS]
    # деталі інших операційних доходів/витрат — з тієї ж річної колонки, що й підсумок
    for r in range(262, 272):
        pl[f"AW{r}"] = f"=' P&L  2028'!AW{r}"
    # підсумки й показники — формулами в колонці
    pl["AW227"] = "=SUM(AW228:AW231)"
    pl["AW234"] = "=AW235+AW236+AW237+AW238+AW239"
    pl["AW240"] = "=AW241+AW242+AW243"
    pl["AW250"] = "=SUM(AW251:AW257)"
    pl["AW261"] = "=SUM(AW262:AW271)"
    pl["AW273"] = "=AW272/AW78"
    pl["AW275"] = "=AW274/AW78"
    pl["AW281"] = "=AW282+AW283+AW284+AW285+AW286"
    pl["AW296"] = "=IFERROR(AW295/AW78,0)"
    pl["AW297"] = "=AW291+AW247+AW282"
    # оренда офісу (IFRS 16) — рядки 2028 графіка, як у P&L 2028
    cf["R37"] = f"=-SUM({IFRS}!AB21:AB32)*1.2"
    cf["R55"] = f"=-({PL}!AW236-SUM({IFRS}!N21:N32)/1000)*1000*1.2"
    bs["U14"] = f"=Q14-{PL}!AW247-SUM({IFRS}!N21:N32)/1000+150*12"
    wb.save(out)


if __name__ == "__main__":
    main()
