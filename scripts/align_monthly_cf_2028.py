#!/usr/bin/env python3
"""Узгоджує помісячний CF 2028 ('CF-2028 monthly') з річним P&L 2028 і річним CF.

  python3 -I scripts/align_monthly_cf_2028.py <вхід.xlsx> <вихід_openpyxl.xlsx>

- Платежі OPEX за місяць = річна сума статті P&L 2028 (колонка CY2028 основного P&L, з +10%)
  × частка місяця в помісячній моделі (' P&L  2028'), × 1,2 там, де ПДВ.
- Банківські комісії = (0,1% від оплати MC − 50 000) × (1 + приріст OPEX); P&L 2028 бере їх без приросту,
  річна колонка додає приріст — так, як у файлі Дмитра.
- Дивіденди 2028 = ЧП 2027 (95% + 5% податок), у тих самих місяцях і частках, що у CF 2027.
- ПДВ: нарахування місяця — з тих самих статей, що й у річному CF; сплата — наступного місяця
  (січень — зобов'язання на 31.12.2027 з основного BS).
- Річний CF 2028 = сума місяців; BS 2028: ПДВ = зобов'язання грудня 2028.
"""
import sys
import warnings

import openpyxl
from openpyxl.utils import get_column_letter as L

warnings.filterwarnings("ignore")
MAIN = "' P&L  2027-2029 '"
M28 = "' P&L  2028'"
CFY = "'CF-2027-2029'"
IFRS = "'МСФЗ16 Модифікація 4'"
COLS = [L(c) for c in range(4, 16)]  # D..O
F = f"(1+{M28}!$AZ$4)"

# рядок CF -> (рядки P&L, з ПДВ)
LINES = {
    12: ([259], False), 24: ([222], True), 25: ([118], True), 30: ([128], True), 34: ([244], False),
    38: ([237, 238], True), 41: ([228], False), 42: ([229], False), 43: ([232], True),
    44: ([231], False), 46: ([233], False), 52: ([220, 221], True), 54: ([241], True),
    57: ([243], True), 64: ([251], True), 66: ([246], True),
    67: ([129, 224, 249, 252, 253, 254, 262, 263, 264, 265, 266, 267, 271], True),
    107: ([269], False), 108: ([270], False),
}
VAT_LINES = [24, 25, 27, 29, 30, 31, 37, 38, 43, 52, 54, 55, 57, 64, 66, 67, 80, 81]


def part(a, col):
    """Річна сума рядка a P&L 2028 × частка місяця col."""
    return f"{MAIN}!$AW${a}*IFERROR({M28}!{col}{a}/{M28}!$P${a},1/12)"


def main():
    src, out = sys.argv[1:3]
    wb = openpyxl.load_workbook(src)
    m, cy = wb["CF-2028 monthly"], wb["CF-2027-2029"]
    for i, c in enumerate(COLS):
        prev = COLS[i - 1] if i else None
        for r, (rows, vat) in LINES.items():
            expr = "+".join(part(a, c) for a in rows)
            m[f"{c}{r}"] = f"=-({expr})*1000" + ("*1.2" if vat else "")
        m[f"{c}23"] = f"=-({part(112, c)}-{part(113, c)})*1000-{part(113, c)}*1000*1.2"
        m[f"{c}37"] = f"=-{IFRS}!AB{21 + i}*1.2"
        m[f"{c}55"] = f"=-({MAIN}!$AW$236-SUM({IFRS}!$N$21:$N$32)/1000)/12*1000*1.2"
        m[f"{c}63"] = f"=(0.1%*{c}20-50000)*{F}"
        m[f"{c}20"] = (f"=($D$4-{c}3-{c}18-({c}21+{c}22+{c}27+{c}28+{c}32+{c}36+{c}40+{c}46+{c}47+{c}52+{c}53+{c}58)"
                       f"-({c}61+{c}62+{c}64+{c}66+{c}67-50000*{F})-{c}86-{c}122)/(1+0.1%*{F})")
        m[f"{c}114"] = f"=-{MAIN}!$P$295*1000*0.95*IFERROR({CFY}!{c}114/{CFY}!$P$114,0)"
        m[f"{c}115"] = f"=-{MAIN}!$P$295*1000*0.05*IFERROR({CFY}!{c}115/{CFY}!$P$115,0)"
        m[f"{c}130"] = "=" + "+".join(f"{c}{r}" for r in VAT_LINES)
        m[f"{c}135"] = f"={c}134+{c}133+{part(257, c)}*1000"
        m[f"{c}49"] = "=-'BS 2027-2029'!Q94*1000" if i == 0 else f"=-{prev}135"
    m["D3"] = f"={CFY}!P126"
    # банківські комісії в помісячному P&L 2028 — без приросту (його додає річна колонка)
    p = wb[" P&L  2028"]
    for c in COLS:
        p[f"{c}245"] = f"=-'CF-2028 monthly'!{c}63/1000/{F}"
    # стартовий борг MC — з бюджету 2027
    d = wb["Debt to MC 2028"]
    d["C1"] = f"={MAIN}!O5"
    d["C5"] = "='Debt to MC 2027'!O5"
    # річний CF 2028 = сума місяців
    for r in range(5, 127):
        if r in (3, 4):
            continue
        if m.cell(r, 16).value not in (None, ""):
            cy.cell(r, 18).value = f"='CF-2028 monthly'!P{r}"
        elif r not in (13, 18, 22, 28, 32, 36, 40, 47, 53, 59, 69, 71, 86, 101, 103, 120, 122, 124, 126):
            cy.cell(r, 18).value = None
    cy["R19"] = None
    for r in range(127, 150):
        cy.cell(r, 18).value = None
    wb["BS 2027-2029"]["U94"] = "='CF-2028 monthly'!O135/1000"
    # роялті 2028 рахується від прибутку — нараховується, не сплачується в році (без циклічного посилання через CF)
    for c in COLS:
        m[f"{c}116"] = None
    wb["BS 2027-2029"]["U105"] = f"=N(Q105)+{MAIN}!AW289"
    wb.save(out)


if __name__ == "__main__":
    main()
