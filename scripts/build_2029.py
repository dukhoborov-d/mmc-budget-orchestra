#!/usr/bin/env python3
"""2029: річні колонки звітності за тією самою схемою, що й 2028 (v5).

  python3 -I scripts/build_2029.py <після_transplant_2029.xlsx> <вихід_openpyxl.xlsx>

Передумова: scripts/transplant_sheets.py переніс вкладки файлу 2029 (' P&L  2029',
'Quantity Price 2029', 'CF-2029 monthly', 'Debt to MC 2029' тощо), помісячний BS не переноситься.

- P&L, CY2029 (AX) — рядок у рядок як CY2028 (AW): де AW = ' P&L  2028'!P → AX = ' P&L  2029'!P;
  де AW = ' P&L  2028'!AW → AX = ' P&L  2029'!AW; підсумки — ті самі формули в колонці.
- ' P&L  2029', оренда офісу: амортизація IFRS 16 — рядки 2029 графіка (33–36, договір до квітня 2029).
- 'CF-2029 monthly' — узгоджений з річним P&L 2029 (як 'CF-2028 monthly');
  дивіденди 2029 = ЧП 2028; ПНП за IV кв. 2028 — у березні; ПДВ січня — з BS на 31.12.2028.
- CF «Total 2029» (S) = сума місяців; BS 2029 (V) — формули колонки 2028, зсунуті на рік.
- 'Debt to MC 2027', блок 2029 (D17:D27).
"""
import re
import sys
import warnings

import openpyxl
from openpyxl.utils import get_column_letter as L

warnings.filterwarnings("ignore")
MAIN = "' P&L  2027-2029 '"
M = "' P&L  2029'"
M_PREV = "' P&L  2028'"
CFY = "'CF-2027-2029'"
CFM = "CF-2029 monthly"
CFM_PREV = "'CF-2028 monthly'"
BSY = "'BS 2027-2029'"
IFRS = "'МСФЗ16 Модифікація 4'"
COLS = [L(c) for c in range(4, 16)]
F = f"(1+{M}!$AZ$4)"
IFRS_ROW0 = 33  # січень 2029 у графіку IFRS 16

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
    return f"{MAIN}!$AX${a}*IFERROR({M}!{col}{a}/{M}!$P${a},1/12)"


def build_pl(wb):
    pl = wb[" P&L  2027-2029 "]
    for r in range(5, 306):
        aw = pl.cell(r, 49).value
        if aw is None:
            new = None
        elif isinstance(aw, str) and aw.startswith(f"={M_PREV}!P"):
            new = aw.replace(M_PREV, M)
        elif isinstance(aw, str) and aw.startswith(f"={M_PREV}!AW"):
            new = aw.replace(M_PREV, M)
        elif isinstance(aw, str) and aw.startswith("="):
            new = re.sub(r"(?<![A-Za-z!$'])AW(\d+)", r"AX\1", aw)
        else:
            new = aw
        pl.cell(r, 50).value = new
    pl["AX3"] = "Budget 2029"
    pl["AX4"] = "Budget (kUAH)"
    p = wb[" P&L  2029"]
    p["AW236"] = p["AW236"].value.replace("N21:N32", "N33:N36")


def build_monthly_cf(wb):
    m = wb[CFM]
    for i, c in enumerate(COLS):
        prev = COLS[i - 1] if i else None
        for r, (rows, vat) in LINES.items():
            expr = "+".join(part(a, c) for a in rows)
            m[f"{c}{r}"] = f"=-({expr})*1000" + ("*1.2" if vat else "")
        m[f"{c}23"] = f"=-({part(112, c)}-{part(113, c)})*1000-{part(113, c)}*1000*1.2"
        m[f"{c}37"] = f"=-N({IFRS}!AB{IFRS_ROW0 + i})*1.2"
        m[f"{c}55"] = f"=-({MAIN}!$AX$236-SUM({IFRS}!$N$33:$N$36)/1000)/12*1000*1.2"
        m[f"{c}63"] = f"=(0.1%*{c}20-50000)*{F}"
        m[f"{c}20"] = (f"=($D$4-{c}3-{c}18-({c}21+{c}22+{c}27+{c}28+{c}32+{c}36+{c}40+{c}46+{c}47+{c}52+{c}53+{c}58)"
                       f"-({c}61+{c}62+{c}64+{c}66+{c}67-50000*{F})-{c}86-{c}122)/(1+0.1%*{F})")
        m[f"{c}114"] = f"=-{MAIN}!$AW$295*1000*0.95*IFERROR({CFM_PREV}!{c}114/{CFM_PREV}!$P$114,0)"
        m[f"{c}115"] = f"=-{MAIN}!$AW$295*1000*0.05*IFERROR({CFM_PREV}!{c}115/{CFM_PREV}!$P$115,0)"
        m[f"{c}116"] = None
        m[f"{c}130"] = "=" + "+".join(f"{c}{r}" for r in VAT_LINES)
        m[f"{c}135"] = f"={c}134+{c}133+{part(257, c)}*1000"
        m[f"{c}49"] = f"=-{BSY}!U94*1000" if i == 0 else f"=-{prev}135"
        m[f"{c}48"] = 0
    # ПНП за IV квартал 2028 — у березні 2029 (річний податок 2028 × частка IV кв. у помісячній моделі)
    m["F48"] = (f"=-{MAIN}!$AW$294*IFERROR(({M_PREV}!M294+{M_PREV}!N294+{M_PREV}!O294)/{M_PREV}!P294,0.25)*1000")
    m["D3"] = f"={CFY}!R126"
    for a in ("R128", "S128"):
        m[a] = None
    p = wb[" P&L  2029"]
    for c in COLS:
        p[f"{c}245"] = f"=-'{CFM}'!{c}63/1000/{F}"
    d = wb["Debt to MC 2029"]
    d["C1"] = f"={M_PREV}!O5"
    d["C5"] = "='Debt to MC 2028'!O5"
    d["O10"] = f"=O6-{BSY}!V90*1000"
    d["C17"] = f"={BSY}!U25"
    d["C24"] = f"={BSY}!U88"
    d["B37"] = None


def build_cf(wb):
    cy, m = wb["CF-2027-2029"], wb[CFM]
    cy["S3"] = "=R126"
    cy["S4"] = "=$D$4"
    for r in range(5, 150):
        if r <= 126 and m.cell(r, 16).value not in (None, "") and r != 19:
            cy.cell(r, 19).value = f"='{CFM}'!P{r}"
        else:
            cy.cell(r, 19).value = None
    cy["S1"] = "Total 2029"
    cy["S2"] = "Budget"


def shift_bs(f):
    f = re.sub(r"(?<![A-Za-z!$'\]])(\$?)([QU])(\$?\d+)", lambda x: x.group(1) + {"Q": "U", "U": "V"}[x.group(2)] + x.group(3), f)
    f = f.replace(f"{CFY}!R", f"{CFY}!S").replace("'CF-2028 monthly'", f"'{CFM}'")
    f = f.replace(f"{MAIN}!P295", f"{MAIN}!AW295").replace(f"{MAIN}!AW", f"{MAIN}!AX")
    f = f.replace("'Debt to MC 2027'!C", "'Debt to MC 2027'!D")
    f = f.replace("N21:N32", "N33:N36").replace("AA32", "AA36").replace("Z32", "Z36")
    return f


def build_bs(wb):
    bs = wb["BS 2027-2029"]
    for r in range(5, 111):
        u = bs.cell(r, 21).value
        bs.cell(r, 22).value = shift_bs(u) if isinstance(u, str) and u.startswith("=") else u
    # дивіденди 2029 — ЧП 2028
    bs["V63"] = f"=U63+U64-{MAIN}!AW295"
    bs["V64"] = f"={MAIN}!AX295"
    bs["V101"] = f"=U101+{MAIN}!AW295+({CFY}!S114+{CFY}!S115)/1000"
    bs["V105"] = f"=N(U105)+{MAIN}!AX289"
    bs["V1"] = "December 2029"
    bs["V2"] = "Budget"


def build_debt(wb):
    d = wb["Debt to MC 2027"]
    d["D16"] = 2029
    d["D17"] = "=C22"
    d["D18"] = f"={MAIN}!AX80-{MAIN}!AX118-{MAIN}!AX112"
    d["D19"] = f"=-{CFY}!S50*0.36/1000"
    d["D20"] = "=SUMPRODUCT('Debt to MC 2029'!D3:O3,'Debt to MC 2029'!D1:O1)/1000"
    d["D21"] = f"=-({CFY}!S29/1.2/1000+{MAIN}!AX225)-{CFY}!S30/1.2/1000-{CFY}!S31/1.2/1000"
    d["D22"] = "=D17-D18+D19+D20+D21"
    d["D23"] = f"={MAIN}!AX284"
    d["D24"] = "=C27"
    d["D25"] = "=D20"
    d["D26"] = f"={CFY}!S20/1000"
    d["D27"] = "=D24+D25+D26+D23"


def main():
    src, out = sys.argv[1:3]
    wb = openpyxl.load_workbook(src)
    build_pl(wb)
    build_monthly_cf(wb)
    build_cf(wb)
    build_bs(wb)
    build_debt(wb)
    wb.save(out)
    print(out)


if __name__ == "__main__":
    main()
