#!/usr/bin/env python3
"""Переносить річний розрахунок 2028 у фінальний бюджетний файл.

  python3 -I scripts/build_2028.py <фінальний_бюджет.xlsx> <inputs.json> <вихід.xlsx>

inputs.json — вхідні дані 2028 з файлу симуляції (штуки, ціни MC, Orders, план платежів MC).
Змінює лише формули колонки CY2028 (AW) у P&L, колонки Forecast 2028 у CF,
річний блок 2028 на «Debt to MC 2027»; додає вкладки «Quantity Price 2028» і «Assumptions 2027».
"""
import json
import sys
import warnings

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

warnings.filterwarnings("ignore")

PL = "' P&L  2027 '"
QP = "'Quantity Price 2028'"
RC = "'Revenue&COGS 2027'"
RCF = "'Revenue&COGS 2027 FUSO'"
SPA = "'Spare parts and access'"

GROUPS = {"DG": range(3, 8), "UT": range(9, 13), "QX": range(14, 20), "FUSO": range(21, 24), "NS": range(25, 30)}
GROUP_ROWS = {8: "DG", 13: "UT", 20: "QX", 24: "FUSO", 30: "NS"}
OFF_T = 12      # рядок таблиці моделей = рядок у 'Quantity Price  2027' + 12  (15..42)
OFF_O = 46      # рядок блоку Orders = рядок у 'Quantity Price  2027' + 46  (49..76)
T1, T2, TT = 15, 42, 43
O1, O2, OT = 49, 76, 77
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
MCOLS = [openpyxl.utils.get_column_letter(c) for c in range(3, 15)]  # C..N

BOLD = Font(bold=True)
TITLE = Font(bold=True, size=12)
INPUT = PatternFill("solid", fgColor="FFF2CC")
HEAD = PatternFill("solid", fgColor="DDEBF7")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
NUM, PCT, RATE = "#,##0", "0.0%", "0.00"


def group_of(r):
    for g, rng in GROUPS.items():
        if r in rng:
            return g
    return None


def build_qp(wb, inp, names):
    ws = wb.create_sheet("Quantity Price 2028", wb.sheetnames.index("Quantity Price  2027") + 1)
    ws["A1"] = "Quantity Price 2028 — річний розрахунок за моделями (методика цін і собівартості 2027, ціни MC без FIFO)"
    ws["A1"].font = TITLE

    params = [
        (3, "USD rate, December 2027", f"={PL}!O5", RATE, False),
        (4, "USD rate monthly increase, 2028", inp["params"]["usd_step"], RATE, True),
        (5, "USD rate, January 2028", "=C3+C4", RATE, False),
        (6, "USD rate, December 2028", "=C3+12*C4", RATE, False),
        (7, "USD rate, average 2028", "=AVERAGE(C82:N82)", RATE, False),
        (8, "EUR/USD cross rate 2028", inp["params"]["eur_usd"], "0.0000", True),
        (9, "EUR rate, average 2028", "=ROUND(C7*C8,2)", RATE, False),
        (10, "Customer Finance, % of revenue (except UT)", "='Pricing 2027'!D4", "0.00%", False),
        (11, "Bonus quantity/quality, % of revenue", "=N('Pricing 2027'!D5)", "0.00%", False),
        (12, "Import duty rate", inp["params"]["duty"], PCT, True),
        (13, "OPEX increase 2028 vs 2027", inp["params"]["opex_inc"], PCT, True),
    ]
    for r, label, val, fmt, is_input in params:
        ws.cell(r, 1, label)
        c = ws.cell(r, 3, val)
        c.number_format = fmt
        c.border = BOX
        if is_input:
            c.fill = INPUT

    heads = ["Model", "Group", "Quantity 2028", "MC price USD", "Handling/storage, EUR",
             "Transport before Ukraine, EUR", "COGS for customs, UAH", "Excise tax, UAH", "Import duty, UAH",
             "Brokerage, UAH", "Transport in Ukraine, UAH", "COGS, UAH/unit", "Bonus to sales managers, UAH/unit",
             "Target margin (Dec 2027)", "Customer Finance %", "WS price, UAH/unit", "WS price, USD/unit",
             "Revenue, UAH", "COGS with bonuses, UAH", "Customer Finance, UAH", "Total COGS for P&L, UAH",
             "Gross profit, UAH", "Margin %", "Bonuses to sales managers, UAH", "Brokerage total, UAH"]
    for i, h in enumerate(heads, 1):
        c = ws.cell(14, i, h)
        c.font = BOLD
        c.fill = HEAD
        c.alignment = Alignment(wrap_text=True, vertical="top")
        c.border = BOX
    ws.row_dimensions[14].height = 58

    usd, eur = "$C$7", "$C$9"
    for r27 in range(3, 31):
        r = r27 + OFF_T
        if r27 in GROUP_ROWS:
            g = GROUP_ROWS[r27]
            rng = GROUPS[g]
            ws.cell(r, 1, g).font = BOLD
            for col in "CRSTUVXY":
                ws[f"{col}{r}"] = f"=SUM({col}{rng[0] + OFF_T}:{col}{rng[-1] + OFF_T})"
                ws[f"{col}{r}"].font = BOLD
            ws[f"W{r}"] = f"=IFERROR(V{r}/R{r},0)"
            ws[f"W{r}"].font = BOLD
            continue
        name = names[r27]
        g = group_of(r27)
        fuso = g == "FUSO"
        ws.cell(r, 1, name)
        ws.cell(r, 2, g)
        ws.cell(r, 3, inp["qty"].get(name, 0)).fill = INPUT
        ws.cell(r, 4, inp["mc"].get(name, 0)).fill = INPUT
        src = RCF if fuso else RC
        ws[f"E{r}"] = f"={src}!$B$1"
        ws[f"F{r}"] = f"={src}!$B$2"
        ws[f"G{r}"] = f"=D{r}*{usd}+E{r}*{eur}+F{r}*{eur}"
        if fuso:
            ws[f"H{r}"] = f"=IFERROR(VLOOKUP(A{r},{RCF}!$E$2:$J$4,6,FALSE),0)*{eur}"
            ws[f"K{r}"] = 0
        else:
            ws[f"H{r}"] = f"=IFERROR(VLOOKUP(A{r},'Excise tax_2027'!$A$3:$E$26,5,FALSE),0)*{eur}"
            ws[f"K{r}"] = f"={RC}!$B$4*{eur}-F{r}*{eur}"
        ws[f"I{r}"] = f"=G{r}*$C$12"
        ws[f"J{r}"] = f"=G{r}*{src}!$B$3"
        ws[f"L{r}"] = f"=G{r}+H{r}+I{r}+J{r}+K{r}"
        ws[f"M{r}"] = f"=IFERROR(VLOOKUP(A{r},'Bonuses to sales managers'!$A$3:$C$30,3,FALSE),0)"
        ws[f"N{r}"] = f"=IFERROR(INDEX('Pricing 2027'!$O$10:$O$32,MATCH(A{r},'Pricing 2027'!$B$10:$B$32,0)),0)"
        ws[f"O{r}"] = 0 if g == "UT" else "=$C$10"
        ws[f"P{r}"] = f"=IF(D{r}=0,0,(L{r}+M{r})/(1-N{r}-O{r}-$C$11))"
        ws[f"Q{r}"] = f"=P{r}/{usd}"
        ws[f"R{r}"] = f"=C{r}*P{r}"
        ws[f"S{r}"] = f"=C{r}*(L{r}+M{r}+P{r}*$C$11)"
        ws[f"T{r}"] = f"=R{r}*O{r}"
        ws[f"U{r}"] = f"=S{r}+T{r}"
        ws[f"V{r}"] = f"=R{r}-U{r}"
        ws[f"W{r}"] = f"=IFERROR(V{r}/R{r},0)"
        ws[f"X{r}"] = f"=C{r}*M{r}"
        ws[f"Y{r}"] = f"=C{r}*J{r}"
    ws.cell(TT, 1, "Total").font = BOLD
    group_rows = [g + OFF_T for g in GROUP_ROWS]
    for col in "CRSTUVXY":
        ws[f"{col}{TT}"] = "=" + "+".join(f"{col}{g}" for g in group_rows)
        ws[f"{col}{TT}"].font = BOLD
    ws[f"W{TT}"] = f"=IFERROR(V{TT}/R{TT},0)"
    ws[f"W{TT}"].font = BOLD
    ws.cell(TT + 2, 1, "Customs clearance base 2028, USD (33% вартості MC проданих авто)")
    ws[f"C{TT + 2}"] = f"=0.33*SUMPRODUCT(C{T1}:C{T2},D{T1}:D{T2})"
    ws[f"C{TT + 2}"].number_format = NUM
    ws.cell(TT + 1, 1, "Brokerage for P&L (без FUSO), UAH")
    ws[f"Y{TT + 1}"] = f"=Y{TT}-Y{24 + OFF_T}"

    for r in range(T1, TT + 1):
        for c in range(3, 26):
            cell = ws.cell(r, c)
            cell.border = BOX
            cell.number_format = PCT if c in (14, 15, 23) else (RATE if c == 4 else NUM)

    # Orders 2028 і заборгованість перед MC
    ws.cell(47, 1, "Orders 2028 (loading), шт. — помісячно для графіка заборгованості перед MC і курсових різниць").font = TITLE
    for i, h in enumerate(["Model", "Order price USD"] + MONTHS + ["Total qty", "Total USD"], 1):
        c = ws.cell(48, i, h)
        c.font = BOLD
        c.fill = HEAD
        c.border = BOX
    for r27 in range(3, 31):
        r = r27 + OFF_O
        if r27 in GROUP_ROWS:
            ws.cell(r, 1, GROUP_ROWS[r27]).font = BOLD
            continue
        name = names[r27]
        ws.cell(r, 1, name)
        ws[f"B{r}"] = f"=D{r27 + OFF_T}"
        q = inp["ord_qty"].get(name, [0] * 12)
        for i, col in enumerate(MCOLS):
            c = ws[f"{col}{r}"]
            c.value = q[i] if q[i] else None
            c.fill = INPUT
        ws[f"O{r}"] = f"=SUM(C{r}:N{r})"
        ws[f"P{r}"] = f"=O{r}*B{r}"
        for c in range(2, 17):
            ws.cell(r, c).border = BOX
            ws.cell(r, c).number_format = RATE if c == 2 else NUM
    ws.cell(OT, 1, "Total loading USD").font = BOLD
    for col in MCOLS + ["O", "P"]:
        if col == "O":
            ws[f"O{OT}"] = f"=SUM(O{O1}:O{O2})"
        elif col == "P":
            ws[f"P{OT}"] = f"=SUM(P{O1}:P{O2})"
        else:
            ws[f"{col}{OT}"] = f"=SUMPRODUCT({col}{O1}:{col}{O2},$B${O1}:$B${O2})"
        ws[f"{col}{OT}"].font = BOLD
        ws[f"{col}{OT}"].number_format = NUM

    ws.cell(80, 1, "Заборгованість перед MC 2028 і курсові різниці").font = TITLE
    for i, h in enumerate(["Item", "Dec 2027"] + MONTHS + ["2028"], 1):
        c = ws.cell(81, i, h)
        c.font = BOLD
        c.fill = HEAD
        c.border = BOX
    labels = {82: "USD rate", 83: "Loading USD", 84: "Payments to MC, USD (план)", 85: "Debt at the end of month, USD",
              86: "Forex loss, UAH", 87: "Loading, UAH", 88: "Payments to MC, UAH", 89: "Debt at the end of month, UAH"}
    for r, l in labels.items():
        ws.cell(r, 1, l)
    ws["B82"] = "=$C$3"
    ws["B85"] = "='Debt to MC 2027'!O5"
    ws["B89"] = "=B85*B82"
    for i, col in enumerate(MCOLS):
        prev = "B" if i == 0 else MCOLS[i - 1]
        ws[f"{col}82"] = f"=$C$3+$C$4*{i + 1}"
        ws[f"{col}83"] = f"={col}{OT}"
        c = ws[f"{col}84"]
        c.value = round(inp["pay_usd"][i], 2)
        c.fill = INPUT
        ws[f"{col}85"] = f"={prev}85+{col}83-{col}84"
        ws[f"{col}86"] = f"=({col}82-{prev}82)*{prev}85"
        ws[f"{col}87"] = f"={col}83*{col}82"
        ws[f"{col}88"] = f"={col}84*{col}82"
        ws[f"{col}89"] = f"={col}85*{col}82"
    ws["O82"] = "=AVERAGE(C82:N82)"
    for r in (83, 84, 86, 87, 88):
        ws[f"O{r}"] = f"=SUM(C{r}:N{r})"
    ws["O85"] = "=N85"
    ws["O89"] = "=N89"
    for r in range(82, 90):
        for c in range(2, 16):
            ws.cell(r, c).border = BOX
            ws.cell(r, c).number_format = RATE if r == 82 else NUM
        ws.cell(r, 15).font = BOLD

    ws.column_dimensions["A"].width = 46
    ws.column_dimensions["B"].width = 12
    for c in range(3, 26):
        ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width = 14
    ws.freeze_panes = "B15"
    return ws


def pl_lookup(col_letter, row):
    return (f"=IFERROR(INDEX({QP}!${col_letter}${T1}:${col_letter}${T2},"
            f"MATCH($C{row},{QP}!$A${T1}:$A${T2},0)),0)")


def update_pl(wb, ps_aw):
    p = wb[" P&L  2027 "]
    infl = f"(1+{QP}!$C$13)"
    p["AW5"] = f"={QP}!C7"
    p["AW6"] = f"={QP}!C9"
    p["AW7"] = "=AW5/156"
    model_rows = lambda a, b: [r for r in range(a, b + 1) if p[f"C{r}"].value and not str(p[f"C{r}"].value).startswith("(")]
    for r in model_rows(10, 37):
        if r in (13, 19, 25, 32):
            continue
        p[f"AW{r}"] = pl_lookup("C", r)
    for r in model_rows(43, 70):
        p[f"AW{r}"] = f"=IFERROR(INDEX({QP}!$R${T1}:$R${T2},MATCH($C{r},{QP}!$A${T1}:$A${T2},0))/1000,0)"
    for r in model_rows(182, 209):
        if str(p[f"C{r}"].value).strip() in ("QX", "NS"):
            continue
        p[f"AW{r}"] = pl_lookup("W", r)
    p["AW71"] = f"=SUM({SPA}!C5:N5)*AW6/1000"
    p["AW72"] = f"=SUM({SPA}!C6:N6)*AW6/1000"
    p["AW73"] = f"=(SUM({SPA}!C34:N34)+SUM({SPA}!C35:N35))*AW6/1000"
    p["AW114"] = f"=({QP}!X{TT}-{QP}!X{24 + OFF_T})/1000"
    p["AW118"] = f"={QP}!T{TT}/1000"
    p["AW128"] = f"={QP}!Y{TT + 1}/1000"
    p["AW129"] = "=P129"
    p["AW167"] = "=-AW118"
    # OPEX — формули файлу симуляції 2028 (база — YTD 2027, приріст із параметра вкладки 2028)
    for r in range(218, 272):
        f = ps_aw.get(r)
        if isinstance(f, str) and f.startswith("="):
            f = f.replace("(1+$AZ$4)", infl).replace("*1.1", f"*{infl}").replace("' P&L  2028'", PL)
            p[f"AW{r}"] = f
    p["AW224"] = f"=P224/P38*AW38*{infl}"
    p["AW225"] = "=632*AW38*0.2*AW6/1000+1390*AW9*AW6/1000"
    p["AW237"] = f"=SUM({SPA}!C14:N14)*AW6/1000*{infl}"
    p["AW238"] = f"=SUM({SPA}!C43:N43)*AW6/1000*{infl}"
    p["AW245"] = f"=(-0.1%*'CF-2027'!R20+50000*12)/1000*{infl}"
    p["AW252"] = f"=(SUM({SPA}!C11:N11)+120*AW9*AW6)/1000*{infl}"
    p["AW257"] = f"=(AW118/5+6*AW38/5+10*12)*{infl}"
    p["AW259"] = f"=-SUM({SPA}!C59:N59)*AW6/1000*{infl}"
    p["AW260"] = f"=SUM({SPA}!C60:N60)*AW6/1000*{infl}"
    p["AW268"] = "=P268/P38*AW38"
    p["AW227"] = "=SUM(AW228:AW231)"
    p["AW234"] = "=(AW236+AW237+AW235+AW239)+AW238"
    p["AW239"] = f"=P239*{infl}"
    p["AW240"] = "=AW241+AW242+AW243"
    p["AW250"] = "=SUM(AW251:AW257)"
    p["AW284"] = (f"={QP}!O86/1000-SUM('МСФЗ16 Модифікація 4'!W9:W20)/1000"
                  f"+SUM('МСФЗ16 Модифікація 4'!W21:W32)/1000")


def update_cf_debt(wb):
    cf = wb["CF-2027"]
    cf["R20"] = f"=-{QP}!O88"
    cf["R12"] = f"=-{PL}!AW259*1000"
    cf["R27"] = (f"=-(SUM({SPA}!C18:N18)+SUM({SPA}!C45:N45))*{PL}!AW6*1.2"
                 f"-{PL}!AW260*1000*1.2")
    cf["R50"] = f"=-{QP}!C{TT + 2}*{PL}!AW5-3000000*12"
    d = wb["Debt to MC 2027"]
    d["C20"] = f"={QP}!O87/1000"
    d["C27"] = f"=C24+C25+C26+{QP}!O86/1000"


def update_bs(wb):
    """BS 2028 — річний рух від 31.12.2027 за логікою місячних формул 2027."""
    b = wb["BS 2027"]
    cf, irfs = "'CF-2027'", "'МСФЗ16 Модифікація 4'"
    flat = [6, 11, 15, 16, 17, 18, 19, 20, 21, 22, 28, 29, 30, 31, 32, 33, 35, 36, 38, 39, 40, 41, 42, 43, 44,
            46, 47, 48, 50, 51, 53, 55, 83, 89, 92, 94, 96, 98, 99, 100, 101, 102, 103, 104, 105]
    for r in flat:
        b[f"U{r}"] = f"=N(Q{r})"
    b["U7"] = f"=Q7-{cf}!R81/1.2/1000"
    b["U8"] = "=Q8-150*12"
    b["U13"] = f"=Q13-{cf}!R80/1.2/1000"
    b["U14"] = f"=Q14-{PL}!AW247-SUM({irfs}!N21:N32)/1000+150*12"
    sp = f"({PL}!AW121+{PL}!AW122+{PL}!AW123)"
    b["U26"] = f"=Q26-{cf}!R21/1000*({PL}!AW121+{PL}!AW123)/{sp}-({PL}!AW121+{PL}!AW123)"
    b["U27"] = f"=Q27-{cf}!R21/1000*{PL}!AW122/{sp}-{PL}!AW122"
    b["U34"] = "=U35+U36"
    b["U45"] = "=U46+U47"
    b["U49"] = "=U50+U51+U52"
    b["U52"] = f"={cf}!R126/1000"
    b["U63"] = f"=Q63+Q64+{cf}!R114/1000"
    b["U70"] = "=Q70+300*12"
    b["U71"] = f"=Q71+{PL}!AW268+({cf}!R27/1.2/1000+{PL}!AW260)+{PL}!AW286"
    b["U90"] = "='Debt to MC 2027'!C27"
    b["U95"] = f"=Q95+{PL}!AW294+{cf}!R48/1000"
    d = wb["Debt to MC 2027"]
    d["C21"] = f"=-({cf}!R29+{cf}!R30+{cf}!R31)/1.2/1000-{PL}!AW225"


def build_assumptions(wb, inp):
    if "Assumptions 2027" in wb.sheetnames:
        return wb["Assumptions 2027"]
    ws = wb.create_sheet("Assumptions 2027")
    head = ["№", "Блок", "Припущення", "Значення", "Одиниця / період", "Джерело", "Хто підтвердив", "Статус"]
    rows = [tuple(r) for r in inp["assumptions"]]
    ws.append(["Реєстр припущень — бюджет 2027–2028"])
    ws.append([])
    ws.append(head)
    for r in rows:
        ws.append(list(r))
    ws.append([])
    ws.append(["Рішення й заборони"])
    ws.append(["Дата", "Що вирішено", "Чому"])
    ws.append(["17.12.2026", "Бюджет 2028 — річний, без помісячної розбивки у звітності; вкладки й макети P&L/CF/BS не змінюються, лише формули", "Вказівка Дмитра"])
    ws.append(["17.12.2026", "У 2028 немає FIFO: собівартість за ручними цінами MC", "Вказівка Дмитра"])
    ws.append(["17.12.2026", "2029 — після окремого файлу", "Вказівка Дмитра"])
    for c in ws[3]:
        c.font = BOLD
        c.fill = HEAD
    ws["A1"].font = TITLE
    for col, w in zip("ABCDEFGH", (5, 18, 70, 26, 14, 34, 20, 14)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=4):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    return ws


def main():
    src, inputs, out = sys.argv[1:4]
    inp = json.load(open(inputs, encoding="utf-8"))
    wb = openpyxl.load_workbook(src)
    q27 = wb["Quantity Price  2027"]
    names = {r: q27.cell(r, 1).value for r in range(3, 31)}
    ps_aw = {int(k): v for k, v in inp["ps_aw"].items()}
    build_qp(wb, inp, names)
    update_pl(wb, ps_aw)
    update_cf_debt(wb)
    update_bs(wb)
    build_assumptions(wb, inp)
    wb.save(out)
    print(out)


if __name__ == "__main__":
    main()
