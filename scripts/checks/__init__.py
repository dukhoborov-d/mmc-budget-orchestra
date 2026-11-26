"""Перевірки бюджетного файлу. Кожна функція: (section, wb_values, wb_formulas, cfg) -> список знахідок."""
from openpyxl.utils import column_index_from_string, range_boundaries

ERRORS = ("#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#N/A", "#NUM!", "#NULL!")


def _cols(spec):
    a, b = spec.split(":")
    return range(column_index_from_string(a), column_index_from_string(b) + 1)


def _num(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0


def _split(ref):
    sheet, rng = ref.rsplit("!", 1)
    return sheet.strip("'"), rng


def errors(section, wb_v, wb_f, cfg):
    out = []
    for ws in wb_v.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.strip() in ERRORS:
                    out.append(f"{ws.title}!{c.coordinate}: {c.value}")
    return out


def hardcodes(section, wb_v, wb_f, cfg):
    out, skip = [], [s.lower() for s in section.get("ignore_rows_with_label", [])]
    for ref in section.get("ranges", []):
        sheet, rng = _split(ref)
        ws = wb_f[sheet]
        c1, r1, c2, r2 = range_boundaries(rng)
        for r in range(r1, r2 + 1):
            label = " ".join(str(ws.cell(r, c).value or "") for c in range(1, c1)).lower()
            if any(s in label for s in skip):
                continue
            for c in range(c1, c2 + 1):
                v = ws.cell(r, c).value
                if isinstance(v, (int, float)) and not isinstance(v, bool) and v != 0:
                    out.append(f"{sheet}!{ws.cell(r, c).coordinate}: число {v} замість формули")
    return out


def balance(s, wb_v, wb_f, cfg):
    ws, out = wb_v[s["sheet"]], []
    for c in _cols(s["columns"]):
        a = _num(ws.cell(s["total_assets_row"], c).value)
        el = _num(ws.cell(s["total_equity_liabilities_row"], c).value)
        if abs(a - el) > s.get("tolerance", 1):
            out.append(f"{ws.cell(1, c).column_letter}: активи {a:,.0f} ≠ капітал+зобов'язання {el:,.0f} (різниця {a - el:,.0f})")
    return out


def cashflow(s, wb_v, wb_f, cfg):
    cf, bs, out = wb_v[s["cf_sheet"]], wb_v[s["bs_sheet"]], []
    osheet, ocell = _split(s["opening_cash_cell"])
    prev = _num(wb_v[osheet][ocell].value)
    for c in _cols(s["columns"]):
        cash = _num(bs.cell(s["cash_row"], c).value)
        net = _num(cf.cell(s["net_cf_row"], c).value)
        if abs((cash - prev) - net) > s.get("tolerance", 1):
            out.append(f"{bs.cell(1, c).column_letter}: зміна грошей {cash - prev:,.0f} ≠ чистий CF {net:,.0f}")
        prev = cash
    return out


def fifo_coverage(s, wb_v, wb_f, cfg):
    ws, out = wb_v[s["sheet"]], []
    label = str(s["uncovered_label"]).lower()
    mcol = column_index_from_string(s["model_col"])
    for r in range(1, ws.max_row + 1):
        row_label = " ".join(str(ws.cell(r, c).value or "") for c in range(1, mcol + 2)).lower()
        if label and label in row_label:
            for c in _cols(s["columns"]):
                v = _num(ws.cell(r, c).value)
                if v:
                    out.append(f"{s['sheet']}!{ws.cell(r, c).coordinate}: {ws.cell(r, mcol).value} — {v:g} шт. без покриття")
    return out


def units(s, wb_v, wb_f, cfg):
    out = []
    for a_ref, b_ref in s.get("pairs", []):
        sa, ra = _split(a_ref)
        sb, rb = _split(b_ref)
        ta = sum(_num(c.value) for row in wb_v[sa][ra] for c in row)
        tb = sum(_num(c.value) for row in wb_v[sb][rb] for c in row)
        if abs(ta - tb) > 0.5:
            out.append(f"{a_ref} = {ta:g} шт. ≠ {b_ref} = {tb:g} шт.")
    return out


def refs_after_2027(s, wb_v, wb_f, cfg):
    out = []
    for name in s.get("sheets_2028_2029", []):
        ws_f, ws_v = wb_f[name], wb_v[name]
        for row in ws_f.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    v = ws_v[c.coordinate].value
                    if "#REF!" in c.value or (isinstance(v, str) and v.strip() in ERRORS):
                        out.append(f"{name}!{c.coordinate}: {str(c.value)[:80]} → {v}")
    return out


ASSUMPTIONS_SHEET = "Assumptions 2027"


def assumptions_isolated(section, wb_v, wb_f, cfg):
    """Вкладка припущень ізольована: модель на неї не посилається, у ній самій немає формул."""
    name = section.get("sheet", ASSUMPTIONS_SHEET)
    out = []
    for ws in wb_f.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not (isinstance(v, str) and v.startswith("=")):
                    continue
                if ws.title == name:
                    out.append(f"{name}!{c.coordinate}: формула у вкладці припущень")
                elif name.lower() in v.lower():
                    out.append(f"{ws.title}!{c.coordinate}: посилається на «{name}»")
    return out


CHECKS = {
    "errors": errors,
    "assumptions_isolated": assumptions_isolated,
    "hardcodes": hardcodes,
    "balance": balance,
    "cashflow": cashflow,
    "fifo_coverage": fifo_coverage,
    "units": units,
    "refs_after_2027": refs_after_2027,
}
