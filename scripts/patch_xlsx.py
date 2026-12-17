#!/usr/bin/env python3
"""Точкове перенесення змін у оригінальний xlsx без перезбереження через openpyxl.

  python3 -I scripts/patch_xlsx.py <оригінал.xlsx> <зібраний_openpyxl.xlsx> <вихід.xlsx> ["Аркуш1|Аркуш2"]

Порівнює оригінал і зібраний файл (openpyxl) клітинка за клітинкою на спільних аркушах і
переписує в XML оригіналу лише змінені клітинки (стиль клітинки зберігається). Аркуші, яких
немає в оригіналі, додаються з власними стилями. Решта пакета (коментарі, threadedComments,
зведені таблиці, налаштування друку, externalLink) лишається побайтово. calcChain видаляється,
ставиться fullCalcOnLoad — Excel перерахує файл при відкритті.
"""
import io
import math
import re
import sys
import warnings
import zipfile
from xml.sax.saxutils import escape

import openpyxl
from lxml import etree
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.cell import coordinate_from_string

warnings.filterwarnings("ignore")
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PNS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
WS_TYPE = RNS + "/worksheet"
WS_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
q = lambda t: f"{{{NS}}}{t}"


def col_idx(ref):
    return column_index_from_string(coordinate_from_string(ref)[0])


def sheet_paths(z):
    wb = etree.fromstring(z.read("xl/workbook.xml"))
    rels = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    rmap = {r.get("Id"): r.get("Target") for r in rels}
    out = {}
    for s in wb.find(q("sheets")):
        t = rmap[s.get(f"{{{RNS}}}id")]
        t = t.lstrip("/")
        out[s.get("name")] = t if t.startswith("xl/") else "xl/" + t
    return out


def cell_xml_children(value):
    """Повертає (атрибут t, внутрішній XML) для нового значення клітинки."""
    if value is None:
        return None, ""
    if isinstance(value, str) and value.startswith("="):
        return None, f"<f>{escape(value[1:])}</f>"
    if isinstance(value, bool):
        return "b", f"<v>{int(value)}</v>"
    if isinstance(value, (int, float)):
        return None, f"<v>{repr(float(value)) if isinstance(value, float) else value}</v>"
    return "inlineStr", f"<is><t xml:space=\"preserve\">{escape(str(value))}</t></is>"


def set_cell(sheet_data, ref, value, style=None):
    row_n = int(coordinate_from_string(ref)[1])
    row = None
    for r in sheet_data.findall(q("row")):
        rn = int(r.get("r"))
        if rn == row_n:
            row = r
            break
        if rn > row_n:
            row = etree.Element(q("row"), r=str(row_n))
            r.addprevious(row)
            break
    if row is None:
        row = etree.SubElement(sheet_data, q("row"), r=str(row_n))
    cell = None
    ci = col_idx(ref)
    for c in row.findall(q("c")):
        cc = col_idx(c.get("r"))
        if cc == ci:
            cell = c
            break
        if cc > ci:
            cell = etree.Element(q("c"), r=ref)
            c.addprevious(cell)
            break
    if cell is None:
        cell = etree.SubElement(row, q("c"), r=ref)
    f = cell.find(q("f"))
    if f is not None and f.get("t") == "shared" and f.get("ref"):
        raise RuntimeError(f"{ref}: головна клітинка спільної формули — потрібне розгортання")
    for ch in list(cell):
        cell.remove(ch)
    if "t" in cell.attrib:
        del cell.attrib["t"]
    if style is not None:
        cell.set("s", str(style))
    t, inner = cell_xml_children(value)
    if t:
        cell.set("t", t)
    if inner:
        for el in etree.fromstring(f'<x xmlns="{NS}">{inner}</x>'):
            cell.append(el)
    if row.get("spans"):
        del row.attrib["spans"]


class Styles:
    """Додає потрібні xf у styles.xml оригіналу."""

    def __init__(self, xml):
        self.root = etree.fromstring(xml)
        self.cache = {}

    def _list(self, tag):
        el = self.root.find(q(tag))
        if el is None:
            el = etree.SubElement(self.root, q(tag), count="0")
        return el

    def _add(self, tag, xml):
        lst = self._list(tag)
        lst.append(etree.fromstring(xml))
        lst.set("count", str(len(lst)))
        return len(lst) - 1

    def numfmt(self, code):
        builtin = {"General": 0, "0": 1, "0.00": 2, "#,##0": 3, "#,##0.00": 4, "0%": 9, "0.00%": 10}
        if code in builtin:
            return builtin[code]
        nf = self.root.find(q("numFmts"))
        if nf is None:
            nf = etree.Element(q("numFmts"), count="0")
            self.root.insert(0, nf)
        for n in nf:
            if n.get("formatCode") == code:
                return int(n.get("numFmtId"))
        nid = max([163] + [int(n.get("numFmtId")) for n in nf]) + 1
        etree.SubElement(nf, q("numFmt"), numFmtId=str(nid), formatCode=code)
        nf.set("count", str(len(nf)))
        return nid

    def xf(self, bold=False, size=None, fill=None, border=False, fmt="General", wrap=False):
        key = (bold, size, fill, border, fmt, wrap)
        if key in self.cache:
            return self.cache[key]
        font = 0
        if bold or size:
            font = self._add("fonts", f'<font xmlns="{NS}">{"<b/>" if bold else ""}<sz val="{size or 11}"/>'
                                      f'<name val="Calibri"/><family val="2"/></font>')
        fill_id = 0
        if fill:
            fill_id = self._add("fills", f'<fill xmlns="{NS}"><patternFill patternType="solid">'
                                         f'<fgColor rgb="FF{fill}"/><bgColor indexed="64"/></patternFill></fill>')
        border_id = 0
        if border:
            side = '<{0} style="thin"><color rgb="FFBFBFBF"/></{0}>'
            border_id = self._add("borders", f'<border xmlns="{NS}">' + "".join(side.format(s) for s in
                                  ("left", "right", "top", "bottom")) + "<diagonal/></border>")
        nid = self.numfmt(fmt)
        align = '<alignment wrapText="1" vertical="top"/>' if wrap else ""
        idx = self._add("cellXfs", f'<xf xmlns="{NS}" numFmtId="{nid}" fontId="{font}" fillId="{fill_id}" '
                                   f'borderId="{border_id}" xfId="0" applyNumberFormat="1" applyFont="1" '
                                   f'applyFill="1" applyBorder="1"{" applyAlignment=\"1\"" if wrap else ""}>'
                                   f'{align}</xf>')
        self.cache[key] = idx
        return idx

    def bytes(self):
        return etree.tostring(self.root, xml_declaration=True, encoding="UTF-8", standalone=True)


def style_of(styles, cell):
    fill = None
    if cell.fill is not None and cell.fill.fill_type == "solid":
        rgb = cell.fill.fgColor.rgb
        fill = rgb[-6:] if isinstance(rgb, str) else None
    border = bool(cell.border and cell.border.left and cell.border.left.style)
    return styles.xf(bold=bool(cell.font and cell.font.b), size=(cell.font.sz if cell.font and cell.font.sz
                     and float(cell.font.sz) != 11 else None), fill=fill, border=border,
                     fmt=cell.number_format or "General", wrap=bool(cell.alignment and cell.alignment.wrap_text))


def new_sheet_xml(ws, styles):
    cols = "".join(f'<col min="{column_index_from_string(k)}" max="{column_index_from_string(k)}" '
                   f'width="{d.width}" customWidth="1"/>' for k, d in sorted(
                       ws.column_dimensions.items(), key=lambda kv: column_index_from_string(kv[0])) if d.width)
    rows = []
    for r in range(1, ws.max_row + 1):
        cells = []
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            if cell.value is None and not (cell.fill and cell.fill.fill_type == "solid"):
                continue
            s = style_of(styles, cell)
            t, inner = cell_xml_children(cell.value)
            cells.append(f'<c r="{cell.coordinate}" s="{s}"' + (f' t="{t}"' if t else "") + f">{inner}</c>")
        if cells:
            h = ws.row_dimensions[r].height
            rows.append(f'<row r="{r}"' + (f' ht="{h}" customHeight="1"' if h else "") + ">" + "".join(cells) + "</row>")
    pane = ""
    if ws.freeze_panes:
        col, row = coordinate_from_string(ws.freeze_panes)
        xs, ys = column_index_from_string(col) - 1, row - 1
        pane = (f'<pane xSplit="{xs}" ySplit="{ys}" topLeftCell="{ws.freeze_panes}" activePane="bottomRight" '
                f'state="frozen"/>')
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="{NS}" xmlns:r="{RNS}">'
            f'<sheetViews><sheetView workbookViewId="0">{pane}</sheetView></sheetViews>'
            f'<sheetFormatPr defaultRowHeight="15"/>' + (f"<cols>{cols}</cols>" if cols else "") +
            "<sheetData>" + "".join(rows) + "</sheetData>"
            '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>'
            ).encode("utf-8")


def main():
    orig, built, out = sys.argv[1:4]
    only = sys.argv[4].split("|") if len(sys.argv) > 4 else None
    wo = openpyxl.load_workbook(orig)
    wn = openpyxl.load_workbook(built)
    zo = zipfile.ZipFile(orig)
    parts = {n: zo.read(n) for n in zo.namelist()}
    paths = sheet_paths(zo)
    styles = Styles(parts["xl/styles.xml"])

    changed = 0
    def same(a, b):
        if a in ("", None) and b in ("", None):
            return True
        if isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool):
            return math.isclose(a, b, rel_tol=1e-12, abs_tol=1e-12)
        return a == b

    for name in wo.sheetnames:
        if only and name not in only:
            continue
        so, sn = wo[name], wn[name]
        diffs = []
        for r in range(1, max(so.max_row, sn.max_row) + 1):
            for c in range(1, max(so.max_column, sn.max_column) + 1):
                a, b = so.cell(r, c).value, sn.cell(r, c).value
                if not same(a, b):
                    diffs.append((get_column_letter(c) + str(r), b))
        if not diffs:
            continue
        root = etree.fromstring(parts[paths[name]])
        sd = root.find(q("sheetData"))
        targets = {ref for ref, _ in diffs}
        groups = set()
        for c in sd.iter(q("c")):
            f = c.find(q("f"))
            if c.get("r") in targets and f is not None and f.get("t") == "shared":
                groups.add(f.get("si"))
        if groups:
            # розгортаємо спільні формули, яких торкаються зміни: кожна клітинка групи отримує явну формулу
            for c in list(sd.iter(q("c"))):
                f = c.find(q("f"))
                if f is not None and f.get("t") == "shared" and f.get("si") in groups:
                    ref = c.get("r")
                    explicit = so[ref].value
                    f.text = explicit[1:] if isinstance(explicit, str) and explicit.startswith("=") else f.text
                    for a in ("t", "si", "ref"):
                        if a in f.attrib:
                            del f.attrib[a]
            print(f"{name!r}: розгорнуто спільних формул груп: {len(groups)}")
        for ref, val in diffs:
            set_cell(sd, ref, val)
        parts[paths[name]] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        changed += len(diffs)
        print(f"{name!r}: змінено клітинок {len(diffs)}")

    wb = etree.fromstring(parts["xl/workbook.xml"])
    rels = etree.fromstring(parts["xl/_rels/workbook.xml.rels"])
    ct = etree.fromstring(parts["[Content_Types].xml"])
    sheets = wb.find(q("sheets"))
    next_id = max(int(s.get("sheetId")) for s in sheets) + 1
    next_num = max(int(m) for m in re.findall(r"xl/worksheets/sheet(\d+)\.xml", " ".join(parts))) + 1
    rid_n = max(int(r.get("Id")[3:]) for r in rels if r.get("Id").startswith("rId")) + 1
    for name in wn.sheetnames:
        if name in wo.sheetnames:
            continue
        pos = wn.sheetnames.index(name)
        fname = f"xl/worksheets/sheet{next_num}.xml"
        parts[fname] = new_sheet_xml(wn[name], styles)
        rid = f"rId{rid_n}"
        etree.SubElement(rels, f"{{{PNS}}}Relationship", Id=rid, Type=WS_TYPE, Target=f"worksheets/sheet{next_num}.xml")
        etree.SubElement(ct, f"{{{CT}}}Override", PartName="/" + fname, ContentType=WS_CT)
        el = etree.Element(q("sheet"), name=name, sheetId=str(next_id))
        el.set(f"{{{RNS}}}id", rid)
        existing = list(sheets)
        if pos < len(existing):
            existing[pos].addprevious(el)
        else:
            sheets.append(el)
        dn = wb.find(q("definedNames"))
        if dn is not None:
            for d in dn:
                if d.get("localSheetId") is not None and int(d.get("localSheetId")) >= pos:
                    d.set("localSheetId", str(int(d.get("localSheetId")) + 1))
        for bv in wb.iter(q("workbookView")):
            for attr in ("activeTab", "firstSheet"):
                if bv.get(attr) is not None and int(bv.get(attr)) >= pos:
                    bv.set(attr, str(int(bv.get(attr)) + 1))
        print(f"додано аркуш {name!r} → {fname}")
        next_id, next_num, rid_n = next_id + 1, next_num + 1, rid_n + 1

    calc = wb.find(q("calcPr"))
    if calc is None:
        calc = etree.SubElement(wb, q("calcPr"))
    calc.set("fullCalcOnLoad", "1")
    if "xl/calcChain.xml" in parts:
        del parts["xl/calcChain.xml"]
        for r in list(rels):
            if r.get("Target", "").endswith("calcChain.xml"):
                rels.remove(r)
        for o in list(ct):
            if o.get("PartName") == "/xl/calcChain.xml":
                ct.remove(o)

    ser = lambda e: etree.tostring(e, xml_declaration=True, encoding="UTF-8", standalone=True)
    parts["xl/workbook.xml"], parts["xl/_rels/workbook.xml.rels"], parts["[Content_Types].xml"] = ser(wb), ser(rels), ser(ct)
    parts["xl/styles.xml"] = styles.bytes()

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zw:
        order = [n for n in zo.namelist() if n in parts] + [n for n in parts if n not in zo.namelist()]
        for n in order:
            zw.writestr(n, parts[n])
    open(out, "wb").write(buf.getvalue())
    print(f"змінено клітинок усього: {changed}; збережено {out}")


if __name__ == "__main__":
    main()
