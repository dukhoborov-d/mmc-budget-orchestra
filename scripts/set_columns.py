#!/usr/bin/env python3
"""Приховує / показує колонки й задає ширину прямо в XML аркуша (решта пакета не змінюється).

  python3 -I scripts/set_columns.py <файл.xlsx> <вихід.xlsx> <spec.json>

spec.json: {"<аркуш>": {"hide": ["S:AV", "AY:BF"], "show": ["AW:AX"], "width": {"AW:AX": 12.5}}}
"""
import json
import sys
import zipfile

from lxml import etree
from openpyxl.utils import column_index_from_string as ci

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
q = lambda t: f"{{{NS}}}{t}"


def sheet_paths(z):
    wb = etree.fromstring(z.read("xl/workbook.xml"))
    rels = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    rmap = {r.get("Id"): r.get("Target") for r in rels}
    out = {}
    for s in wb.find(q("sheets")):
        t = rmap[s.get(f"{{{RNS}}}id")].lstrip("/")
        out[s.get("name")] = t if t.startswith("xl/") else "xl/" + t
    return out


def rng(spec):
    a, _, b = spec.partition(":")
    return range(ci(a), ci(b or a) + 1)


def apply(xml, spec):
    root = etree.fromstring(xml)
    cols = root.find(q("cols"))
    per = {}
    if cols is not None:
        for c in cols:
            attrs = dict(c.attrib)
            for i in range(int(attrs.pop("min")), int(attrs.pop("max")) + 1):
                per[i] = dict(attrs)
    else:
        cols = etree.Element(q("cols"))
        sd = root.find(q("sheetData"))
        sd.addprevious(cols)
    default_w = "9.1796875"
    for s in spec.get("hide", []):
        for i in rng(s):
            per.setdefault(i, {"width": default_w, "customWidth": "1"})["hidden"] = "1"
    for s in spec.get("show", []):
        for i in rng(s):
            per.setdefault(i, {"width": default_w, "customWidth": "1"}).pop("hidden", None)
    for s, w in spec.get("width", {}).items():
        for i in rng(s):
            d = per.setdefault(i, {})
            d["width"] = str(w)
            d["customWidth"] = "1"
    for c in list(cols):
        cols.remove(c)
    keys = sorted(per)
    start = prev = None
    for i in keys + [None]:
        if start is not None and (i is None or i != prev + 1 or per[i] != per[start]):
            e = etree.SubElement(cols, q("col"))
            e.set("min", str(start))
            e.set("max", str(prev))
            for k, v in per[start].items():
                e.set(k, v)
            start = None
        if i is not None and start is None:
            start = i
        prev = i
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def main():
    src, out, spath = sys.argv[1:4]
    spec = json.load(open(spath, encoding="utf-8"))
    z = zipfile.ZipFile(src)
    paths = sheet_paths(z)
    targets = {paths[n]: s for n, s in spec.items()}
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in z.infolist():
            data = z.read(it.filename)
            if it.filename in targets:
                data = apply(data, targets[it.filename])
            zo.writestr(it, data)
    print(out)


if __name__ == "__main__":
    main()
