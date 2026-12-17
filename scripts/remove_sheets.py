#!/usr/bin/env python3
"""Видаляє аркуші з xlsx на рівні XML (решта пакета без змін).

  python3 -I scripts/remove_sheets.py <вхід.xlsx> <вихід.xlsx> "<аркуш1>|<аркуш2>"
"""
import re
import sys
import zipfile

from lxml import etree

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
q = lambda t: f"{{{NS}}}{t}"


def main():
    src, out, names = sys.argv[1], sys.argv[2], set(sys.argv[3].split("|"))
    z = zipfile.ZipFile(src)
    wb = etree.fromstring(z.read("xl/workbook.xml"))
    rels = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    ct = etree.fromstring(z.read("[Content_Types].xml"))
    rmap = {r.get("Id"): r for r in rels}
    sheets = wb.find(q("sheets"))
    old = [s.get("name") for s in sheets]
    drop = set()
    for s in list(sheets):
        if s.get("name") in names:
            r = rmap[s.get(f"{{{RNS}}}id")]
            t = r.get("Target").lstrip("/")
            drop.add(t if t.startswith("xl/") else "xl/" + t)
            rels.remove(r)
            sheets.remove(s)
    new = [s.get("name") for s in sheets]
    dn = wb.find(q("definedNames"))
    if dn is not None:
        for d in list(dn):
            ls = d.get("localSheetId")
            if ls is not None:
                if old[int(ls)] in names:
                    dn.remove(d)
                else:
                    d.set("localSheetId", str(new.index(old[int(ls)])))
            elif d.text and any(f"'{n}'!" in d.text for n in names):
                dn.remove(d)
    for v in wb.iter(q("workbookView")):
        at = int(v.get("activeTab", 0))
        v.set("activeTab", str(new.index(old[at])) if old[at] in new else "0")
        v.set("firstSheet", "0")
    for o in list(ct):
        if o.get("PartName", "").lstrip("/") in drop:
            ct.remove(o)
    drels = {p.replace("worksheets/", "worksheets/_rels/") + ".rels" for p in drop}
    ser = lambda e: etree.tostring(e, xml_declaration=True, encoding="UTF-8", standalone=True)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in z.infolist():
            n = it.filename
            if n in drop or n in drels:
                continue
            data = {"xl/workbook.xml": ser(wb), "xl/_rels/workbook.xml.rels": ser(rels),
                    "[Content_Types].xml": ser(ct)}.get(n) or z.read(n)
            zo.writestr(it, data)
    print(f"видалено: {sorted(names & set(old))}")


if __name__ == "__main__":
    main()
