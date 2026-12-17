#!/usr/bin/env python3
"""Переносить аркуші з одного xlsx в інший на рівні XML, з форматуванням і живими формулами.

  python3 -I scripts/transplant_sheets.py <ціль.xlsx> <джерело.xlsx> <mapping.json> <вихід.xlsx>

mapping.json:
{
  "copy":   {"<аркуш у джерелі>": "<нова назва в цілі>", ...},
  "hidden": ["<нова назва>", ...],          # які нові аркуші приховати
  "after":  "<аркуш у цілі>",               # куди вставити блок (за замовчуванням — у кінець)
  "remove": ["<аркуш у цілі>", ...]          # аркуші цілі, які треба видалити
}

У формулах скопійованих аркушів посилання на аркуші з "copy" замінюються новими назвами;
посилання на інші аркуші лишаються як є і ведуть на однойменні аркуші цілі (вони мають бути
однаковими в обох файлах). Стилі, числові формати й умовне форматування переносяться,
спільні рядки дописуються в sharedStrings цілі. Коментарі, малюнки й гіперпосилання
скопійованих аркушів не переносяться. Пакет цілі поза зміненими частинами лишається побайтово.
"""
import copy
import json
import re
import sys
import zipfile

from lxml import etree

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PNS = "http://schemas.openxmlformats.org/package/2006/relationships"
CTNS = "http://schemas.openxmlformats.org/package/2006/content-types"
XM = "http://schemas.microsoft.com/office/excel/2006/main"
WS_TYPE = RNS + "/worksheet"
WS_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
q = lambda t: f"{{{NS}}}{t}"


def sheet_map(z):
    wb = etree.fromstring(z.read("xl/workbook.xml"))
    rels = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    rmap = {r.get("Id"): r.get("Target") for r in rels}
    out = {}
    for s in wb.find(q("sheets")):
        t = rmap[s.get(f"{{{RNS}}}id")].lstrip("/")
        out[s.get("name")] = t if t.startswith("xl/") else "xl/" + t
    return out


def qname(n):
    return "'" + n.replace("'", "''") + "'!"


def make_renamer(mapping):
    # довші назви першими, щоб 'X 2027 FUSO' не зачепило 'X 2027'
    pairs = sorted(mapping.items(), key=lambda kv: -len(kv[0]))
    plain = re.compile(r"(?<![\w'\.])([A-Za-z_][\w\.]*)!")

    def ren(text):
        for old, new in pairs:
            text = text.replace(qname(old), qname(new))

        def sub(m):
            n = m.group(1)
            return qname(mapping[n]) if n in mapping else m.group(0)
        return plain.sub(sub, text)
    return ren


class Styles:
    def __init__(self, tgt_xml, src_xml):
        self.t = etree.fromstring(tgt_xml)
        self.s = etree.fromstring(src_xml)

    def _sec(self, root, tag, create=False, before=None):
        e = root.find(q(tag))
        if e is None and create:
            e = etree.Element(q(tag))
            idx = 0
            for i, ch in enumerate(root):
                if ch.tag == q(before):
                    idx = i
                    break
            root.insert(idx, e)
        return e

    def merge(self):
        t, s = self.t, self.s
        # числові формати
        nmap = {}
        tnf = self._sec(t, "numFmts", True, "fonts")
        codes = {e.get("formatCode"): int(e.get("numFmtId")) for e in tnf}
        nxt = max([163] + list(codes.values())) + 1
        snf = self._sec(s, "numFmts")
        for e in (snf if snf is not None else []):
            sid, code = int(e.get("numFmtId")), e.get("formatCode")
            if code in codes:
                nmap[sid] = codes[code]
            else:
                ne = copy.deepcopy(e)
                ne.set("numFmtId", str(nxt))
                tnf.append(ne)
                codes[code] = nxt
                nmap[sid] = nxt
                nxt += 1
        tnf.set("count", str(len(tnf)))
        offs = {}
        for tag in ("fonts", "fills", "borders"):
            ts, ss = self._sec(t, tag), self._sec(s, tag)
            offs[tag] = len(ts)
            for e in ss:
                ts.append(copy.deepcopy(e))
            ts.set("count", str(len(ts)))
        txf, sxf = self._sec(t, "cellXfs"), self._sec(s, "cellXfs")
        self.xf_off = len(txf)
        for e in sxf:
            ne = copy.deepcopy(e)
            ne.set("fontId", str(int(ne.get("fontId", 0)) + offs["fonts"]))
            ne.set("fillId", str(int(ne.get("fillId", 0)) + offs["fills"]))
            ne.set("borderId", str(int(ne.get("borderId", 0)) + offs["borders"]))
            nf = int(ne.get("numFmtId", 0))
            ne.set("numFmtId", str(nmap.get(nf, nf)))
            txf.append(ne)
        txf.set("count", str(len(txf)))
        tdx, sdx = self._sec(t, "dxfs", True, "tableStyles"), self._sec(s, "dxfs")
        self.dxf_off = len(tdx)
        for e in (sdx if sdx is not None else []):
            ne = copy.deepcopy(e)
            for n in ne.iter(q("numFmt")):
                old = int(n.get("numFmtId"))
                if old in nmap:
                    n.set("numFmtId", str(nmap[old]))
            tdx.append(ne)
        tdx.set("count", str(len(tdx)))

    def bytes(self):
        return etree.tostring(self.t, xml_declaration=True, encoding="UTF-8", standalone=True)


def main():
    tgt, src, mpath, out = sys.argv[1:5]
    cfg = json.load(open(mpath, encoding="utf-8"))
    mapping = cfg["copy"]
    hidden = set(cfg.get("hidden", []))
    remove = set(cfg.get("remove", []))
    zt, zs = zipfile.ZipFile(tgt), zipfile.ZipFile(src)
    tmap, smap = sheet_map(zt), sheet_map(zs)
    for n in mapping:
        if n not in smap:
            sys.exit(f"немає аркуша в джерелі: {n}")
    for n in mapping.values():
        if n in tmap and n not in remove:
            sys.exit(f"аркуш уже є в цілі: {n}")

    styles = Styles(zt.read("xl/styles.xml"), zs.read("xl/styles.xml"))
    styles.merge()

    tsst = etree.fromstring(zt.read("xl/sharedStrings.xml"))
    ssst = etree.fromstring(zs.read("xl/sharedStrings.xml"))
    s_items = list(ssst)
    sst_map = {}

    def sst_idx(i):
        if i not in sst_map:
            tsst.append(copy.deepcopy(s_items[i]))
            sst_map[i] = len(tsst) - 1
        return sst_map[i]

    ren = make_renamer(mapping)
    used = {int(re.search(r"sheet(\d+)\.xml", p).group(1)) for p in zt.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", p)}
    nxt_file = max(used) + 1
    new_parts = {}
    new_sheets = []
    for sname, nname in mapping.items():
        root = etree.fromstring(zs.read(smap[sname]))
        for c in root.iter(q("c")):
            if c.get("s") is not None:
                c.set("s", str(int(c.get("s")) + styles.xf_off))
            if c.get("t") == "s":
                v = c.find(q("v"))
                if v is not None and v.text is not None:
                    v.text = str(sst_idx(int(v.text)))
        for r in root.iter(q("row")):
            if r.get("s") is not None:
                r.set("s", str(int(r.get("s")) + styles.xf_off))
        for col in root.iter(q("col")):
            if col.get("style") is not None:
                col.set("style", str(int(col.get("style")) + styles.xf_off))
        for rule in root.iter(q("cfRule")):
            if rule.get("dxfId") is not None:
                rule.set("dxfId", str(int(rule.get("dxfId")) + styles.dxf_off))
        for tag in (q("f"), q("formula"), q("formula1"), q("formula2"), f"{{{XM}}}f"):
            for e in root.iter(tag):
                if e.text:
                    e.text = ren(e.text)
        for tag in ("drawing", "legacyDrawing", "legacyDrawingHF", "picture", "oleObjects",
                    "controls", "tableParts", "hyperlinks"):
            for e in root.findall(q(tag)):
                root.remove(e)
        for sv in root.iter(q("sheetView")):
            if sv.get("tabSelected"):
                sv.attrib.pop("tabSelected")
        part = f"xl/worksheets/sheet{nxt_file}.xml"
        nxt_file += 1
        new_parts[part] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        new_sheets.append((nname, part))

    tsst.set("uniqueCount", str(len(tsst)))
    tsst.set("count", str(int(tsst.get("count", len(tsst))) + len(sst_map)))

    # workbook.xml, rels, content types
    wb = etree.fromstring(zt.read("xl/workbook.xml"))
    rels = etree.fromstring(zt.read("xl/_rels/workbook.xml.rels"))
    ct = etree.fromstring(zt.read("[Content_Types].xml"))
    sheets = wb.find(q("sheets"))
    old_order = [s.get("name") for s in sheets]
    drop_parts = set()
    for s in list(sheets):
        if s.get("name") in remove:
            rid = s.get(f"{{{RNS}}}id")
            for r in list(rels):
                if r.get("Id") == rid:
                    rels.remove(r)
            drop_parts.add(tmap[s.get("name")])
            sheets.remove(s)
    rid_n = max(int(re.sub(r"\D", "", r.get("Id")) or 0) for r in rels) + 1
    sid_n = max(int(s.get("sheetId")) for s in sheets) + 1
    pos = len(sheets)
    if cfg.get("after"):
        names = [s.get("name") for s in sheets]
        pos = names.index(cfg["after"]) + 1
    for i, (nname, part) in enumerate(new_sheets):
        rid = f"rId{rid_n + i}"
        e = etree.Element(q("sheet"))
        e.set("name", nname)
        e.set("sheetId", str(sid_n + i))
        if nname in hidden:
            e.set("state", "hidden")
        e.set(f"{{{RNS}}}id", rid)
        sheets.insert(pos + i, e)
        r = etree.SubElement(rels, f"{{{PNS}}}Relationship")
        r.set("Id", rid)
        r.set("Type", WS_TYPE)
        r.set("Target", part.replace("xl/", "", 1))
        o = etree.SubElement(ct, f"{{{CTNS}}}Override")
        o.set("PartName", "/" + part)
        o.set("ContentType", WS_CT)
    for p in drop_parts:
        for o in list(ct):
            if o.get("PartName") == "/" + p:
                ct.remove(o)
    # localSheetId у визначених іменах — за новим порядком аркушів
    new_order = [s.get("name") for s in sheets]
    dn = wb.find(q("definedNames"))
    if dn is not None:
        for d in list(dn):
            ls = d.get("localSheetId")
            if ls is None:
                continue
            nm = old_order[int(ls)]
            if nm not in new_order:
                dn.remove(d)
            else:
                d.set("localSheetId", str(new_order.index(nm)))
    bv = wb.find(q("bookViews"))
    if bv is not None:
        for v in bv:
            at = int(v.get("activeTab", 0))
            if at < len(old_order) and old_order[at] in new_order:
                v.set("activeTab", str(new_order.index(old_order[at])))
            else:
                v.set("activeTab", "0")
            v.set("firstSheet", "0")
    calc = wb.find(q("calcPr"))
    if calc is None:
        calc = etree.SubElement(wb, q("calcPr"))
    calc.set("fullCalcOnLoad", "1")
    for r in list(rels):
        if r.get("Target", "").endswith("calcChain.xml"):
            rels.remove(r)
    for o in list(ct):
        if o.get("PartName") == "/xl/calcChain.xml":
            ct.remove(o)

    drop_rels = {p.replace("worksheets/", "worksheets/_rels/") + ".rels" for p in drop_parts}
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zo:
        for item in zt.infolist():
            n = item.filename
            if n in drop_parts or n in drop_rels or n == "xl/calcChain.xml":
                continue
            if n == "xl/styles.xml":
                zo.writestr(item, styles.bytes())
            elif n == "xl/sharedStrings.xml":
                zo.writestr(item, etree.tostring(tsst, xml_declaration=True, encoding="UTF-8", standalone=True))
            elif n == "xl/workbook.xml":
                zo.writestr(item, etree.tostring(wb, xml_declaration=True, encoding="UTF-8", standalone=True))
            elif n == "xl/_rels/workbook.xml.rels":
                zo.writestr(item, etree.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True))
            elif n == "[Content_Types].xml":
                zo.writestr(item, etree.tostring(ct, xml_declaration=True, encoding="UTF-8", standalone=True))
            else:
                zo.writestr(item, zt.read(n))
        for p, data in new_parts.items():
            zo.writestr(p, data)
    print(f"додано {len(new_sheets)} аркушів, видалено {len(drop_parts)}; xf+{styles.xf_off}, рядків sst +{len(sst_map)}")


if __name__ == "__main__":
    main()
