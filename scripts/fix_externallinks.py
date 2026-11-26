#!/usr/bin/env python3
"""Відновлює зовнішні посилання (externalLink), які губляться після збереження через openpyxl.

  python3 scripts/fix_externallinks.py <оригінал.xlsx> <змінений.xlsx>          # відновити
  python3 scripts/fix_externallinks.py --check <оригінал.xlsx> <змінений.xlsx>  # лише перевірити

Що робить: якщо в оригіналі є xl/externalLinks/*, а в зміненому файлі їх немає або менше,
копіює частини externalLink разом з їхніми .rels, додає зв'язки у workbook.xml.rels,
елемент <externalReferences> у workbook.xml і записи в [Content_Types].xml.
Також ставить fullCalcOnLoad, щоб Excel перерахував файл при відкритті.
"""
import re
import shutil
import sys
import tempfile
import zipfile

NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
EXT_TYPE = NS_REL + "/externalLink"
CT_EXT = "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"


def ext_parts(z):
    return sorted(n for n in z.namelist() if re.fullmatch(r"xl/externalLinks/externalLink\d+\.xml", n))


def check(orig, new):
    with zipfile.ZipFile(orig) as zo, zipfile.ZipFile(new) as zn:
        o, n = ext_parts(zo), ext_parts(zn)
        wb = zn.read("xl/workbook.xml").decode("utf-8")
        refs = len(re.findall(r"<externalReference\b", wb))
    ok = len(n) >= len(o) and refs >= len(o)
    print(f"externalLink: оригінал {len(o)}, змінений файл {len(n)}, посилань у workbook.xml {refs} — "
          + ("OK" if ok else "ВТРАЧЕНО"))
    return ok


def set_full_calc(wb_xml):
    if "<calcPr" in wb_xml:
        if "fullCalcOnLoad" not in wb_xml:
            wb_xml = wb_xml.replace("<calcPr", '<calcPr fullCalcOnLoad="1"', 1)
    else:
        wb_xml = wb_xml.replace("</workbook>", '<calcPr fullCalcOnLoad="1"/></workbook>')
    return wb_xml


def restore(orig, new):
    with zipfile.ZipFile(orig) as zo:
        o_parts = ext_parts(zo)
        o_files = {n: zo.read(n) for n in zo.namelist()
                   if n.startswith("xl/externalLinks/")}
    with zipfile.ZipFile(new) as zn:
        n_files = {n: zn.read(n) for n in zn.namelist()}
    infos = None

    wb = n_files["xl/workbook.xml"].decode("utf-8")
    rels = n_files["xl/_rels/workbook.xml.rels"].decode("utf-8")
    ct = n_files["[Content_Types].xml"].decode("utf-8")

    if o_parts and len(ext_parts(zipfile.ZipFile(new))) < len(o_parts):
        # прибрати неповні залишки, щоб не було дублікатів
        for k in [k for k in n_files if k.startswith("xl/externalLinks/")]:
            del n_files[k]
        rels = re.sub(r'<Relationship[^>]*Type="%s"[^>]*/>' % re.escape(EXT_TYPE), "", rels)
        wb = re.sub(r"<externalReferences>.*?</externalReferences>", "", wb, flags=re.S)
        ct = re.sub(r'<Override[^>]*PartName="/xl/externalLinks/[^"]*"[^>]*/>', "", ct)

        n_files.update(o_files)
        used = {int(x) for x in re.findall(r'Id="rId(\d+)"', rels)}
        nxt = max(used or {0}) + 1
        refs = []
        for part in o_parts:
            rid = f"rId{nxt}"
            nxt += 1
            target = part.replace("xl/", "", 1)
            rels = rels.replace("</Relationships>",
                                f'<Relationship Id="{rid}" Type="{EXT_TYPE}" Target="{target}"/></Relationships>')
            refs.append(f'<externalReference r:id="{rid}"/>')
            ct = ct.replace("</Types>", f'<Override PartName="/{part}" ContentType="{CT_EXT}"/></Types>')
        block = "<externalReferences>" + "".join(refs) + "</externalReferences>"
        # за схемою externalReferences іде після sheets (і definedNames, якщо є — перед ними)
        if "<definedNames" in wb:
            wb = wb.replace("<definedNames", block + "<definedNames", 1)
        else:
            wb = wb.replace("</sheets>", "</sheets>" + block, 1)
        root = re.search(r"<workbook\b[^>]*>", wb).group(0)
        if "xmlns:r=" not in root:
            wb = wb.replace(root, root[:-1] + f' xmlns:r="{NS_REL}">', 1)
        print(f"Відновлено externalLink: {len(o_parts)}")
    else:
        print("externalLink на місці, відновлення не потрібне")

    n_files["xl/workbook.xml"] = set_full_calc(wb).encode("utf-8")
    n_files["xl/_rels/workbook.xml.rels"] = rels.encode("utf-8")
    n_files["[Content_Types].xml"] = ct.encode("utf-8")

    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx").name
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
        # [Content_Types].xml першим
        out.writestr("[Content_Types].xml", n_files.pop("[Content_Types].xml"))
        for k, v in n_files.items():
            out.writestr(k, v)
    shutil.move(tmp, new)
    check(orig, new)


if __name__ == "__main__":
    args = sys.argv[1:]
    if args and args[0] == "--check":
        sys.exit(0 if check(args[1], args[2]) else 1)
    if len(args) != 2:
        sys.exit(__doc__)
    restore(args[0], args[1])
