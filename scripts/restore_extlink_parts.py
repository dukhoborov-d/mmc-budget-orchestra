#!/usr/bin/env python3
"""Повертає побайтово частини xl/externalLinks/* (разом з .rels) з оригіналу у змінений файл.

  python3 -I scripts/restore_extlink_parts.py <оригінал.xlsx> <змінений.xlsx>

openpyxl перезаписує externalLink без alternateUrls; цей крок повертає оригінальні частини,
якщо набір файлів externalLink однаковий.
"""
import os
import shutil
import sys
import tempfile
import zipfile

orig, new = sys.argv[1:3]
with zipfile.ZipFile(orig) as zo:
    parts = {n: zo.read(n) for n in zo.namelist() if n.startswith("xl/externalLinks/")}
with zipfile.ZipFile(new) as zn:
    names = zn.namelist()
    if sorted(n for n in names if n.startswith("xl/externalLinks/")) != sorted(parts):
        sys.exit("Набір externalLink відрізняється — нічого не змінено")
    fd, tmp = tempfile.mkstemp(suffix=".xlsx")
    os.close(fd)
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zt:
        for n in names:
            zt.writestr(zn.getinfo(n), parts.get(n, zn.read(n)))
shutil.move(tmp, new)
print(f"externalLink: повернуто {len(parts)} частин з оригіналу")
