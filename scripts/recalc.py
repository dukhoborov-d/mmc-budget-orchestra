#!/usr/bin/env python3
"""Перерахунок формул через LibreOffice для перевірок.

  python3 scripts/recalc.py data/work/budget_v3.xlsx

Створює поруч <назва>.calc.xlsx з обчисленими значеннями — з нього читають перевірки
і dump_sheets. Сам робочий файл не змінюється (LibreOffice при збереженні може зіпсувати
форматування чи externalLink), Excel перерахує його при відкритті (fullCalcOnLoad
ставить fix_externallinks.py).
"""
import os
import shutil
import subprocess
import sys
import tempfile


def recalc(path):
    path = os.path.abspath(path)
    base, _ = os.path.splitext(path)
    out_path = base + ".calc.xlsx"
    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "in.xlsx")
        shutil.copy(path, src)
        profile = "file://" + os.path.join(tmp, "profile")
        cmd = ["soffice", f"-env:UserInstallation={profile}", "--headless", "--calc",
               "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", os.path.join(tmp, "out"), src]
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=600)
        produced = os.path.join(tmp, "out", "in.xlsx")
        if r.returncode != 0 or not os.path.exists(produced):
            sys.exit(f"LibreOffice не перерахував файл:\n{r.stdout}\n{r.stderr}")
        shutil.move(produced, out_path)
    print(out_path)
    return out_path


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    recalc(sys.argv[1])
