#!/usr/bin/env python3
"""Запуск перевірок бюджетного файлу за reference/checks-config.yaml.

  python3 scripts/run_checks.py <файл.xlsx> [--only errors,balance,...] [--json]

Значення береться з <файл>.calc.xlsx (зробити scripts/recalc.py), формули — з самого файлу.
Статуси: OK / ПОМИЛКА / НЕ НАЛАШТОВАНО. Код виходу 1, якщо є хоч одна ПОМИЛКА.
"""
import argparse
import json
import os
import sys
import warnings

import openpyxl
import yaml

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from checks import CHECKS  # noqa: E402

warnings.filterwarnings("ignore")
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def main():
    p = argparse.ArgumentParser()
    p.add_argument("file")
    p.add_argument("--only")
    p.add_argument("--config", default=os.path.join(ROOT, "reference", "checks-config.yaml"))
    p.add_argument("--json", action="store_true")
    a = p.parse_args()

    with open(a.config, encoding="utf-8") as f:
        cfg = yaml.safe_load(f) or {}

    calc = os.path.splitext(a.file)[0] + ".calc.xlsx"
    values_path = calc if os.path.exists(calc) else a.file
    wb_f = openpyxl.load_workbook(a.file, data_only=False)
    wb_v = openpyxl.load_workbook(values_path, data_only=True)
    note = None if values_path == calc else "немає .calc.xlsx — значення можуть бути застарілими; запустіть scripts/recalc.py"

    names = a.only.split(",") if a.only else list(CHECKS)
    results = []
    for name in names:
        fn = CHECKS[name]
        section = cfg.get(name, {}) or {}
        if name != "errors" and not section.get("enabled"):
            results.append({"check": name, "status": "НЕ НАЛАШТОВАНО", "findings": []})
            continue
        try:
            findings = fn(section, wb_v, wb_f, cfg)
            results.append({"check": name, "status": "ПОМИЛКА" if findings else "OK", "findings": findings})
        except Exception as e:  # налаштування не відповідає файлу
            results.append({"check": name, "status": "ПОМИЛКА", "findings": [f"перевірка не виконалась: {e}"]})

    if a.json:
        print(json.dumps({"note": note, "results": results}, ensure_ascii=False, indent=1))
    else:
        if note:
            print("УВАГА:", note)
        for r in results:
            print(f"[{r['status']}] {r['check']}")
            for f_ in r["findings"][:50]:
                print("   -", f_)
            if len(r["findings"]) > 50:
                print(f"   … ще {len(r['findings']) - 50}")
    sys.exit(1 if any(r["status"] == "ПОМИЛКА" for r in results) else 0)


if __name__ == "__main__":
    main()
