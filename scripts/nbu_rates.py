#!/usr/bin/env python3
"""Офіційні курси НБУ. Єдине дозволене джерело курсів у системі.

  python3 scripts/nbu_rates.py USD 2026-10-31
  python3 scripts/nbu_rates.py JPY --start 2026-01-01 --end 2026-10-31
  python3 scripts/nbu_rates.py USD EUR JPY --month-end 2026 --json

Курс JPY НБУ публікує за 1 єну (у файлі бюджету може бути за 100 — множити окремо).
"""
import argparse
import calendar
import datetime as dt
import json
import sys
import urllib.request

ONE_DAY = "https://bank.gov.ua/NBUStatService/v1/statdirectory/exchange?valcode={c}&date={d}&json"
RANGE = ("https://bank.gov.ua/NBU_Exchange/exchange_site?start={s}&end={e}"
         "&valcode={c}&sort=exchangedate&order=asc&json")


def _get(url):
    with urllib.request.urlopen(url, timeout=30) as r:
        return json.loads(r.read().decode("utf-8"))


def rate_on(code, date):
    data = _get(ONE_DAY.format(c=code.upper(), d=date.strftime("%Y%m%d")))
    if not data:
        raise SystemExit(f"НБУ не повернув курс {code} на {date}")
    return float(data[0]["rate"])


def rates_between(code, start, end):
    data = _get(RANGE.format(c=code.lower(), s=start.strftime("%Y%m%d"), e=end.strftime("%Y%m%d")))
    out = []
    for row in data:
        d = dt.datetime.strptime(row["exchangedate"], "%d.%m.%Y").date()
        rate = float(row["rate_per_unit"]) if "rate_per_unit" in row else float(row["rate"]) / float(row.get("units", 1))
        out.append((d, rate))
    return out


def main():
    p = argparse.ArgumentParser()
    p.add_argument("codes", nargs="+", help="USD EUR JPY ... і, за потреби, дата YYYY-MM-DD останнім аргументом")
    p.add_argument("--start")
    p.add_argument("--end")
    p.add_argument("--month-end", type=int, help="курси на останній день кожного місяця року")
    p.add_argument("--json", action="store_true")
    a = p.parse_args()

    codes, date = a.codes, None
    try:
        date = dt.date.fromisoformat(codes[-1])
        codes = codes[:-1]
    except ValueError:
        pass

    result = {}
    try:
        for c in codes:
            if a.start and a.end:
                result[c] = [(d.isoformat(), r) for d, r in
                             rates_between(c, dt.date.fromisoformat(a.start), dt.date.fromisoformat(a.end))]
            elif a.month_end:
                today = dt.date.today()
                rows = []
                for m in range(1, 13):
                    d = dt.date(a.month_end, m, calendar.monthrange(a.month_end, m)[1])
                    if d > today:
                        break
                    rows.append((d.isoformat(), rate_on(c, d)))
                result[c] = rows
            else:
                d = date or dt.date.today()
                result[c] = [(d.isoformat(), rate_on(c, d))]
    except OSError as e:
        sys.exit(f"API НБУ недоступний із цієї сесії ({e}). Інші джерела курсів не використовувати — "
                 "попросити Дмитра або відкрити bank.gov.ua у браузері.")

    if a.json:
        print(json.dumps(result, ensure_ascii=False, indent=1))
    else:
        for c, rows in result.items():
            for d, r in rows:
                print(f"{c}\t{d}\t{r}")


if __name__ == "__main__":
    main()
