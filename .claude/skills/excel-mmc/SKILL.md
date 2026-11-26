---
name: excel-mmc
description: Правила роботи з Excel-файлами бюджету MMC Ukraine — читання, зміна, збереження з відновленням externalLink, перерахунок і перевірки. Використовувати перед будь-якою зміною бюджетного файлу.
---

# Excel MMC

## Читання
- Значення: `openpyxl.load_workbook(path, data_only=True)`; формули: без `data_only`.
- Огляд аркуша: `python3 scripts/dump_sheets.py <файл> --sheet "<аркуш>" --rows 1:60`.
- Запускати Python з `-I` і не з папки з завантаженими файлами.

## Зміна
1. Оригінал — у `data/in/`, ніколи не змінювати.
2. Копія — у `data/work/`, зміни лише там.
3. Записувати формули, а не обчислені значення, якщо значення залежить від інших клітинок.
4. Не додавати коментарів і приміток у клітинки.
5. Не змінювати колонки й вкладки 2028–2029.

## Збереження
```
python3 scripts/fix_externallinks.py data/in/<оригінал>.xlsx data/work/<копія>.xlsx
python3 scripts/recalc.py data/work/<копія>.xlsx
python3 scripts/run_checks.py data/work/<копія>.xlsx
```
Потім — копія в `data/out/<назва>_v{N}.xlsx`.

## Курси
`python3 scripts/nbu_rates.py USD 2026-10-31` або `--start 2026-01-01 --end 2026-10-31`. Лише НБУ.

## Візуальна перевірка
За потреби: `soffice --headless --convert-to pdf` і переглянути потрібні сторінки.
