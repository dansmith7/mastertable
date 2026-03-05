#!/usr/bin/env python3
"""Добавляет столбец «Подпроект» (диагональ) во все листы с проектами."""

import openpyxl

SHEETS_WITH_PROJECT = [
    "Производство в Китае",
    "Закупка в РФ",
    "Логистика в РФ",
    "Пайка",
    "Сборка",
    "Поступление на склад",
]

wb = openpyxl.load_workbook("Мастер_таблица_Производство_v3 (3).xlsx", data_only=False)

for sheet_name in SHEETS_WITH_PROJECT:
    if sheet_name not in wb.sheetnames:
        continue
    ws = wb[sheet_name]
    # Проверяем, есть ли уже столбец Подпроект
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    if "Подпроект" in headers or "Диагональ" in headers:
        print(f"  {sheet_name}: столбец уже есть")
        continue
    # Вставляем столбец B (после Проект)
    ws.insert_cols(2)
    ws.cell(1, 2, "Подпроект")
    print(f"  {sheet_name}: добавлен столбец «Подпроект» (колонка B)")

wb.save("Мастер_таблица_Производство_v3 (3).xlsx")
print("\nГотово. Заполните столбец «Подпроект» (65SR, 75SR, 86SR и т.д.) в нужных строках.")
