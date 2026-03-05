#!/usr/bin/env python3
"""Синхронизация Пайки — переопределения."""

from datetime import datetime
from openpyxl import load_workbook
from pathlib import Path

EXCEL_FILE = Path(__file__).parent / "Мастер_таблица_Производство_v3 (3).xlsx"

# RT пайка — декабрь 2025
PAIKA_RT_DEC2025 = {
    "Проект": "RT",
    "Дата пайки": datetime(2025, 12, 15),
    "Кол-во (план)": 1016,
    "Кол-во (факт)": 980,
}


def sync_paika():
    wb = load_workbook(EXCEL_FILE)
    if "Пайка" not in wb.sheetnames:
        print("Лист Пайка не найден")
        return

    ws = wb["Пайка"]
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    col_idx = {h: i + 1 for i, h in enumerate(headers)}

    # Ищем строку RT — обновляем или добавляем
    rt_row = None
    for row in range(2, ws.max_row + 1):
        proj = ws.cell(row, 1).value
        if proj and str(proj).strip() == "RT":
            rt_row = row
            break

    if rt_row:
        for col_name, val in PAIKA_RT_DEC2025.items():
            if col_name in col_idx:
                ws.cell(rt_row, col_idx[col_name], val)
    else:
        # Добавляем новую строку
        new_row = ws.max_row + 1
        for col_name, val in PAIKA_RT_DEC2025.items():
            if col_name in col_idx:
                ws.cell(new_row, col_idx[col_name], val)

    wb.save(EXCEL_FILE)
    print("Пайка обновлена")


if __name__ == "__main__":
    sync_paika()
