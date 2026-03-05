#!/usr/bin/env python3
"""Синхронизация Оплат — переопределения сумм."""

from openpyxl import load_workbook
from pathlib import Path

EXCEL_FILE = Path(__file__).parent / "Мастер_таблица_Производство_v3 (3).xlsx"

# Переопределения: (Проект, Назначение) -> {Сумма (план), Сумма (факт)}
OPLATY_OVERRIDES = {
    ("Профдисплеи", "Сборка"): {"Сумма (план)": 184120, "Сумма (факт)": 184120},
    ("RT", "Сборка"): {"Сумма (план)": 3757332.38},
}


def sync_oplaty():
    wb = load_workbook(EXCEL_FILE)
    if "Оплаты" not in wb.sheetnames:
        print("Лист Оплаты не найден")
        return

    ws = wb["Оплаты"]
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    col_idx = {h: i + 1 for i, h in enumerate(headers)}

    for row in range(2, ws.max_row + 1):
        proj = ws.cell(row, 1).value
        nazn = ws.cell(row, 2).value
        if not proj or not str(proj).strip():
            continue
        proj = str(proj).strip()
        nazn = str(nazn).strip() if nazn else ""
        key = (proj, nazn)
        if key in OPLATY_OVERRIDES:
            over = OPLATY_OVERRIDES[key]
            for col_name, val in over.items():
                if col_name in col_idx and val is not None:
                    ws.cell(row, col_idx[col_name], val)

    wb.save(EXCEL_FILE)
    print("Оплаты обновлены")


if __name__ == "__main__":
    sync_oplaty()
