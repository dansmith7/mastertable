#!/usr/bin/env python3
"""Синхронизация Производства в Китае — переопределения плана."""

from openpyxl import load_workbook
from pathlib import Path

EXCEL_FILE = Path(__file__).parent / "Мастер_таблица_Производство_v3 (3).xlsx"

# Проект -> Произведено план (шт)
PRODUCTION_PLAN = {
    "SL": 500,
}


def sync_production():
    wb = load_workbook(EXCEL_FILE)
    if "Производство в Китае" not in wb.sheetnames:
        print("Лист Производство в Китае не найден")
        return

    ws = wb["Производство в Китае"]
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    col_idx = {h: i + 1 for i, h in enumerate(headers)}

    if "Произведено план" not in col_idx:
        print("Столбец Произведено план не найден")
        return

    plan_col = col_idx["Произведено план"]
    proj_col = col_idx.get("Проект", 1)
    sub_col = col_idx.get("Подпроект", 2)

    for row in range(2, ws.max_row + 1):
        proj = ws.cell(row, proj_col).value
        if not proj or str(proj).strip() not in PRODUCTION_PLAN:
            continue
        sub = ws.cell(row, sub_col).value
        # Обновляем только родительскую строку проекта (без подпроекта)
        if sub is None or (isinstance(sub, str) and not str(sub).strip()):
            plan_val = PRODUCTION_PLAN[str(proj).strip()]
            ws.cell(row, plan_col, plan_val)

    wb.save(EXCEL_FILE)
    print("Производство в Китае: план SL = 500 шт")


if __name__ == "__main__":
    sync_production()
