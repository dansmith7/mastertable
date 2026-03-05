#!/usr/bin/env python3
"""Синхронизация Закупки в РФ — подпроекты из Производства."""

import pandas as pd
from openpyxl import load_workbook
from pathlib import Path

EXCEL_FILE = Path(__file__).parent / "Мастер_таблица_Производство_v3 (3).xlsx"

OUT_HEADERS = ["Проект", "Подпроект", "Компонент", "Стоимость", "Кол-во (план)", "Кол-во (факт)", "Комментарий"]


def sync_zakup():
    prod = pd.read_excel(EXCEL_FILE, sheet_name="Производство в Китае")
    zakup = pd.read_excel(EXCEL_FILE, sheet_name="Закупка в РФ")

    # Подпроекты из Production по проекту
    def get_subprojects(proj_name):
        subs = []
        for _, r in prod.iterrows():
            if r.get("Проект") == proj_name:
                sub = r.get("Подпроект")
                if pd.notna(sub) and str(sub).strip():
                    subs.append(str(sub).strip())
        return list(dict.fromkeys(subs))

    # Добавляем столбец Подпроект, если нет
    if "Подпроект" not in zakup.columns and "Диагональ" in zakup.columns:
        zakup = zakup.rename(columns={"Диагональ": "Подпроект"})
    if "Подпроект" not in zakup.columns:
        zakup["Подпроект"] = None

    zakup_rows = []
    for _, r in zakup.iterrows():
        proj = r.get("Проект")
        if pd.isna(proj) or not str(proj).strip():
            continue
        proj = str(proj).strip()
        subs = get_subprojects(proj)

        if subs:
            for sub in subs:
                row = {
                    "Проект": proj,
                    "Подпроект": sub,
                    "Компонент": r.get("Компонент"),
                    "Стоимость": r.get("Стоимость"),
                    "Кол-во (план)": r.get("Кол-во (план)"),
                    "Кол-во (факт)": r.get("Кол-во (факт)"),
                    "Комментарий": r.get("Комментарий"),
                }
                zakup_rows.append(row)
        else:
            zakup_rows.append({
                "Проект": proj,
                "Подпроект": None,
                "Компонент": r.get("Компонент"),
                "Стоимость": r.get("Стоимость"),
                "Кол-во (план)": r.get("Кол-во (план)"),
                "Кол-во (факт)": r.get("Кол-во (факт)"),
                "Комментарий": r.get("Комментарий"),
            })

    wb = load_workbook(EXCEL_FILE)
    ws = wb["Закупка в РФ"]

    for row in range(ws.max_row, 0, -1):
        ws.delete_rows(row)
    for c, h in enumerate(OUT_HEADERS, 1):
        ws.cell(1, c, h)
    for i, r in enumerate(zakup_rows):
        for c, h in enumerate(OUT_HEADERS, 1):
            ws.cell(i + 2, c, r.get(h))

    wb.save(EXCEL_FILE)
    print(f"Закупка в РФ синхронизирована: {len(zakup_rows)} строк")


if __name__ == "__main__":
    sync_zakup()
