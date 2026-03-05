#!/usr/bin/env python3
"""Синхронизация Поступления на склад из Сборки."""

import pandas as pd
from openpyxl import load_workbook
from pathlib import Path

EXCEL_FILE = Path(__file__).parent / "Мастер_таблица_Производство_v3 (3).xlsx"

OUT_HEADERS = ["Проект", "Подпроект", "Дата поступления", "К поступлению", "Получено фактически"]


def sync_sklad():
    sborka = pd.read_excel(EXCEL_FILE, sheet_name="Сборка")
    wb = load_workbook(EXCEL_FILE)

    if "Поступление на склад" not in wb.sheetnames:
        ws = wb.create_sheet("Поступление на склад")
    else:
        ws = wb["Поступление на склад"]

    # Сохраняем существующее "Получено фактически" по ключу (Проект, Подпроект)
    existing = {}
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    if "Получено фактически" in headers:
        col_idx = {h: i + 1 for i, h in enumerate(headers)}
        for row in range(2, ws.max_row + 1):
            key = (ws.cell(row, 1).value, ws.cell(row, 2).value)
            val = ws.cell(row, col_idx["Получено фактически"]).value
            if key not in existing or (pd.notna(val) and val != ""):
                existing[key] = val

    sklad_rows = []
    for _, r in sborka.iterrows():
        proj = r.get("Проект")
        if pd.isna(proj) or not str(proj).strip():
            continue
        proj = str(proj).strip()
        sub = r.get("Подпроект")
        sub_val = sub if pd.notna(sub) and str(sub).strip() else None
        key = (proj, sub_val)

        k_postup = r.get("Кол-во (факт)")
        if pd.notna(k_postup) and isinstance(k_postup, (int, float)):
            k_postup = int(k_postup)
        else:
            k_postup = None

        date_sborka = r.get("Дата сборки")
        # Профдисплеи и RT — получено фактически = всё, что собрано (К поступлению)
        if proj in ("Профдисплеи", "RT"):
            poluchono = k_postup
        else:
            poluchono = existing.get(key) if existing else None

        sklad_rows.append({
            "Проект": proj,
            "Подпроект": sub_val,
            "Дата поступления": date_sborka,
            "К поступлению": k_postup,
            "Получено фактически": poluchono,
        })

    for row in range(ws.max_row, 0, -1):
        ws.delete_rows(row)
    for c, h in enumerate(OUT_HEADERS, 1):
        ws.cell(1, c, h)
    for i, r in enumerate(sklad_rows):
        for c, h in enumerate(OUT_HEADERS, 1):
            ws.cell(i + 2, c, r.get(h))

    wb.save(EXCEL_FILE)
    print(f"Поступление на склад синхронизировано: {len(sklad_rows)} строк")


if __name__ == "__main__":
    sync_sklad()
