#!/usr/bin/env python3
"""Синхронизация Логистики в РФ из Производства в Китае."""

import pandas as pd
from openpyxl import load_workbook
from pathlib import Path

EXCEL_FILE = Path(__file__).parent / "Мастер_таблица_Производство_v3 (3).xlsx"


def sync_logistics():
    prod = pd.read_excel(EXCEL_FILE, sheet_name="Производство в Китае")
    wb = load_workbook(EXCEL_FILE)
    ws = wb["Логистика в РФ"]

    # Сохраняем существующие Статус, Локация, даты по ключу (Проект, Подпроект, Тип)
    existing = {}
    for row in range(2, ws.max_row + 1):
        key = (
            ws.cell(row, 1).value,  # Проект
            ws.cell(row, 2).value,  # Подпроект
            ws.cell(row, 3).value,  # Тип
        )
        existing[key] = {
            "Статус": ws.cell(row, 5).value,
            "Локация": ws.cell(row, 6).value,
            "Плановая дата": ws.cell(row, 7).value,
            "Дата прихода": ws.cell(row, 8).value,
            "Фактическая дата": ws.cell(row, 9).value,
            "Комментарий": ws.cell(row, 10).value,
        }

    log_rows = []
    for _, r in prod.iterrows():
        proj = r.get("Проект")
        if pd.isna(proj) or not str(proj).strip():
            continue
        proj = str(proj).strip()
        sub = r.get("Подпроект")
        comp = r.get("Компонент")
        plan = r.get("Произведено план")
        fact = r.get("Произведено факт")
        qty = fact if pd.notna(fact) and fact > 0 else (plan if pd.notna(plan) and plan > 0 else None)

        tip = None
        if comp:
            s = str(comp).strip()
            if "Платформа" in s:
                tip = "Платформа"
            elif "Матплата" in s:
                tip = "Матплата"
            elif "Панель" in s:
                tip = "Панель"

        if not tip:
            if proj not in ("Собственный OPS", "RR"):
                continue
        elif pd.isna(sub) or not str(sub).strip():
            if "Матплата" not in str(comp or ""):
                continue

        sub_val = sub if pd.notna(sub) and str(sub).strip() else None
        key = (proj, sub_val, tip or "")
        saved = existing.get(key, {})

        log_rows.append({
            "Проект": proj,
            "Подпроект": sub_val,
            "Тип (Платформа/Матплата)": tip or "",
            "Кол-во": int(qty) if pd.notna(qty) else None,
            "Статус": saved.get("Статус") or "",
            "Локация": saved.get("Локация") or "",
            "Плановая дата прихода в РФ": saved.get("Плановая дата"),
            "Дата прихода в пункт назначения": saved.get("Дата прихода"),
            "Фактическая дата прихода в пункт назначения": saved.get("Фактическая дата"),
            "Комментарий": saved.get("Комментарий"),
        })

    from datetime import datetime

    # Переопределения статусов/дат для конкретных позиций
    overrides = {
        ("SR", "75SR", "Платформа"): {"Статус": "Погранпереход", "Плановая дата прихода в РФ": datetime(2026, 3, 12)},
        ("Профдисплеи", "43DCR", "Платформа"): {"Статус": "Станция", "Плановая дата прихода в РФ": datetime(2026, 3, 27)},
        ("Профдисплеи", "55DCR", "Платформа"): {"Статус": "Погранпереход", "Плановая дата прихода в РФ": datetime(2026, 3, 13)},
        ("SL", "65SL", "Панель"): {"Статус": "Готовят к отгрузке", "Плановая дата прихода в РФ": datetime(2026, 3, 27)},
        ("SL", "75SL", "Панель"): {"Статус": "Готовят к отгрузке", "Плановая дата прихода в РФ": datetime(2026, 3, 27)},
        ("SL", "86SL", "Панель"): {"Статус": "Готовят к отгрузке", "Плановая дата прихода в РФ": datetime(2026, 3, 27)},
        ("Матплата Профдисплеи", "", "Матплата"): {"Статус": "Доставлено"},
        ("Матплата SR", "", "Матплата"): {"Статус": "Доставлено"},
        ("Матплата RT", "", "Матплата"): {"Статус": "Доставлено"},
        ("RT", "65RT", "Платформа"): {"Статус": "Доставлено"},
        ("RT", "75RT", "Платформа"): {"Статус": "Доставлено"},
        ("RT", "86RT", "Платформа"): {"Статус": "Доставлено"},
        ("RT", "98RT", "Платформа"): {"Статус": "Доставлено"},
    }
    for r in log_rows:
        key = (r["Проект"], r.get("Подпроект") or "", r.get("Тип (Платформа/Матплата)") or "")
        if key in overrides:
            if key == ("Профдисплеи", "55DCR", "Платформа") and r.get("Кол-во") != 252:
                continue  # 55DCR 28 шт — отдельная строка, не переопределяем
            for k, v in overrides[key].items():
                if k in r:
                    r[k] = v

    # Доп. строка 55DCR 28 шт — Станция, 27.03 (вставить после 55DCR 252)
    idx_55dcr = next((i for i, r in enumerate(log_rows) if r.get("Проект") == "Профдисплеи" and r.get("Подпроект") == "55DCR" and r.get("Кол-во") == 252), None)
    extra_row = {
        "Проект": "Профдисплеи", "Подпроект": "55DCR", "Тип (Платформа/Матплата)": "Платформа",
        "Кол-во": 28, "Статус": "Станция", "Локация": "",
        "Плановая дата прихода в РФ": datetime(2026, 3, 27),
        "Дата прихода в пункт назначения": None, "Фактическая дата прихода в пункт назначения": None,
        "Комментарий": None,
    }
    if idx_55dcr is not None:
        log_rows.insert(idx_55dcr + 1, extra_row)
    else:
        log_rows.append(extra_row)

    for proj in ["Собственный OPS", "RR"]:
        if not any(r["Проект"] == proj for r in log_rows):
            key = (proj, None, "")
            saved = existing.get(key, {})
            log_rows.append({
                "Проект": proj, "Подпроект": None, "Тип (Платформа/Матплата)": "",
                "Кол-во": None, "Статус": saved.get("Статус") or "", "Локация": saved.get("Локация") or "",
                "Плановая дата прихода в РФ": saved.get("Плановая дата"),
                "Дата прихода в пункт назначения": saved.get("Дата прихода"),
                "Фактическая дата прихода в пункт назначения": saved.get("Фактическая дата"),
                "Комментарий": saved.get("Комментарий"),
            })

    headers = ["Проект", "Подпроект", "Тип (Платформа/Матплата)", "Кол-во", "Статус", "Локация",
               "Плановая дата прихода в РФ", "Дата прихода в пункт назначения",
               "Фактическая дата прихода в пункт назначения", "Комментарий"]

    for row in range(ws.max_row, 0, -1):
        ws.delete_rows(row)
    for c, h in enumerate(headers, 1):
        ws.cell(1, c, h)
    for i, r in enumerate(log_rows):
        for c, col in enumerate(headers, 1):
            ws.cell(i + 2, c, r.get(col))

    wb.save(EXCEL_FILE)
    print(f"Логистика синхронизирована: {len(log_rows)} строк")


if __name__ == "__main__":
    sync_logistics()
