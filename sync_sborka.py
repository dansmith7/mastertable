#!/usr/bin/env python3
"""Синхронизация Сборки: подпроекты и стоимость сборки."""

import pandas as pd
from openpyxl import load_workbook
from pathlib import Path
from datetime import datetime

EXCEL_FILE = Path(__file__).parent / "Мастер_таблица_Производство_v3 (3).xlsx"

# Дата сборки Профдисплеи — февраль 2026
PROFDISPLEI_DATE = datetime(2026, 2, 15)

# Стоимость сборки по подпроекту (руб)
SBORKA_COST = {
    ("Профдисплеи", None): 1420,   # Профдисплеи общая
    ("Профдисплеи", "43DCR"): 720,
    ("Профдисплеи", "55DCR"): 1420,
    ("Профдисплеи", "65DCR"): None,  # пока не указывать
}

# Факт сборки по подпроекту (собрали)
SBORKA_FACT = {
    ("Профдисплеи", "43DCR"): 23,
    ("Профдисплеи", "55DCR"): 118,
    ("Профдисплеи", "65DCR"): None,  # явно пусто
    ("RT", "65RT"): 1,
    ("RT", "75RT"): 140,
    ("RT", "86RT"): 13,
    ("RT", "98RT"): 0,
}


def sync_sborka():
    prod = pd.read_excel(EXCEL_FILE, sheet_name="Производство в Китае")
    wb = load_workbook(EXCEL_FILE)
    ws = wb["Сборка"]

    # Кол-во (план) = Произведено факт из Производства в Китае (только Платформа)
    prod_fact = {}  # (Проект, Подпроект) -> Произведено факт
    for _, r in prod.iterrows():
        comp = str(r.get("Компонент") or "").strip()
        if "Платформа" not in comp:
            continue
        proj = r.get("Проект")
        if pd.isna(proj) or not str(proj).strip():
            continue
        proj = str(proj).strip()
        sub = r.get("Подпроект")
        sub_val = sub if pd.notna(sub) and str(sub).strip() else None
        qty = r.get("Произведено факт")
        if pd.notna(qty) and isinstance(qty, (int, float)) and qty > 0:
            key = (proj, sub_val)
            prod_fact[key] = prod_fact.get(key, 0) + int(qty)

    # Для проектов без подпроекта — сумма по всем подпроектам
    def get_plan(proj, sub):
        if sub:
            return prod_fact.get((proj, sub))
        vals = [v for (p, s), v in prod_fact.items() if p == proj]
        return sum(vals) if vals else None

    # Сохраняем существующие данные по ключу (Проект, Подпроект)
    existing = {}
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    col_idx = {h: i + 1 for i, h in enumerate(headers)}

    row_order = []
    for row in range(2, ws.max_row + 1):
        key = (ws.cell(row, 1).value, ws.cell(row, 2).value)
        row_order.append(key)
        row_data = {}
        for h, c in col_idx.items():
            row_data[h] = ws.cell(row, c).value
        existing[key] = row_data

    # Добавляем столбец Стоимость сборки, если нет
    if "Стоимость сборки" not in headers:
        new_col = len(headers) + 1
        ws.cell(1, new_col, "Стоимость сборки")
        col_idx["Стоимость сборки"] = new_col
        headers.append("Стоимость сборки")

    # Подпроекты из Production по проекту
    def get_subprojects(proj_name):
        subs = []
        for _, r in prod.iterrows():
            if r.get("Проект") == proj_name:
                sub = r.get("Подпроект")
                if pd.notna(sub) and str(sub).strip():
                    subs.append(str(sub).strip())
        return list(dict.fromkeys(subs))

    prof_subprojects = get_subprojects("Профдисплеи")
    rt_subprojects = get_subprojects("RT")

    sborka_rows = []
    seen_projects = set()

    for key in row_order:
        proj, sub = key
        if pd.isna(proj) or not str(proj).strip():
            continue
        proj = str(proj).strip()
        key = (proj, sub)

        if proj == "Профдисплеи" and prof_subprojects:
            if proj not in seen_projects:
                seen_projects.add(proj)
                saved = existing.get(key, {}) or existing.get(("Профдисплеи", None), {})
                for sp in prof_subprojects:
                    cost = SBORKA_COST[("Профдисплеи", sp)] if ("Профдисплеи", sp) in SBORKA_COST else SBORKA_COST.get(("Профдисплеи", None), 720)
                    fact = SBORKA_FACT.get(("Профдисплеи", sp)) if ("Профдисплеи", sp) in SBORKA_FACT else saved.get("Кол-во (факт)")
                    p = get_plan("Профдисплеи", sp)
                    plan = p if p is not None else saved.get("Кол-во (план)")
                    sborka_rows.append({
                        "Проект": "Профдисплеи",
                        "Подпроект": sp,
                        "Дата сборки": PROFDISPLEI_DATE,
                        "Кол-во (план)": plan,
                        "Кол-во (факт)": fact,
                        "Стоимость сборки": cost,
                    })
        elif proj == "Профдисплеи":
            saved = existing.get(key, {})
            p = get_plan("Профдисплеи", None)
            plan = p if p is not None else saved.get("Кол-во (план)")
            sborka_rows.append({
                "Проект": "Профдисплеи",
                "Подпроект": None,
                "Дата сборки": PROFDISPLEI_DATE,
                "Кол-во (план)": plan,
                "Кол-во (факт)": saved.get("Кол-во (факт)"),
                "Стоимость сборки": SBORKA_COST.get(("Профдисплеи", None), 1420),
            })
        elif proj == "RT" and rt_subprojects:
            if proj not in seen_projects:
                seen_projects.add(proj)
                saved = existing.get(key, {}) or existing.get(("RT", None), {})
                for sp in rt_subprojects:
                    fact = SBORKA_FACT.get(("RT", sp)) if ("RT", sp) in SBORKA_FACT else None
                    p = get_plan("RT", sp)
                    plan = p if p is not None else saved.get("Кол-во (план)")
                    sborka_rows.append({
                        "Проект": "RT",
                        "Подпроект": sp,
                        "Дата сборки": saved.get("Дата сборки"),
                        "Кол-во (план)": plan,
                        "Кол-во (факт)": fact,
                        "Стоимость сборки": None,
                    })
        else:
            saved = existing.get(key, {})
            cost = SBORKA_COST.get((proj, sub)) if sub else None
            sub_val = sub if pd.notna(sub) and str(sub).strip() else None
            p = get_plan(proj, sub_val)
            plan = p if p is not None else saved.get("Кол-во (план)")
            # SR — пока ничего не собрано
            fact = 0 if proj == "SR" else saved.get("Кол-во (факт)")
            sborka_rows.append({
                "Проект": proj,
                "Подпроект": sub_val,
                "Дата сборки": saved.get("Дата сборки"),
                "Кол-во (план)": plan,
                "Кол-во (факт)": fact,
                "Стоимость сборки": cost,
            })

    out_headers = ["Проект", "Подпроект", "Дата сборки", "Кол-во (план)", "Кол-во (факт)", "Стоимость сборки"]

    for row in range(ws.max_row, 0, -1):
        ws.delete_rows(row)
    for c, h in enumerate(out_headers, 1):
        ws.cell(1, c, h)
    for i, r in enumerate(sborka_rows):
        for c, h in enumerate(out_headers, 1):
            ws.cell(i + 2, c, r.get(h))

    wb.save(EXCEL_FILE)
    print(f"Сборка синхронизирована: {len(sborka_rows)} строк")


if __name__ == "__main__":
    sync_sborka()
