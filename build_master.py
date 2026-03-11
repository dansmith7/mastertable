#!/usr/bin/env python3
"""
Читает Excel с листами: Производство в Китае, Закупка в РФ, Логистика в РФ,
Пайка, Сборка, Поступление на склад, Оплаты — и формирует два листа:
  MASTER_Overview — сводная по проектам и месяцам
  Dashboard — дашборд для гендиректора
Исходные листы не изменяются.
"""

import os
from datetime import datetime, date, timedelta

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_CANDIDATES = [
    "Мастер-таблица_парсинг.xlsx",
    "Мастер таблица_парсинг.xlsx",
]

SHEETS = {
    "production": ["Производство в Китае", "Закупка в Китае", "Производство"],
    "zakup": ["Закупка в РФ", "Закупка РФ"],
    "logistics": ["Логистика в РФ", "Логистика РФ", "Логистика"],
    "paika": ["Пайка"],
    "sborka": ["Сборка"],
    "sklad": ["Поступление на склад", "Склад", "Поступления"],
    "oplaty": ["Оплаты", "Оплата"],
}


def find_excel():
    for name in EXCEL_CANDIDATES:
        path = os.path.join(BASE_DIR, name)
        if os.path.isfile(path):
            return path
    raise FileNotFoundError(
        "Не найден Excel. Ожидался один из: " + ", ".join(EXCEL_CANDIDATES)
    )


def month_from_value(val):
    """Из даты возвращает YYYY-MM. Поддержка: datetime, Excel-номер, YYYY-MM-DD, DD.MM.YYYY, DD/MM/YYYY."""
    if val is None or val == "":
        return None
    if isinstance(val, (datetime, date)):
        return val.strftime("%Y-%m")
    if isinstance(val, (int, float)):
        try:
            d = datetime(1899, 12, 30) + timedelta(days=int(float(val)))
            return d.strftime("%Y-%m")
        except (OverflowError, ValueError):
            return None
    s = str(val).strip()[:10]
    if len(s) >= 7 and s[4] == "-":
        return s[:7]
    if len(s) >= 10 and s[2] == "." and s[5] == ".":
        try:
            d = datetime.strptime(s[:10], "%d.%m.%Y")
            return d.strftime("%Y-%m")
        except ValueError:
            pass
    if len(s) >= 10 and s[2] == "/" and s[5] == "/":
        try:
            d = datetime.strptime(s[:10], "%d/%m/%Y")
            return d.strftime("%Y-%m")
        except ValueError:
            pass
    return None


def safe_num(val):
    if val is None or val == "":
        return 0
    try:
        return float(val)
    except (TypeError, ValueError):
        return 0


def get_val(row, *keys):
    for k in keys:
        if k in row:
            v = row[k]
            if v is not None and v != "":
                return v
        for rk in row:
            if rk and str(rk).strip() == k.strip():
                return row[rk]
    return None


def sheet_to_rows(ws):
    headers = None
    rows = []
    for row in ws.iter_rows(values_only=True):
        if all(v is None or v == "" for v in row):
            continue
        if headers is None:
            headers = [str(v).strip() if v is not None else "" for v in row]
            continue
        obj = {}
        for idx, header in enumerate(headers):
            if not header:
                continue
            value = row[idx] if idx < len(row) else None
            if isinstance(value, (datetime, date)):
                value = value.strftime("%Y-%m-%d")
            obj[header] = value
        if any(v not in (None, "") for v in obj.values()):
            rows.append(obj)
    return rows


def read_sheet(wb, aliases):
    for name in aliases:
        if name in wb.sheetnames:
            return sheet_to_rows(wb[name])
    return []


def build_master_overview(wb):
    paika = read_sheet(wb, SHEETS["paika"])
    sborka = read_sheet(wb, SHEETS["sborka"])
    sklad = read_sheet(wb, SHEETS["sklad"])
    logistics = read_sheet(wb, SHEETS["logistics"])
    oplaty = read_sheet(wb, SHEETS["oplaty"])
    production = read_sheet(wb, SHEETS["production"])
    zakup = read_sheet(wb, SHEETS["zakup"])

    projects = set()
    months = set()

    for r in paika:
        m = month_from_value(get_val(r, "Дата пайки"))
        if m:
            months.add(m)
        p = get_val(r, "Проект")
        if p:
            projects.add(str(p).strip())
    for r in sborka:
        m = month_from_value(get_val(r, "Дата сборки"))
        if m:
            months.add(m)
        p = get_val(r, "Проект")
        if p:
            projects.add(str(p).strip())
    for r in sklad:
        m = month_from_value(get_val(r, "Дата поступления"))
        if m:
            months.add(m)
        p = get_val(r, "Проект")
        if p:
            projects.add(str(p).strip())
    for r in logistics:
        m = month_from_value(get_val(r, "Плановая дата прихода в РФ")) or month_from_value(
            get_val(r, "Фактическая дата прихода в пункт назначения")
        )
        if m:
            months.add(m)
        p = get_val(r, "Проект")
        if p:
            projects.add(str(p).strip())
    for r in oplaty:
        m = month_from_value(get_val(r, "Дата платежа"))
        if m:
            months.add(m)
        p = get_val(r, "Проект")
        if p:
            projects.add(str(p).strip())
    for r in production:
        p = get_val(r, "Проект")
        if p:
            projects.add(str(p).strip())
    for r in zakup:
        p = get_val(r, "Проект")
        if p:
            projects.add(str(p).strip())

    projects = sorted(p for p in projects if p)
    months = sorted(months) if months else [datetime.now().strftime("%Y-%m")]

    # Каркас: каждая пара (проект, месяц)
    rows = []
    for proj in projects:
        for m in months:
            row = {"Проект": proj, "Месяц": m}

            # Пайка
            row["Пайка план"] = sum(
                safe_num(get_val(r, "Кол-во (план)"))
                for r in paika
                if month_from_value(get_val(r, "Дата пайки")) == m and str(get_val(r, "Проект") or "").strip() == proj
            )
            row["Пайка факт"] = sum(
                safe_num(get_val(r, "Кол-во (факт)"))
                for r in paika
                if month_from_value(get_val(r, "Дата пайки")) == m and str(get_val(r, "Проект") or "").strip() == proj
            )

            # Сборка
            row["Сборка план"] = sum(
                safe_num(get_val(r, "Кол-во (план)"))
                for r in sborka
                if month_from_value(get_val(r, "Дата сборки")) == m and str(get_val(r, "Проект") or "").strip() == proj
            )
            row["Сборка факт"] = sum(
                safe_num(get_val(r, "Кол-во (факт)"))
                for r in sborka
                if month_from_value(get_val(r, "Дата сборки")) == m and str(get_val(r, "Проект") or "").strip() == proj
            )

            # Поступление на склад
            row["Поступило план"] = sum(
                safe_num(get_val(r, "К поступлению"))
                for r in sklad
                if month_from_value(get_val(r, "Дата поступления")) == m and str(get_val(r, "Проект") or "").strip() == proj
            )
            row["Поступило факт"] = sum(
                safe_num(get_val(r, "Получено фактически"))
                for r in sklad
                if month_from_value(get_val(r, "Дата поступления")) == m and str(get_val(r, "Проект") or "").strip() == proj
            )

            # Логистика
            row["Логистика план"] = sum(
                safe_num(get_val(r, "Кол-во"))
                for r in logistics
                if month_from_value(get_val(r, "Плановая дата прихода в РФ")) == m and str(get_val(r, "Проект") or "").strip() == proj
            )
            row["Логистика факт"] = sum(
                safe_num(get_val(r, "Кол-во"))
                for r in logistics
                if month_from_value(get_val(r, "Фактическая дата прихода в пункт назначения")) == m and str(get_val(r, "Проект") or "").strip() == proj
            )

            # Оплаты
            row["Оплаты план"] = sum(
                safe_num(get_val(r, "Сумма (план)"))
                for r in oplaty
                if month_from_value(get_val(r, "Дата платежа")) == m and str(get_val(r, "Проект") or "").strip() == proj
            )
            row["Оплаты факт"] = sum(
                safe_num(get_val(r, "Сумма (факт)"))
                for r in oplaty
                if month_from_value(get_val(r, "Дата платежа")) == m and str(get_val(r, "Проект") or "").strip() == proj
            )
            row["Остаток к оплате"] = sum(
                safe_num(get_val(r, "Остаток к оплате"))
                for r in oplaty
                if month_from_value(get_val(r, "Дата платежа")) == m and str(get_val(r, "Проект") or "").strip() == proj
            )

            rows.append(row)

    return rows


def build_dashboard(master_rows):
    """Сводные KPI для гендиректора (суммы по всем проектам/месяцам)."""
    if not master_rows:
        return [
            {"Показатель": "План пайки", "Значение": 0},
            {"Показатель": "Факт пайки", "Значение": 0},
            {"Показатель": "План сборки", "Значение": 0},
            {"Показатель": "Факт сборки", "Значение": 0},
            {"Показатель": "План поступлений", "Значение": 0},
            {"Показатель": "Факт поступлений", "Значение": 0},
            {"Показатель": "План логистики", "Значение": 0},
            {"Показатель": "Факт логистики", "Значение": 0},
            {"Показатель": "Остаток к оплате", "Значение": 0},
        ]

    plan_paika = sum(r["Пайка план"] for r in master_rows)
    fact_paika = sum(r["Пайка факт"] for r in master_rows)
    plan_sborka = sum(r["Сборка план"] for r in master_rows)
    fact_sborka = sum(r["Сборка факт"] for r in master_rows)
    plan_sklad = sum(r["Поступило план"] for r in master_rows)
    fact_sklad = sum(r["Поступило факт"] for r in master_rows)
    plan_log = sum(r["Логистика план"] for r in master_rows)
    fact_log = sum(r["Логистика факт"] for r in master_rows)
    balance = sum(r["Остаток к оплате"] for r in master_rows)

    return [
        {"Показатель": "План пайки", "Значение": plan_paika},
        {"Показатель": "Факт пайки", "Значение": fact_paika},
        {"Показатель": "План сборки", "Значение": plan_sborka},
        {"Показатель": "Факт сборки", "Значение": fact_sborka},
        {"Показатель": "План поступлений", "Значение": plan_sklad},
        {"Показатель": "Факт поступлений", "Значение": fact_sklad},
        {"Показатель": "План логистики", "Значение": plan_log},
        {"Показатель": "Факт логистики", "Значение": fact_log},
        {"Показатель": "Остаток к оплате", "Значение": balance},
    ]


def main():
    """Проверка: считает данные из Excel в памяти, не записывает в файл."""
    from openpyxl import load_workbook

    excel_path = find_excel()
    wb = load_workbook(excel_path, data_only=True)

    master_rows = build_master_overview(wb)
    dashboard_rows = build_dashboard(master_rows)

    print("Готово. master_overview:", len(master_rows), "строк, dashboard:", len(dashboard_rows), "KPI")


if __name__ == "__main__":
    main()
