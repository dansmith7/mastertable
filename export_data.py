#!/usr/bin/env python3
"""Экспорт данных из мастер-таблицы в JSON с исправленной логикой."""

import pandas as pd
import json
from pathlib import Path

EXCEL_FILE = Path(__file__).parent / "Мастер_таблица_Производство_v3 (3).xlsx"
OUTPUT_FILE = Path(__file__).parent / "data.json"
# Демо подпроектов для SR (65SR, 75SR, 86SR), если в Excel ещё нет столбца Подпроект
DEMO_SUBPROJECTS = True


def safe_date(val):
    """Преобразует значение в строку даты YYYY-MM."""
    if pd.isna(val):
        return None
    try:
        if hasattr(val, "strftime"):
            return val.strftime("%Y-%m")
        return str(val)[:7]
    except Exception:
        return None


def load_and_process():
    # Синхронизация Логистики из Производства
    try:
        from sync_logistics import sync_logistics
        sync_logistics()
    except Exception as e:
        print(f"Предупреждение: sync_logistics не выполнен: {e}")

    # Синхронизация Сборки (подпроекты, стоимость сборки)
    try:
        from sync_sborka import sync_sborka
        sync_sborka()
    except Exception as e:
        print(f"Предупреждение: sync_sborka не выполнен: {e}")

    # Синхронизация Поступления на склад из Сборки
    try:
        from sync_sklad import sync_sklad
        sync_sklad()
    except Exception as e:
        print(f"Предупреждение: sync_sklad не выполнен: {e}")

    # Синхронизация Оплат
    try:
        from sync_oplaty import sync_oplaty
        sync_oplaty()
    except Exception as e:
        print(f"Предупреждение: sync_oplaty не выполнен: {e}")

    # Синхронизация Пайки
    try:
        from sync_paika import sync_paika
        sync_paika()
    except Exception as e:
        print(f"Предупреждение: sync_paika не выполнен: {e}")

    # Синхронизация Закупки в РФ (подпроекты)
    try:
        from sync_zakup import sync_zakup
        sync_zakup()
    except Exception as e:
        print(f"Предупреждение: sync_zakup не выполнен: {e}")

    xl = pd.ExcelFile(EXCEL_FILE)

    # Производство в Китае
    df_prod = pd.read_excel(xl, sheet_name="Производство в Китае", header=0)
    if "Подпроект" not in df_prod.columns and "Диагональ" in df_prod.columns:
        df_prod = df_prod.rename(columns={"Диагональ": "Подпроект"})
    if "Подпроект" not in df_prod.columns:
        df_prod["Подпроект"] = None
    production = df_prod.dropna(how="all").to_dict(orient="records")

    # Демо: если у SR нет подпроектов, добавляем примеры 65SR, 75SR, 86SR
    has_subprojects = any(
        r.get("Подпроект") and str(r.get("Подпроект", "")).strip()
        for r in production
    )
    if DEMO_SUBPROJECTS and not has_subprojects:
        demo_rows = []
        for r in production:
            if r.get("Проект") == "SR":
                for sub, pct in [("65SR", 0.35), ("75SR", 0.40), ("86SR", 0.25)]:
                    nr = r.copy()
                    nr["Подпроект"] = sub
                    for col in ["Произведено план", "Произведено факт"]:
                        if col in nr and pd.notna(nr[col]):
                            nr[col] = int(nr[col] * pct)
                    demo_rows.append(nr)
            else:
                demo_rows.append(r)
        production = demo_rows

    # Закупка в РФ
    df_zakup = pd.read_excel(xl, sheet_name="Закупка в РФ", header=0)
    if "Подпроект" not in df_zakup.columns and "Диагональ" in df_zakup.columns:
        df_zakup = df_zakup.rename(columns={"Диагональ": "Подпроект"})
    zakup = df_zakup.dropna(how="all").to_dict(orient="records")

    # Логистика в РФ
    df_log = pd.read_excel(xl, sheet_name="Логистика в РФ", header=0)
    df_log["Проект"] = df_log["Проект"].ffill()
    if "Подпроект" not in df_log.columns and "Диагональ" in df_log.columns:
        df_log = df_log.rename(columns={"Диагональ": "Подпроект"})
    df_log["Месяц"] = df_log["Плановая дата прихода в РФ"].apply(safe_date)
    logistics = df_log.dropna(how="all").to_dict(orient="records")

    # Пайка
    df_paika = pd.read_excel(xl, sheet_name="Пайка", header=0)
    if "Подпроект" not in df_paika.columns and "Диагональ" in df_paika.columns:
        df_paika = df_paika.rename(columns={"Диагональ": "Подпроект"})
    df_paika["Месяц"] = df_paika["Дата пайки"].apply(safe_date)
    paika = df_paika.dropna(how="all").to_dict(orient="records")

    # Сборка
    df_sborka = pd.read_excel(xl, sheet_name="Сборка", header=0)
    if "Подпроект" not in df_sborka.columns and "Диагональ" in df_sborka.columns:
        df_sborka = df_sborka.rename(columns={"Диагональ": "Подпроект"})
    df_sborka["Месяц"] = df_sborka["Дата сборки"].apply(safe_date)
    sborka = df_sborka.dropna(how="all").to_dict(orient="records")

    # Поступление на склад (Проект, Подпроект, Дата поступления, К поступлению, Получено фактически)
    df_sklad = pd.read_excel(xl, sheet_name="Поступление на склад", header=0)
    if "Подпроект" not in df_sklad.columns and "Диагональ" in df_sklad.columns:
        df_sklad = df_sklad.rename(columns={"Диагональ": "Подпроект"})
    if "Дата поступления" in df_sklad.columns:
        df_sklad["Месяц готовности"] = df_sklad["Дата поступления"].apply(safe_date)
        df_sklad["Месяц отгрузки"] = df_sklad["Дата поступления"].apply(safe_date)
        if "Получено фактически" in df_sklad.columns:
            df_sklad["Готово (шт)"] = df_sklad["Получено фактически"]
        if "К поступлению" in df_sklad.columns:
            df_sklad["К отгрузке (шт)"] = df_sklad["К поступлению"]
    else:
        df_sklad["Месяц готовности"] = df_sklad.get("Дата готовности", pd.Series()).apply(safe_date)
        df_sklad["Месяц отгрузки"] = df_sklad.get("Дата отгрузки", pd.Series()).apply(safe_date)
    sklad = df_sklad.dropna(how="all").to_dict(orient="records")

    # Оплаты
    df_oplaty = pd.read_excel(xl, sheet_name="Оплаты", header=0)
    oplaty = df_oplaty.dropna(how="all").to_dict(orient="records")

    # Дашборд — вычисляем по проектам и месяцам
    months = [f"2026-{m:02d}" for m in range(1, 13)]
    all_projects = set()
    for df in [df_prod, df_paika, df_sborka, df_log]:
        if "Проект" in df.columns:
            all_projects.update(df["Проект"].dropna().astype(str).str.strip().unique())
    projects = sorted(p for p in all_projects if p and p not in ("nan", "None"))

    def sum_by_project_month(data, project_col, month_col, value_col):
        result = {}
        for row in data:
            p = row.get(project_col)
            if not p or pd.isna(p):
                continue
            m = row.get(month_col)
            if not m or m not in months:
                continue
            val = row.get(value_col)
            if pd.notna(val) and isinstance(val, (int, float)):
                key = (str(p).strip(), m)
                result[key] = result.get(key, 0) + val
        return result

    def sum_by_month(data, month_col, value_col):
        result = {}
        for row in data:
            m = row.get(month_col)
            if m and m in months:
                val = row.get(value_col)
                if pd.notna(val) and isinstance(val, (int, float)):
                    result[m] = result.get(m, 0) + val
        return result

    paika_plan = sum_by_project_month(paika, "Проект", "Месяц", "Кол-во (план)")
    paika_fact = sum_by_project_month(paika, "Проект", "Месяц", "Кол-во (факт)")
    sborka_plan = sum_by_project_month(sborka, "Проект", "Месяц", "Кол-во (план)")
    sborka_fact = sum_by_project_month(sborka, "Проект", "Месяц", "Кол-во (факт)")
    gotovo_plan = sum_by_project_month(sklad, "Проект", "Месяц готовности", "К отгрузке (шт)")  # К поступлению
    gotovo_fact = sum_by_project_month(sklad, "Проект", "Месяц готовности", "Готово (шт)")  # Получено фактически
    k_otgruzke = sum_by_project_month(sklad, "Проект", "Месяц отгрузки", "К отгрузке (шт)")

    # Логистика: по проекту и месяцу
    log_total = {}
    log_delivered = {}
    for row in logistics:
        p = row.get("Проект")
        if pd.isna(p):
            continue
        m = row.get("Месяц")
        if not m or m not in months:
            continue
        qty = row.get("Кол-во")
        if pd.isna(qty) or not isinstance(qty, (int, float)):
            continue
        key = (str(p).strip() if p else "Unknown", m)
        log_total[key] = log_total.get(key, 0) + qty
        if row.get("Статус") == "Доставлено":
            log_delivered[key] = log_delivered.get(key, 0) + qty

    log_undelivered = {}
    for p in projects:
        for m in months:
            k = (p, m)
            log_undelivered[k] = log_total.get(k, 0) - log_delivered.get(k, 0)

    dashboard_by_project = []
    for p in projects:
        for m in months:
            dashboard_by_project.append({
                "Проект": p,
                "Месяц": m,
                "Пайка план": paika_plan.get((p, m), 0),
                "Пайка факт": paika_fact.get((p, m), 0),
                "Сборка план": sborka_plan.get((p, m), 0),
                "Сборка факт": sborka_fact.get((p, m), 0),
                "Готово план": gotovo_plan.get((p, m), 0),
                "Готово факт": gotovo_fact.get((p, m), 0),
                "К отгрузке": k_otgruzke.get((p, m), 0),
                "Логистика остаток": log_undelivered.get((p, m), 0),
            })

    # Сводка без разбивки по проектам (для обратной совместимости)
    paika_plan_all = sum_by_month(paika, "Месяц", "Кол-во (план)")
    paika_fact_all = sum_by_month(paika, "Месяц", "Кол-во (факт)")
    sborka_plan_all = sum_by_month(sborka, "Месяц", "Кол-во (план)")
    sborka_fact_all = sum_by_month(sborka, "Месяц", "Кол-во (факт)")
    gotovo_plan_all = sum_by_month(sklad, "Месяц готовности", "К отгрузке (шт)")
    gotovo_fact_all = sum_by_month(sklad, "Месяц готовности", "Готово (шт)")
    k_otgruzke_all = sum_by_month(sklad, "Месяц отгрузки", "К отгрузке (шт)")
    log_total_all = {}
    log_delivered_all = {}
    for row in logistics:
        m = row.get("Месяц")
        if not m or m not in months:
            continue
        qty = row.get("Кол-во")
        if pd.isna(qty) or not isinstance(qty, (int, float)):
            continue
        log_total_all[m] = log_total_all.get(m, 0) + qty
        if row.get("Статус") == "Доставлено":
            log_delivered_all[m] = log_delivered_all.get(m, 0) + qty
    log_undelivered_all = {m: log_total_all.get(m, 0) - log_delivered_all.get(m, 0) for m in months}

    dashboard = []
    for m in months:
        dashboard.append(
            {
                "Месяц": m,
                "Пайка план": paika_plan_all.get(m, 0),
                "Пайка факт": paika_fact_all.get(m, 0),
                "Сборка план": sborka_plan_all.get(m, 0),
                "Сборка факт": sborka_fact_all.get(m, 0),
                "Готово план": gotovo_plan_all.get(m, 0),
                "Готово факт": gotovo_fact_all.get(m, 0),
                "К отгрузке": k_otgruzke_all.get(m, 0),
                "Логистика остаток": log_undelivered_all.get(m, 0),
            }
        )

    # Конвертируем в JSON-совместимый формат
    def to_json_serializable(obj):
        if isinstance(obj, dict):
            return {k: to_json_serializable(v) for k, v in obj.items()}
        if isinstance(obj, list):
            return [to_json_serializable(v) for v in obj]
        if pd.isna(obj):
            return None
        if hasattr(obj, "isoformat"):
            return obj.isoformat()[:10]
        return obj

    data = {
        "dashboard": to_json_serializable(dashboard),
        "dashboard_by_project": to_json_serializable(dashboard_by_project),
        "production": to_json_serializable(production),
        "zakup": to_json_serializable(zakup),
        "logistics": to_json_serializable(logistics),
        "paika": to_json_serializable(paika),
        "sborka": to_json_serializable(sborka),
        "sklad": to_json_serializable(sklad),
        "oplaty": to_json_serializable(oplaty),
    }

    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    print(f"Данные экспортированы в {OUTPUT_FILE}")
    return data


if __name__ == "__main__":
    load_and_process()
