#!/usr/bin/env python3
"""Проверка загрузки дашборда. Запустите: python3 test_dashboard.py"""
import sys
import os
os.chdir(os.path.dirname(os.path.abspath(__file__)))

try:
    from server import load_wb, read_dashboard
    wb = load_wb()
    r = read_dashboard(wb)
    mo = r.get("master_overview", [])
    dk = r.get("dashboard_kpi", [])
    err = r.get("error")
    print("master_overview: %d строк" % len(mo))
    print("dashboard_kpi: %d строк" % len(dk))
    if err:
        print("Ошибка:", err)
    elif mo:
        print("OK. Пример: %s" % mo[0])
    else:
        print("Данные пусты. Проверьте Excel.")
except Exception as e:
    print("Ошибка:", e)
    sys.exit(1)
