import json
import os
import threading
import webbrowser
from datetime import date, datetime, timedelta
from http.server import SimpleHTTPRequestHandler, HTTPServer
from urllib.parse import urlparse


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_NAME_CANDIDATES = [
    "Мастер-таблица_парсинг.xlsx",
    "Мастер таблица_парсинг.xlsx",
]

GOOGLE_SHEETS_ID = os.environ.get("GOOGLE_SHEETS_ID", "1uJ8UO-ayt-magbjpnrCEI_DDTdoW68zR")


def find_excel_file() -> str:
    for name in EXCEL_NAME_CANDIDATES:
        path = os.path.join(BASE_DIR, name)
        if os.path.isfile(path):
            return path
    raise FileNotFoundError(
        "Не найден файл Excel с данными. "
        f"Ожидался один из: {', '.join(EXCEL_NAME_CANDIDATES)}"
    )


def load_wb():
    """Загружает данные: сначала Google Sheets (если доступен), иначе Excel."""
    if GOOGLE_SHEETS_ID:
        try:
            import sys
            if BASE_DIR not in sys.path:
                sys.path.insert(0, BASE_DIR)
            from google_sheets import load_google_sheets
            wb = load_google_sheets()
            if wb.sheetnames:
                return wb
        except Exception as e:
            pass  # тихо переходим к Excel
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise FileNotFoundError(
            "Не установлен openpyxl. В терминале выполните: pip install openpyxl"
        )
    excel_path = find_excel_file()
    return load_workbook(excel_path, data_only=True)


def _cell_to_json(value):
    """Преобразует ячейку в тип, пригодный для JSON (даты — в строки)."""
    if value is None:
        return None
    if isinstance(value, (datetime, date)):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return value
    return value


def sheet_to_rows(ws):
    """
    Преобразует лист в список словарей.
    Первая непустая строка считается заголовком.
    Даты приводятся к строкам для JSON.
    """
    headers = None
    rows = []
    for row in ws.iter_rows(values_only=True):
        # пропускаем полностью пустые строки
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
            obj[header] = _cell_to_json(value)
        # пропускаем полностью пустые объекты
        if any(v not in (None, "") for v in obj.values()):
            rows.append(obj)
    return rows


def read_sheet_any(wb, possible_names):
    for name in possible_names:
        if name in wb.sheetnames:
            return sheet_to_rows(wb[name])
    return []


def _month_from_value(val):
    """Из даты (datetime, строка YYYY-MM-DD, DD.MM.YYYY или Excel серийный номер) возвращает YYYY-MM."""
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
        return s[:7]  # YYYY-MM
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


def _safe_num(val):
    if val is None or val == "":
        return 0
    try:
        return int(float(val))
    except (TypeError, ValueError):
        return 0


def _get_val(row, *keys):
    """Берёт значение из row по первому найденному ключу (с учётом пробелов)."""
    for k in keys:
        if k in row:
            v = row[k]
            if v is not None and v != "":
                return v
        for rk in row:
            if rk and str(rk).strip() == k.strip():
                return row[rk]
    return None


def build_dashboard_from_sheets(wb):
    """
    Дашборд считается только на сервере из первичных листов Excel.
    Excel — только хранилище данных, без формул и расчётов.
    """
    paika = read_sheet_any(wb, ["Пайка"])
    sborka = read_sheet_any(wb, ["Сборка"])
    sklad = read_sheet_any(wb, ["Поступление на склад", "Склад", "Поступления"])
    logistics = read_sheet_any(wb, ["Логистика в РФ", "Логистика РФ", "Логистика"])
    oplaty = read_sheet_any(wb, ["Оплаты", "Оплата"])

    def month_paika(r):
        return _month_from_value(_get_val(r, "Дата пайки"))
    def month_sborka(r):
        return _month_from_value(_get_val(r, "Дата сборки"))
    def month_sklad(r):
        return _month_from_value(_get_val(r, "Дата поступления"))
    def month_logistics(r):
        return _month_from_value(_get_val(r, "Плановая дата прихода в РФ")) or _month_from_value(_get_val(r, "Фактическая дата прихода в пункт назначения"))

    def month_oplaty(r):
        return _month_from_value(_get_val(r, "Дата платежа"))

    months_set = set()
    for r in paika:
        m = month_paika(r)
        if m:
            months_set.add(m)
    for r in sborka:
        m = month_sborka(r)
        if m:
            months_set.add(m)
    for r in sklad:
        m = month_sklad(r)
        if m:
            months_set.add(m)
    for r in logistics:
        m = month_logistics(r)
        if m:
            months_set.add(m)
    for r in oplaty:
        m = month_oplaty(r)
        if m:
            months_set.add(m)

    months = sorted(months_set) if months_set else [datetime.now().strftime("%Y-%m")]

    # Сводка по месяцам: по месяцу из даты — что пайкали/собирали/поступило в этом месяце
    dashboard = []
    for m in months:
        paika_plan = sum(_safe_num(_get_val(r, "Кол-во (план)")) for r in paika if month_paika(r) == m)
        paika_fact = sum(_safe_num(_get_val(r, "Кол-во (факт)")) for r in paika if month_paika(r) == m)
        sborka_plan = sum(_safe_num(_get_val(r, "Кол-во (план)")) for r in sborka if month_sborka(r) == m)
        sborka_fact = sum(_safe_num(_get_val(r, "Кол-во (факт)")) for r in sborka if month_sborka(r) == m)
        sklad_plan = sum(_safe_num(_get_val(r, "К поступлению")) for r in sklad if month_sklad(r) == m)
        sklad_fact = sum(_safe_num(_get_val(r, "Получено фактически")) for r in sklad if month_sklad(r) == m)
        zabrat_plan = sum(_safe_num(_get_val(r, "Кол-во")) for r in logistics if _month_from_value(_get_val(r, "Плановая дата прихода в РФ")) == m)
        zabrat_fact = sum(_safe_num(_get_val(r, "Кол-во")) for r in logistics if _month_from_value(_get_val(r, "Фактическая дата прихода в пункт назначения")) == m)
        dashboard.append({
            "Месяц": m,
            "Пайка план": paika_plan,
            "Пайка факт": paika_fact,
            "Сборка план": sborka_plan,
            "Сборка факт": sborka_fact,
            "Поступило план": sklad_plan,
            "Готово план": sklad_plan,
            "Поступило факт": sklad_fact,
            "Готово факт": sklad_fact,
            "Забрать план": zabrat_plan,
            "Логистика план": zabrat_plan,
            "Забрать факт": zabrat_fact,
            "Логистика остаток": zabrat_fact,
        })

    # По проектам — разбивка по (месяц, проект)
    by_project = []
    for m in months:
        projects_in_month = set()
        for r in paika:
            if month_paika(r) == m and _get_val(r, "Проект"):
                projects_in_month.add(str(_get_val(r, "Проект")).strip())
        for r in sborka:
            if month_sborka(r) == m and _get_val(r, "Проект"):
                projects_in_month.add(str(_get_val(r, "Проект")).strip())
        for r in sklad:
            if month_sklad(r) == m and _get_val(r, "Проект"):
                projects_in_month.add(str(_get_val(r, "Проект")).strip())
        for r in logistics:
            if (_month_from_value(_get_val(r, "Плановая дата прихода в РФ")) == m or
                    _month_from_value(_get_val(r, "Фактическая дата прихода в пункт назначения")) == m) and _get_val(r, "Проект"):
                projects_in_month.add(str(_get_val(r, "Проект")).strip())
        for r in oplaty:
            if month_oplaty(r) == m and _get_val(r, "Проект"):
                projects_in_month.add(str(_get_val(r, "Проект")).strip())
        for proj in sorted(projects_in_month):
            paika_plan = sum(_safe_num(_get_val(r, "Кол-во (план)")) for r in paika if month_paika(r) == m and str(_get_val(r, "Проект") or "").strip() == proj)
            paika_fact = sum(_safe_num(_get_val(r, "Кол-во (факт)")) for r in paika if month_paika(r) == m and str(_get_val(r, "Проект") or "").strip() == proj)
            sborka_plan = sum(_safe_num(_get_val(r, "Кол-во (план)")) for r in sborka if month_sborka(r) == m and str(_get_val(r, "Проект") or "").strip() == proj)
            sborka_fact = sum(_safe_num(_get_val(r, "Кол-во (факт)")) for r in sborka if month_sborka(r) == m and str(_get_val(r, "Проект") or "").strip() == proj)
            sklad_plan = sum(_safe_num(_get_val(r, "К поступлению")) for r in sklad if month_sklad(r) == m and str(_get_val(r, "Проект") or "").strip() == proj)
            sklad_fact = sum(_safe_num(_get_val(r, "Получено фактически")) for r in sklad if month_sklad(r) == m and str(_get_val(r, "Проект") or "").strip() == proj)
            zabrat_plan = sum(_safe_num(_get_val(r, "Кол-во")) for r in logistics if _month_from_value(_get_val(r, "Плановая дата прихода в РФ")) == m and str(_get_val(r, "Проект") or "").strip() == proj)
            zabrat_fact = sum(_safe_num(_get_val(r, "Кол-во")) for r in logistics if _month_from_value(_get_val(r, "Фактическая дата прихода в пункт назначения")) == m and str(_get_val(r, "Проект") or "").strip() == proj)
            oplaty_plan = sum(_safe_num(_get_val(r, "Сумма (план)")) for r in oplaty if month_oplaty(r) == m and str(_get_val(r, "Проект") or "").strip() == proj)
            oplaty_fact = sum(_safe_num(_get_val(r, "Сумма (факт)")) for r in oplaty if month_oplaty(r) == m and str(_get_val(r, "Проект") or "").strip() == proj)
            ostatok = sum(_safe_num(_get_val(r, "Остаток к оплате")) for r in oplaty if month_oplaty(r) == m and str(_get_val(r, "Проект") or "").strip() == proj)
            by_project.append({
                "Месяц": m,
                "Проект": proj,
                "Пайка план": paika_plan,
                "Пайка факт": paika_fact,
                "Сборка план": sborka_plan,
                "Сборка факт": sborka_fact,
                "Поступило план": sklad_plan,
                "Готово план": sklad_plan,
                "Поступило факт": sklad_fact,
                "Готово факт": sklad_fact,
                "Забрать план": zabrat_plan,
                "Логистика план": zabrat_plan,
                "Забрать факт": zabrat_fact,
                "Логистика факт": zabrat_fact,
                "Логистика остаток": zabrat_fact,
                "Оплаты план": oplaty_plan,
                "Оплаты факт": oplaty_fact,
                "Остаток к оплате": ostatok,
            })

    # master_overview — формат для фронтенда (Проект, Месяц, ...)
    master_overview = [
        {"Проект": r["Проект"], "Месяц": r["Месяц"], "Пайка план": r["Пайка план"], "Пайка факт": r["Пайка факт"],
         "Сборка план": r["Сборка план"], "Сборка факт": r["Сборка факт"], "Поступило план": r["Поступило план"],
         "Поступило факт": r["Поступило факт"], "Логистика план": r["Логистика план"], "Логистика факт": r["Логистика факт"],
         "Оплаты план": r.get("Оплаты план", 0), "Оплаты факт": r.get("Оплаты факт", 0),
         "Остаток к оплате": r.get("Остаток к оплате", 0)}
        for r in by_project
    ]
    # Fallback: если по проектам пусто, но есть сводка по месяцам — используем её
    if not master_overview and dashboard:
        master_overview = [
            {"Проект": "Все", "Месяц": r["Месяц"], "Пайка план": r["Пайка план"], "Пайка факт": r["Пайка факт"],
             "Сборка план": r["Сборка план"], "Сборка факт": r["Сборка факт"], "Поступило план": r["Поступило план"],
             "Поступило факт": r["Поступило факт"], "Логистика план": r["Логистика план"], "Логистика факт": r.get("Логистика остаток", 0),
             "Оплаты план": 0, "Оплаты факт": 0, "Остаток к оплате": 0}
            for r in dashboard
        ]

    # dashboard_kpi — сводные KPI
    plan_paika = sum(r["Пайка план"] for r in dashboard)
    fact_paika = sum(r["Пайка факт"] for r in dashboard)
    plan_sborka = sum(r["Сборка план"] for r in dashboard)
    fact_sborka = sum(r["Сборка факт"] for r in dashboard)
    plan_sklad = sum(r["Поступило план"] for r in dashboard)
    fact_sklad = sum(r["Поступило факт"] for r in dashboard)
    plan_log = sum(r["Логистика план"] for r in dashboard)
    fact_log = sum(r["Логистика остаток"] for r in dashboard)
    balance = sum(r.get("Остаток к оплате", 0) for r in by_project)
    dashboard_kpi = [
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

    return {"dashboard": dashboard, "dashboard_by_project": by_project, "master_overview": master_overview, "dashboard_kpi": dashboard_kpi}


def _parse_num(val):
    """Парсит число, поддерживает запятую как десятичный разделитель."""
    if val is None or val == "":
        return 0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(" ", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0


def read_dashboard(wb):
    """
    Дашборд: если есть лист MASTER_Overview — используем его, иначе считаем из первичных листов.
    """
    master_from_sheet = []
    if "MASTER_Overview" in getattr(wb, "sheetnames", []):
        rows = sheet_to_rows(wb["MASTER_Overview"])
        num_keys = {"Пайка план", "Пайка факт", "Сборка план", "Сборка факт", "Поступило план", "Поступило факт",
                    "Логистика план", "Логистика факт", "Оплаты план", "Оплаты факт", "Остаток к оплате"}
        for r in rows:
            if isinstance(r, dict) and ("Проект" in r or "Месяц" in r):
                proj = str(r.get("Проект", "") or "").strip()
                month = str(r.get("Месяц", "") or "").strip()
                if not proj and not month:
                    continue
                row = {"Проект": proj, "Месяц": month}
                for k in num_keys:
                    row[k] = _parse_num(r.get(k, 0))
                master_from_sheet.append(row)
    if master_from_sheet:
        by_month = {}
        for r in master_from_sheet:
            m = r.get("Месяц") or ""
            if m not in by_month:
                by_month[m] = {"Месяц": m, "Пайка план": 0, "Пайка факт": 0, "Сборка план": 0, "Сборка факт": 0,
                               "Поступило план": 0, "Поступило факт": 0, "Логистика план": 0, "Логистика остаток": 0}
            for k, v in r.items():
                if k in ("Проект", "Месяц"):
                    continue
                if k == "Логистика факт":
                    by_month[m]["Логистика остаток"] += v
                elif k in by_month[m]:
                    by_month[m][k] += v
        dashboard = sorted(by_month.values(), key=lambda x: x["Месяц"])
        dashboard_kpi = [
            {"Показатель": "План пайки", "Значение": sum(r.get("Пайка план", 0) for r in master_from_sheet)},
            {"Показатель": "Факт пайки", "Значение": sum(r.get("Пайка факт", 0) for r in master_from_sheet)},
            {"Показатель": "План сборки", "Значение": sum(r.get("Сборка план", 0) for r in master_from_sheet)},
            {"Показатель": "Факт сборки", "Значение": sum(r.get("Сборка факт", 0) for r in master_from_sheet)},
            {"Показатель": "План поступлений", "Значение": sum(r.get("Поступило план", 0) for r in master_from_sheet)},
            {"Показатель": "Факт поступлений", "Значение": sum(r.get("Поступило факт", 0) for r in master_from_sheet)},
            {"Показатель": "План логистики", "Значение": sum(r.get("Логистика план", 0) for r in master_from_sheet)},
            {"Показатель": "Факт логистики", "Значение": sum(r.get("Логистика факт", 0) for r in master_from_sheet)},
            {"Показатель": "Остаток к оплате", "Значение": sum(r.get("Остаток к оплате", 0) for r in master_from_sheet)},
        ]
        return {
            "dashboard_kpi": dashboard_kpi,
            "master_overview": master_from_sheet,
            "dashboard": dashboard,
            "dashboard_by_project": master_from_sheet,
        }
    result = build_dashboard_from_sheets(wb)
    return {
        "dashboard_kpi": result["dashboard_kpi"],
        "master_overview": result["master_overview"],
        "dashboard": result["dashboard"],
        "dashboard_by_project": result["dashboard_by_project"],
    }


def build_api_payload(path: str):
    """
    Возвращает данные для конкретного API-эндпоинта.
    """
    wb = load_wb()

    if path == "/api/dashboard":
        return read_dashboard(wb)

    if path == "/api/production":
        # Производство в Китае / Закупка в Китае
        return read_sheet_any(
            wb,
            ["Производство в Китае", "Закупка в Китае", "Производство"],
        )

    if path == "/api/zakup":
        return read_sheet_any(wb, ["Закупка в РФ", "Закупка РФ"])

    if path == "/api/logistics":
        return read_sheet_any(
            wb,
            ["Логистика в РФ", "Логистика РФ", "Логистика"],
        )

    if path == "/api/paika":
        return read_sheet_any(wb, ["Пайка"])

    if path == "/api/sborka":
        return read_sheet_any(wb, ["Сборка"])

    if path == "/api/sklad":
        return read_sheet_any(
            wb,
            ["Поступление на склад", "Склад", "Поступления"],
        )

    if path == "/api/oplaty":
        return read_sheet_any(wb, ["Оплаты", "Оплата"])

    raise KeyError(f"Unknown API path: {path}")


class ExcelAPIHandler(SimpleHTTPRequestHandler):
    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path

        if path.startswith("/api/"):
            try:
                payload = build_api_payload(path)
                data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Cache-Control", "no-store")
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                self.wfile.write(data)
            except FileNotFoundError as e:
                msg = {"error": str(e)}
                data = json.dumps(msg, ensure_ascii=False).encode("utf-8")
                self.send_response(500)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Cache-Control", "no-store")
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                self.wfile.write(data)
            except KeyError as e:
                msg = {"error": str(e)}
                data = json.dumps(msg, ensure_ascii=False).encode("utf-8")
                self.send_response(404)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Cache-Control", "no-store")
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                self.wfile.write(data)
            except Exception as e:  # noqa: BLE001
                msg = {"error": f"Ошибка при чтении Excel: {e}"}
                data = json.dumps(msg, ensure_ascii=False).encode("utf-8")
                self.send_response(500)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Cache-Control", "no-store")
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                self.wfile.write(data)
            return

        # Явно отдаём главную страницу (избегаем 403 от стандартного обработчика)
        if path in ("/", "/index.html"):
            index_path = os.path.join(BASE_DIR, "index.html")
            try:
                with open(index_path, "rb") as f:
                    body = f.read()
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
            except OSError:
                self.send_error(404)
            return

        # Остальная статика (картинки, favicon и т.д.)
        return super().do_GET()


def run(host: str = "127.0.0.1", port: int = 8888):
    os.chdir(BASE_DIR)
    try:
        httpd = HTTPServer((host, port), ExcelAPIHandler)
    except OSError as e:
        if "Address already in use" in str(e) or e.errno == 48:
            print(f"Ошибка: порт {port} уже занят.")
            print("Закройте другое приложение на этом порту или измените порт в server.py")
        else:
            print(f"Ошибка запуска сервера: {e}")
        raise SystemExit(1)
    url = f"http://127.0.0.1:{port}"
    print("")
    print("  Сервер запущен.")
    print("  НЕ ЗАКРЫВАЙТЕ это окно — пока оно открыто, сайт доступен.")
    print("")
    print(f"  Откройте в браузере: {url}")
    print("")
    print("  Через пару секунд браузер откроется сам.")
    print("  (Остановка сервера: Ctrl+C)")
    print("")

    def open_browser():
        threading.Timer(1.5, lambda: webbrowser.open(url)).start()

    open_browser()
    httpd.serve_forever()


if __name__ == "__main__":
    run()

