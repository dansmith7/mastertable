import json
import os
import threading
import webbrowser
from datetime import date, datetime
from http.server import SimpleHTTPRequestHandler, HTTPServer
from urllib.parse import urlparse


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_NAME_CANDIDATES = [
    "Мастер-таблица_парсинг.xlsx",
    "Мастер таблица_парсинг.xlsx",
]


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


def read_dashboard(wb):
    # Если есть готовые листы дашборда — используем их.
    dashboard = read_sheet_any(
        wb,
        ["Дашборд", "Дашборд_по_месяцам", "Dashboard"],
    )
    by_project = read_sheet_any(
        wb,
        ["Дашборд_по_проектам", "Дашборд проекты", "Dashboard_by_project"],
    )
    return {
        "dashboard": dashboard,
        "dashboard_by_project": by_project,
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

