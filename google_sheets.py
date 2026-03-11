#!/usr/bin/env python3
"""
Чтение данных из Google Sheets.
Таблица должна быть доступна по ссылке (Настройки доступа → Все, у кого есть ссылка, могут просматривать).
"""

import os
from urllib.parse import quote

GOOGLE_SHEETS_ID = os.environ.get("GOOGLE_SHEETS_ID", "1uJ8UO-ayt-magbjpnrCEI_DDTdoW68zR")

SHEET_NAMES = [
    "MASTER_Overview",
    "Пайка",
    "Сборка",
    "Поступление на склад",
    "Логистика в РФ",
    "Оплаты",
    "Производство в Китае",
    "Закупка в РФ",
]

SHEET_ALIASES = {
    "Поступление на склад": ["Поступление на склад", "Склад", "Поступления"],
    "Логистика в РФ": ["Логистика в РФ", "Логистика РФ", "Логистика"],
    "Оплаты": ["Оплаты", "Оплата"],
    "Производство в Китае": ["Производство в Китае", "Закупка в Китае", "Производство"],
    "Закупка в РФ": ["Закупка в РФ", "Закупка РФ"],
}


def _fetch_opensheet(spreadsheet_id: str, sheet_name: str):
    """Читает лист через opensheet.elk.sh (без API ключа)."""
    try:
        import urllib.request
        url = f"https://opensheet.elk.sh/{spreadsheet_id}/{quote(sheet_name)}"
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=15) as resp:
            import json
            return json.loads(resp.read().decode("utf-8"))
    except Exception:
        return None


def _fetch_google_api(spreadsheet_id: str, sheet_name: str, api_key: str):
    """Читает лист через Google Sheets API v4."""
    try:
        import urllib.request
        range_encoded = quote(f"'{sheet_name}'!A:ZZ")
        url = f"https://sheets.googleapis.com/v4/spreadsheets/{spreadsheet_id}/values/{range_encoded}?key={api_key}"
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=15) as resp:
            import json
            data = json.loads(resp.read().decode("utf-8"))
            values = data.get("values", [])
            if not values:
                return []
            headers = [str(h).strip() if h else f"col_{i}" for i, h in enumerate(values[0])]
            rows = []
            for row_values in values[1:]:
                obj = {h: (row_values[i] if i < len(row_values) else "") for i, h in enumerate(headers)}
                if any(v for v in obj.values()):
                    rows.append(obj)
            return rows
    except Exception:
        return None


def _list_to_rows(rows: list) -> list:
    """Конвертирует список dict в формат для sheet_to_rows (list of dict)."""
    return rows if isinstance(rows and rows[0], dict) else []


def load_google_sheets():
    """
    Загружает данные из Google Sheets.
    Возвращает объект с .sheetnames и .get_sheet(name) -> list of dict.
    """
    spreadsheet_id = GOOGLE_SHEETS_ID
    api_key = os.environ.get("GOOGLE_SHEETS_API_KEY", "").strip()

    sheets = {}
    for name in SHEET_NAMES:
        rows = None
        if api_key:
            rows = _fetch_google_api(spreadsheet_id, name, api_key)
        if rows is None:
            rows = _fetch_opensheet(spreadsheet_id, name)
        if rows is not None:
            if isinstance(rows, list) and rows and isinstance(rows[0], dict):
                sheets[name] = rows
            elif isinstance(rows, list):
                sheets[name] = rows

    all_names = list(sheets.keys())
    for main_name, aliases in SHEET_ALIASES.items():
        if main_name in sheets:
            for a in aliases:
                if a not in all_names:
                    all_names.append(a)

    class GoogleSheetsWorkbook:
        def __init__(self):
            self.sheetnames = all_names
            self._sheets = sheets

        def __getitem__(self, name):
            if name in self._sheets:
                return _SheetWrapper(self._sheets[name])
            for main_name, aliases in SHEET_ALIASES.items():
                if name in aliases and main_name in self._sheets:
                    return _SheetWrapper(self._sheets[main_name])
            return _SheetWrapper([])

    return GoogleSheetsWorkbook()


class _SheetWrapper:
    """Имитирует openpyxl worksheet для sheet_to_rows."""

    def __init__(self, rows: list):
        self._rows = rows or []

    def iter_rows(self, values_only=True):
        if not self._rows:
            return
        if isinstance(self._rows[0], dict):
            headers = list(self._rows[0].keys())
            yield headers
            for r in self._rows:
                yield tuple(r.get(h) for h in headers)
        else:
            for r in self._rows:
                yield r if isinstance(r, (list, tuple)) else (r,)
