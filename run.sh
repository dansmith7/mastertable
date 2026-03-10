#!/bin/bash
cd "$(dirname "$0")"

echo "=== Мастер-таблица: запуск сервера ==="
echo ""

if [ ! -d ".venv" ]; then
  echo "Создаю виртуальное окружение..."
  python3 -m venv .venv
fi

source .venv/bin/activate
pip install -q -r requirements.txt

python3 server.py
