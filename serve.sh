#!/bin/sh
# Запуск дашборда только на localhost:4000
cd "$(dirname "$0")"
echo "Откройте в браузере: http://127.0.0.1:4000"
exec python3 -m http.server 4000 --bind 127.0.0.1
