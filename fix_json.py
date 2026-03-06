#!/usr/bin/env python3
"""Починить оборванный data.json (добавить null и закрыть скобки)."""
with open("data.json", "r", encoding="utf-8") as f:
    c = f.read()

idx = c.rfind('"Дата сборки": ')
if idx == -1:
    print("Pattern not found")
    exit(1)

prefix_len = idx + len('"Дата сборки": ')
suffix = """null
    }
  ],
  "sklad": [],
  "oplaty": []
}"""
fixed = c[:prefix_len] + suffix
with open("data.json", "w", encoding="utf-8") as f:
    f.write(fixed)
print("File patched: added null and closed sborka, sklad, oplaty")

# Verify
import json
with open("data.json", "r", encoding="utf-8") as f:
    data = json.load(f)
print("Keys:", list(data.keys()))
print("JSON valid")
