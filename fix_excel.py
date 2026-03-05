#!/usr/bin/env python3
"""Исправление формул в мастер-таблице Excel."""

import openpyxl

wb = openpyxl.load_workbook("Мастер_таблица_Производство_v3 (3).xlsx", data_only=False)

# 1. Логистика в РФ — добавляем колонку Месяц (J)
ws_log = wb["Логистика в РФ"]
ws_log.cell(1, 10, "Месяц")
for row in range(2, ws_log.max_row + 1):
    ws_log.cell(row, 10, f'=IF(F{row}="-","",TEXT(F{row},"YYYY-MM"))')

# 2. Пайка — добавляем колонку Месяц (E)
ws_paika = wb["Пайка"]
# Вставить колонку E для Месяц (сдвинуть существующие)
ws_paika.insert_cols(5)
ws_paika.cell(1, 5, "Месяц")
for row in range(2, ws_paika.max_row + 1):
    ws_paika.cell(row, 5, f'=IF(B{row}="","",TEXT(B{row},"YYYY-MM"))')

# 3. Сборка — добавляем колонку Месяц (E)
ws_sborka = wb["Сборка"]
ws_sborka.insert_cols(5)
ws_sborka.cell(1, 5, "Месяц")
for row in range(2, ws_sborka.max_row + 1):
    ws_sborka.cell(row, 5, f'=IF(B{row}="","",TEXT(B{row},"YYYY-MM"))')

# 4. Дашборд — исправляем формулу Логистика (не доставлено)
# Было: #REF! — ссылка на удалённую колонку
# Стало: SUMIF по колонке J (Месяц) в Логистика в РФ
ws_dash = wb["Дашборд_по_месяцам"]
for row in range(2, 14):
    a_cell = f"$A{row}"
    formula = (
        f"=SUMIF('Логистика в РФ'!$J:$J,{a_cell},'Логистика в РФ'!$C:$C)"
        f"-SUMIFS('Логистика в РФ'!$C:$C,'Логистика в РФ'!$J:$J,{a_cell},"
        f"'Логистика в РФ'!$D:$D,\"Доставлено\")"
    )
    ws_dash.cell(row, 8, formula)

# 5. Дашборд — формулы Пайка и Сборка теперь ссылаются на колонки E и F
# Пайка: было F:F для месяца, стало E:E (после вставки колонки Месяц)
# Сборка: было E:E для месяца, стало E:E (после вставки колонки Месяц)
# Пайка план: SUMIF('Пайка'!$E:$E,$A2,'Пайка'!$C:$C) — E=Месяц, C=план
# Сборка: SUMIF('Сборка'!$E:$E,$A2,'Сборка'!$C:$C)
for row in range(2, 14):
    a_cell = f"$A{row}"
    ws_dash.cell(row, 2, f"=SUMIF('Пайка'!$E:$E,{a_cell},'Пайка'!$C:$C)")
    ws_dash.cell(row, 3, f"=SUMIF('Пайка'!$E:$E,{a_cell},'Пайка'!$D:$D)")
    ws_dash.cell(row, 4, f"=SUMIF('Сборка'!$E:$E,{a_cell},'Сборка'!$C:$C)")
    ws_dash.cell(row, 5, f"=SUMIF('Сборка'!$E:$E,{a_cell},'Сборка'!$D:$D)")

wb.save("Мастер_таблица_Производство_v3_FIXED.xlsx")
print("Сохранено: Мастер_таблица_Производство_v3_FIXED.xlsx")
