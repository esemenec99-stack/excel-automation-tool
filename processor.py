from openpyxl import load_workbook

# Відкриваємо Excel-файл
workbook = load_workbook("employees.xlsx")
sheet = workbook.active

# Зчитуємо всі рядки
rows = list(sheet.iter_rows(values_only=True))

header = rows[0]
data = rows[1:]

# Видаляємо дублікати
unique_rows = []
seen = set()

for row in data:
    if row not in seen:
        seen.add(row)
        unique_rows.append(row)

# Сортуємо за зарплатою (3-й стовпець)
unique_rows.sort(key=lambda x: x[2], reverse=True)

# Створюємо новий Excel
new_workbook = load_workbook("employees.xlsx")
new_sheet = new_workbook.active

# Очищаємо старі дані
new_sheet.delete_rows(2, new_sheet.max_row)

# Записуємо відсортовані дані
for row in unique_rows:
    new_sheet.append(row)

# Зберігаємо
new_workbook.save("employees_processed.xlsx")

print("✅ Done! File saved as employees_processed.xlsx")