from openpyxl import load_workbook
import json

wb = load_workbook('./excel/sample.xlsx')
sheet = wb.active

data = []
headers = [cell.value for cell in sheet[2]]

for row in sheet.iter_rows(min_row=2, values_only=True):
    print(row)
    print(headers)
    record = dict(zip(headers, row))
    data.append(record)

with open("data.json", "w", encoding="utf-8") as f:
    json.dump(data, f, ensure_ascii=False, indent=4)

print("Excel data saved to data.json")
