import openpyxl
from openpyxl import workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.workbook import Workbook
from openpyxl.styles import Border, Side

wb = Workbook()
ws = wb.active
ws.title = "Таблица один"
ws["A1"] = 1111
ws["B1"] = 1111
ws.append([1111, 1111])
ws.append([1111, 1111])
wb.save("Таблица один.xlsx")

wb2 = Workbook()
ws2 = wb2.active
ws2.title = "Таблица два"
ws2["A1"] = 2222
ws2["B1"] = 2222
ws2.append([2222, 2222])
ws2.append([2222, 2222])
wb2.save("Таблица два.xlsx")

wb3 = Workbook()
ws3 = wb3.active
ws3.title = "Таблица три"
ws3["A1"] = 3333
ws3["B1"] = 3333
ws3.append([3333, 3333])
ws3.append([3333, 3333])
wb3.save("Таблица три.xlsx")

files = ["Таблица один.xlsx", "Таблица два.xlsx", "Таблица три.xlsx"]

all_values = []

for file in files:
    wb = openpyxl.load_workbook(file)
    ws = wb.active

    for row in ws.iter_rows(values_only=True):
        for value in row:
            if value is not None:
                all_values.append(value)

all_values_sorted = sorted(all_values, reverse = True)

wb_output = openpyxl.Workbook()
ws_output = wb_output.active
ws_output.title = "Объединённый файл"


for i, val in enumerate(all_values_sorted, start=1):
    ws_output[f"A{i}"] = val
wb_output.save("Объединённый файл.xlsx")

color_row = PatternFill(start_color='4682B4', end_color='4682B4', fill_type='solid')

for row in ws_output['A1:A6']:
    for cell in row:
        cell.fill = color_row

color_row_two = PatternFill(start_color='FFB6C1', end_color='FFB6C1', fill_type='solid')

for row in ws_output['A7:A12']:
    for cell in row:
        cell.fill = color_row_two

color_row_three = PatternFill(start_color='90EE90', end_color='90EE90', fill_type='solid')

for row in ws_output['A13:A18']:
    for cell in row:
        cell.fill = color_row_three


font_row = Font(bold=True, color="800000")
for row in ws_output['A1:A18']:
    for cell in row:
        cell.font = font_row

alignment_row = Alignment(horizontal="center", vertical="center")
for row in ws_output['A1:A18']:
    for cell in row:
        cell.alignment = alignment_row

for row in range(1, 18):
    ws_output.row_dimensions[row].height = 25

ws_output.column_dimensions['A'].width = 50

thin = Side(border_style="thin", color="000000")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

for row in ws_output["A1:A18"]:
    for cell in row:
        cell.border = border

wb_output.save("Объединённый файл.xlsx")
