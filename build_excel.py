import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image

wb = Workbook()

# --- Sheet 1: ABC Detail ---
ws1 = wb.active
ws1.title = "ABC Detail"

abc = pd.read_csv('/sessions/eager-serene-cerf/abc_data.csv')

headers = ['Rank', 'Item', 'SKU', 'Family', 'Total Qty', 'Total Turnover', '% Turnover', 'Cumulative %', 'Class']
header_fill = PatternFill('solid', fgColor='1F4E79')
header_font = Font(bold=True, color='FFFFFF', name='Arial', size=11)
border = Border(bottom=Side(style='thin', color='CCCCCC'))

for c, h in enumerate(headers, 1):
    cell = ws1.cell(row=1, column=c, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal='center')

class_fills = {
    'A': PatternFill('solid', fgColor='DBEEF4'),
    'B': PatternFill('solid', fgColor='FDE9D9'),
    'C': PatternFill('solid', fgColor='F2F2F2')
}
class_fonts = {
    'A': Font(bold=True, color='1F4E79', name='Arial', size=10),
    'B': Font(bold=True, color='E65100', name='Arial', size=10),
    'C': Font(bold=True, color='616161', name='Arial', size=10)
}
data_font = Font(name='Arial', size=10)

for i, row in abc.iterrows():
    r = i + 2
    cls = row['CLASS']
    ws1.cell(row=r, column=1, value=row['RANK']).font = data_font
    ws1.cell(row=r, column=2, value=row['ITEM']).font = data_font
    ws1.cell(row=r, column=3, value=row['SKU']).font = data_font
    ws1.cell(row=r, column=4, value=row['FAMILY']).font = data_font
    ws1.cell(row=r, column=5, value=int(row['TOTAL_QTY'])).font = data_font
    ws1.cell(row=r, column=5).number_format = '#,##0'
    ws1.cell(row=r, column=6, value=round(row['TOTAL_TO'], 2)).font = data_font
    ws1.cell(row=r, column=6).number_format = '#,##0.00'
    ws1.cell(row=r, column=7, value=round(row['PCT_TO'], 4)).font = data_font
    ws1.cell(row=r, column=7).number_format = '0.00%'
    ws1.cell(row=r, column=8, value=round(row['CUM_PCT'], 2)).font = data_font
    ws1.cell(row=r, column=8).number_format = '0.00%'
    c9 = ws1.cell(row=r, column=9, value=cls)
    c9.font = class_fonts[cls]
    c9.fill = class_fills[cls]
    c9.alignment = Alignment(horizontal='center')
    for c in range(1, 10):
        ws1.cell(row=r, column=c).border = border

widths = [7, 14, 14, 14, 12, 16, 13, 14, 8]
for i, w in enumerate(widths, 1):
    ws1.column_dimensions[get_column_letter(i)].width = w

ws1.auto_filter.ref = f"A1:I{len(abc)+1}"
ws1.freeze_panes = 'A2'

# --- Sheet 2: ABC Summary ---
ws2 = wb.create_sheet("ABC Summary")

summary = pd.read_csv('/sessions/eager-serene-cerf/abc_summary.csv')

sum_headers = ['Class', '# Items', '% of Items', 'Total Turnover', '% of Turnover', 'Total Qty']
for c, h in enumerate(sum_headers, 1):
    cell = ws2.cell(row=1, column=c, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal='center')

for i, row in summary.iterrows():
    r = i + 2
    cls = row['CLASS']
    ws2.cell(row=r, column=1, value=cls).font = class_fonts[cls]
    ws2.cell(row=r, column=1).fill = class_fills[cls]
    ws2.cell(row=r, column=1).alignment = Alignment(horizontal='center')
    ws2.cell(row=r, column=2, value=int(row['n_items'])).font = data_font
    ws2.cell(row=r, column=2).number_format = '#,##0'
    ws2.cell(row=r, column=3, value=round(row['pct_items'], 2)).font = data_font
    ws2.cell(row=r, column=3).number_format = '0.00"%"'
    ws2.cell(row=r, column=4, value=round(row['total_to'], 2)).font = data_font
    ws2.cell(row=r, column=4).number_format = '#,##0.00'
    ws2.cell(row=r, column=5, value=round(row['pct_to'], 2)).font = data_font
    ws2.cell(row=r, column=5).number_format = '0.00"%"'
    ws2.cell(row=r, column=6, value=int(row['total_qty'])).font = data_font
    ws2.cell(row=r, column=6).number_format = '#,##0'

for i, w in enumerate([8, 10, 12, 16, 14, 12], 1):
    ws2.column_dimensions[get_column_letter(i)].width = w

# Add Pareto chart image
ws3 = wb.create_sheet("Pareto Chart")
img = Image('/sessions/eager-serene-cerf/mnt/outputs/pareto_chart.png')
img.width = 1100
img.height = 550
ws3.add_image(img, 'A1')

wb.save('/sessions/eager-serene-cerf/mnt/outputs/abc_analysis.xlsx')
print("Excel file saved.")
