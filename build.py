from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import PieChart, BarChart, Reference
from openpyxl.formatting.rule import CellIsRule

FONT = 'Arial'
BLUE = Font(name=FONT, color='0000FF')
BLACK = Font(name=FONT, color='000000')
GREEN = Font(name=FONT, color='008000')
HEADER_FILL = PatternFill('solid', start_color='1F4E78')
HEADER_FONT = Font(name=FONT, bold=True, color='FFFFFF')
TITLE_FONT = Font(name=FONT, bold=True, size=14, color='1F4E78')
SUB_FONT = Font(name=FONT, bold=True, size=11, color='000000')
YELLOW = PatternFill('solid', start_color='FFFF00')
thin = Side(style='thin', color='BFBFBF')
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

def style_header(ws, row, cols):
    for c in cols:
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = BORDER

def set_widths(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

wb = Workbook()

# Sheet 1: Rate Config
ws = wb.active
ws.title = 'Rate Config'
ws['A1'] = 'Gacha Rate Configuration'
ws['A1'].font = TITLE_FONT
ws.merge_cells('A1:D1')
ws['A3'] = 'Assumptions (edit these - blue = input)'
ws['A3'].font = SUB_FONT
headers = ['Rarity', 'Base Rate (%)', 'Pity Threshold (pulls)', 'Value Rating (1-5)']
for i, h in enumerate(headers, start=1):
    ws.cell(row=4, column=i, value=h)
style_header(ws, 4, range(1,5))
data = [('SSR', 0.6, 90, 5), ('SR', 5.1, 10, 3), ('R', 94.3, 1, 1)]
for i, row in enumerate(data, start=5):
    ws.cell(row=i, column=1, value=row[0]).font = BLACK
    c = ws.cell(row=i, column=2, value=row[1]/100); c.font = BLUE; c.number_format = '0.00%'
    c2 = ws.cell(row=i, column=3, value=row[2]); c2.font = BLUE
    c3 = ws.cell(row=i, column=4, value=row[3]); c3.font = BLUE
    for col in range(1,5):
        ws.cell(row=i, column=col).border = BORDER
ws['A9'] = 'Total Rate Check:'; ws['A9'].font = SUB_FONT
ws['B9'] = '=SUM(B5:B7)'; ws['B9'].number_format = '0.00%'; ws['B9'].font = BLACK
ws.conditional_formatting.add('B9', CellIsRule(operator='notEqual', formula=['1'], fill=PatternFill('solid', start_color='FFC7CE')))
ws['A11'] = 'Cost per Pull ($)'; ws['A11'].font = SUB_FONT
ws['B11'] = 1.5; ws['B11'].font = BLUE; ws['B11'].number_format = '$#,##0.00'
ws['A12'] = 'Pulls per 10-Pull Bundle'; ws['A12'].font = SUB_FONT
ws['B12'] = 10; ws['B12'].font = BLUE
set_widths(ws, {'A':22,'B':18,'C':22,'D':18})

# Sheet 2: Roll Simulator
ws2 = wb.create_sheet('Roll Simulator')
ws2['A1'] = 'Gacha Roll Simulator'; ws2['A1'].font = TITLE_FONT; ws2.merge_cells('A1:F1')
ws2['A3'] = 'Number of Pulls to Simulate'; ws2['A3'].font = SUB_FONT
ws2['B3'] = 100; ws2['B3'].font = BLUE; ws2['B3'].fill = YELLOW
ws2['A4'] = 'Total Cost ($)'; ws2['A4'].font = SUB_FONT
ws2['B4'] = "='Rate Config'!B11*B3"; ws2['B4'].font = GREEN; ws2['B4'].number_format = '$#,##0.00'
headers2 = ['Pull #', 'Random Roll', 'Result', 'Cumulative SSR', 'Pulls Since Last SSR']
for i, h in enumerate(headers2, start=1):
    ws2.cell(row=6, column=i, value=h)
style_header(ws2, 6, range(1,6))
N = 200
for r in range(7, 7+N):
    ws2.cell(row=r, column=1, value=r-6).font = BLACK
    ws2.cell(row=r, column=2, value='=RAND()').font = BLACK
    ws2.cell(row=r, column=2).number_format = '0.0000'
    prev_since = f'E{r-1}' if r > 7 else 'E6'
    formula_result = (f'=IF({prev_since}>=\'Rate Config\'!$C$5-1,"SSR (Pity)",'
        f'IF(B{r}<=\'Rate Config\'!$B$5,"SSR",'
        f'IF(B{r}<=\'Rate Config\'!$B$5+\'Rate Config\'!$B$6,"SR","R")))')
    ws2.cell(row=r, column=3, value=formula_result).font = BLACK
    if r == 7:
        cum = '=IF(OR(C7="SSR",C7="SSR (Pity)"),1,0)'
        since = '=IF(OR(C7="SSR",C7="SSR (Pity)"),0,1)'
    else:
        cum = f'=D{r-1}+IF(OR(C{r}="SSR",C{r}="SSR (Pity)"),1,0)'
        since = f'=IF(OR(C{r}="SSR",C{r}="SSR (Pity)"),0,E{r-1}+1)'
    ws2.cell(row=r, column=4, value=cum).font = BLACK
    ws2.cell(row=r, column=5, value=since).font = BLACK
    for col in range(1,6):
        ws2.cell(row=r, column=col).border = BORDER
set_widths(ws2, {'A':10,'B':14,'C':16,'D':16,'E':20})
ws2.freeze_panes = 'A7'

# Sheet 3: Income & Spending
ws3 = wb.create_sheet('Income & Spending')
ws3['A1'] = 'Income & Spending Tracker'; ws3['A1'].font = TITLE_FONT; ws3.merge_cells('A1:E1')
headers3 = ['Month', 'Income ($)', 'Gacha Spending ($)', 'Other Spending ($)', 'Net Balance ($)']
for i, h in enumerate(headers3, start=1):
    ws3.cell(row=3, column=i, value=h)
style_header(ws3, 3, range(1,6))
months = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']
sample_income = [2000,2000,2100,2000,2200,2000,2500,2000,2000,2100,2300,2600]
sample_gacha = [150,300,50,400,0,600,1500,20,200,300,100,900]
sample_other = [1200,1300,1100,1250,1150,1300,1400,1150,1200,1250,1300,1600]
for idx, m in enumerate(months):
    r = 4 + idx
    ws3.cell(row=r, column=1, value=m).font = BLACK
    c2 = ws3.cell(row=r, column=2, value=sample_income[idx]); c2.font = BLUE; c2.number_format = '$#,##0'
    c3 = ws3.cell(row=r, column=3, value=sample_gacha[idx]); c3.font = BLUE; c3.number_format = '$#,##0'
    c4 = ws3.cell(row=r, column=4, value=sample_other[idx]); c4.font = BLUE; c4.number_format = '$#,##0'
    c5 = ws3.cell(row=r, column=5, value=f'=B{r}-C{r}-D{r}'); c5.font = BLACK; c5.number_format = '$#,##0;($#,##0)'
    for col in range(1,6):
        ws3.cell(row=r, column=col).border = BORDER
tot_row = 4 + len(months)
ws3.cell(row=tot_row, column=1, value='TOTAL').font = SUB_FONT
for col, letter in [(2,'B'),(3,'C'),(4,'D'),(5,'E')]:
    f = f'=SUM({letter}4:{letter}{tot_row-1})'
    c = ws3.cell(row=tot_row, column=col, value=f); c.font = SUB_FONT; c.number_format = '$#,##0;($#,##0)'; c.border = BORDER
set_widths(ws3, {'A':12,'B':14,'C':18,'D':18,'E':16})

# Sheet 4: Dashboard
ws4 = wb.create_sheet('Dashboard')
ws4['A1'] = 'Gacha Planner Dashboard'; ws4['A1'].font = TITLE_FONT; ws4.merge_cells('A1:E1')
ws4['A3'] = 'Simulator Stats'; ws4['A3'].font = SUB_FONT
stats = [
    ('Pulls Simulated', "='Roll Simulator'!B3"),
    ('Total Spent on Pulls', "='Roll Simulator'!B4"),
    ('SSR Obtained', "=INDEX('Roll Simulator'!D7:D206,'Roll Simulator'!B3)"),
    ('SR Obtained', "=COUNTIF(INDEX('Roll Simulator'!C7:C206,1):INDEX('Roll Simulator'!C7:C206,'Roll Simulator'!B3),\"SR\")"),
    ('R Obtained', "=COUNTIF(INDEX('Roll Simulator'!C7:C206,1):INDEX('Roll Simulator'!C7:C206,'Roll Simulator'!B3),\"R\")"),
    ('Avg Cost per SSR', "=IFERROR(B5/B6,\"N/A\")"),
]
for i,(label,formula) in enumerate(stats, start=4):
    ws4.cell(row=i, column=1, value=label).font = BLACK
    c = ws4.cell(row=i, column=2, value=formula); c.font = GREEN
    ws4.cell(row=i, column=1).border = BORDER; ws4.cell(row=i, column=2).border = BORDER
ws4['A11'] = 'Financial Stats (Year)'; ws4['A11'].font = SUB_FONT
fin_stats = [
    ('Total Income', "='Income & Spending'!B16"),
    ('Total Gacha Spending', "='Income & Spending'!C16"),
    ('Total Other Spending', "='Income & Spending'!D16"),
    ('Net Balance', "='Income & Spending'!E16"),
]
for i,(label,formula) in enumerate(fin_stats, start=12):
    ws4.cell(row=i, column=1, value=label).font = BLACK
    c = ws4.cell(row=i, column=2, value=formula); c.font = GREEN
    ws4.cell(row=i, column=1).border = BORDER; ws4.cell(row=i, column=2).border = BORDER
set_widths(ws4, {'A':24,'B':16})
ws4['G3'] = 'Pull Breakdown'; ws4['G3'].font = SUB_FONT
ws4['G4'] = 'SSR'; ws4['H4'] = '=B6'
ws4['G5'] = 'SR'; ws4['H5'] = '=B7'
ws4['G6'] = 'R'; ws4['H6'] = '=B8'
pie = PieChart(); pie.title = 'Roll Outcome Breakdown'
pie.add_data(Reference(ws4, min_col=8, min_row=4, max_row=6), titles_from_data=False)
pie.set_categories(Reference(ws4, min_col=7, min_row=4, max_row=6))
ws4.add_chart(pie, 'A20')

wb.save('gacha_income_planner.xlsx')
print('saved v1')
