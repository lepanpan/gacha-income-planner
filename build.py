from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import PieChart, BarChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation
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

# ---------------- Sheet 1: Rate Config ----------------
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

data = [
    ('SSR', 2.0, 50, 5),
    ('SR', 8.0, 10, 3),
    ('R', 90.0, 1, 1),
]
for i, row in enumerate(data, start=5):
    ws.cell(row=i, column=1, value=row[0]).font = BLACK
    c = ws.cell(row=i, column=2, value=row[1]/100)
    c.font = BLUE
    c.number_format = '0.00%'
    c2 = ws.cell(row=i, column=3, value=row[2])
    c2.font = BLUE
    c3 = ws.cell(row=i, column=4, value=row[3])
    c3.font = BLUE
    for col in range(1,5):
        ws.cell(row=i, column=col).border = BORDER

ws['A9'] = 'Total Rate Check:'
ws['A9'].font = SUB_FONT
ws['B9'] = '=SUM(B5:B7)'
ws['B9'].number_format = '0.00%'
ws['B9'].font = BLACK
ws.conditional_formatting.add('B9', CellIsRule(operator='notEqual', formula=['1'], fill=PatternFill('solid', start_color='FFC7CE')))

ws['A11'] = 'Cost per Pull ($)'
ws['A11'].font = SUB_FONT
ws['B11'] = 600
ws['B11'].font = BLUE
ws['B11'].number_format = '$#,##0.00'

ws['A12'] = 'Pulls per 10-Pull Bundle'
ws['A12'].font = SUB_FONT
ws['B12'] = 10
ws['B12'].font = BLUE

ws['A14'] = 'Note: SSR pity guarantees an SSR within the pity threshold if none obtained by chance.'
ws['A14'].font = Font(name=FONT, italic=True, size=9, color='808080')
ws.merge_cells('A14:D14')

set_widths(ws, {'A':22,'B':18,'C':22,'D':18})

# ---------------- Sheet 2: Roll Simulator ----------------
ws2 = wb.create_sheet('Roll Simulator')
ws2['A1'] = 'Gacha Roll Simulator'
ws2['A1'].font = TITLE_FONT
ws2.merge_cells('A1:F1')

ws2['A3'] = 'Number of Pulls to Simulate'
ws2['A3'].font = SUB_FONT
ws2['B3'] = 300
ws2['B3'].font = BLUE
ws2['B3'].fill = YELLOW

ws2['A4'] = 'Total Cost ($)'
ws2['A4'].font = SUB_FONT
ws2['B4'] = "='Rate Config'!B11*B3"
ws2['B4'].font = GREEN
ws2['B4'].number_format = '$#,##0.00'

headers2 = ['Pull #', 'Random Roll', 'Result', 'Cumulative SSR', 'Pulls Since Last SSR']
for i, h in enumerate(headers2, start=1):
    ws2.cell(row=6, column=i, value=h)
style_header(ws2, 6, range(1,6))

N = 500
for r in range(7, 7+N):
    pull_num = r - 6
    ws2.cell(row=r, column=1, value=pull_num).font = BLACK
    ws2.cell(row=r, column=2, value='=RAND()').font = BLACK
    ws2.cell(row=r, column=2).number_format = '0.0000'
    prev_since = f'E{r-1}' if r > 7 else '0'
    formula_result = (
        f'=IF({prev_since}>=\'Rate Config\'!$C$5-1,"SSR (Pity)",'
        f'IF(B{r}<=\'Rate Config\'!$B$5,"SSR",'
        f'IF(B{r}<=\'Rate Config\'!$B$5+\'Rate Config\'!$B$6,"SR","R")))'
    )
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

ws2['A' + str(7+N+1)] = 'Note: rows beyond "Number of Pulls" are ignored by dashboard stats (they use the first N rows).'
ws2['A' + str(7+N+1)].font = Font(name=FONT, italic=True, size=9, color='808080')

set_widths(ws2, {'A':10,'B':14,'C':16,'D':16,'E':20})
ws2.freeze_panes = 'A7'

dv = DataValidation(type='whole', operator='between', formula1='1', formula2=str(N),
                     allow_blank=False, showErrorMessage=True)
dv.error = f'Enter a number between 1 and {N}.'
dv.errorTitle = 'Invalid pull count'
ws2.add_data_validation(dv)
dv.add('B3')

# ---------------- Sheet 3: Income & Spending Tracker ----------------
ws3 = wb.create_sheet('Income & Spending')
ws3['A1'] = 'Income & Spending Tracker'
ws3['A1'].font = TITLE_FONT
ws3.merge_cells('A1:E1')

GREEN_FILL = PatternFill('solid', start_color='C6EFCE')
GREEN_TEXT = Font(name=FONT, color='006100')
RED_FILL = PatternFill('solid', start_color='FFC7CE')
RED_TEXT = Font(name=FONT, color='9C0006')

# ---- Part 1: Monthly Summary (auto-calculated only, no manual inputs) ----
ws3['A3'] = 'Part 1: Monthly Summary (auto-calculated - do not edit)'
ws3['A3'].font = SUB_FONT

headers3 = ['Month', 'Total Income ($)', 'Total Spending ($)', 'Net Change ($)']
for i, h in enumerate(headers3, start=1):
    ws3.cell(row=4, column=i, value=h)
style_header(ws3, 4, range(1,5))

months = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']
DAILY_START = 21
DAILY_END = 120

for idx, m in enumerate(months):
    r = 5 + idx
    ws3.cell(row=r, column=1, value=m).font = BLACK
    inc_f = f'=SUMIFS($C${DAILY_START}:$C${DAILY_END},$E${DAILY_START}:$E${DAILY_END},A{r},$C${DAILY_START}:$C${DAILY_END},">0")'
    spend_f = f'=SUMIFS($C${DAILY_START}:$C${DAILY_END},$E${DAILY_START}:$E${DAILY_END},A{r},$C${DAILY_START}:$C${DAILY_END},"<0")*-1'
    net_f = f'=B{r}-C{r}'
    c2 = ws3.cell(row=r, column=2, value=inc_f); c2.font = BLACK; c2.number_format = '$#,##0;($#,##0);-'
    c3 = ws3.cell(row=r, column=3, value=spend_f); c3.font = BLACK; c3.number_format = '$#,##0;($#,##0);-'
    c4 = ws3.cell(row=r, column=4, value=net_f); c4.font = BLACK; c4.number_format = '$#,##0;($#,##0);-'
    for col in range(1,5):
        ws3.cell(row=r, column=col).border = BORDER

tot_row = 5 + len(months)
ws3.cell(row=tot_row, column=1, value='TOTAL').font = SUB_FONT
for col, letter in [(2,'B'),(3,'C'),(4,'D')]:
    f = f'=SUM({letter}5:{letter}{tot_row-1})'
    c = ws3.cell(row=tot_row, column=col, value=f)
    c.font = SUB_FONT
    c.number_format = '$#,##0;($#,##0);-'
    c.border = BORDER

set_widths(ws3, {'A':14,'B':18,'C':18,'D':16,'E':10})

# ---- Part 2: Daily Balance Log (manual input) ----
part2_label_row = tot_row + 2
ws3.cell(row=part2_label_row, column=1, value='Part 2: Daily Balance Log (enter Total Money You Have - blue = input. Date will auto update on input)').font = SUB_FONT

header_row = part2_label_row + 1
headers4 = ['Date', 'Total Money ($)', 'Change ($)', 'Status', 'Month']
for i, h in enumerate(headers4, start=1):
    ws3.cell(row=header_row, column=i, value=h)
style_header(ws3, header_row, range(1,6))

data_start = header_row + 1
sample_dates = ['2026-01-05','2026-01-12','2026-01-20','2026-02-03','2026-02-15',
                '2026-02-28','2026-03-05','2026-03-15','2026-03-22','2026-04-02',
                None,'2026-07-07','2026-07-07']
sample_money = [5000, 5200, 4900, 5100, 5400, 90000, 5300, 5250, 5600, 5450,
                7500, 7200, 360000]

for r in range(data_start, DAILY_END+1):
    idx = r - data_start
    ws3.cell(row=r, column=1).number_format = 'YYYY-MM-DD'
    ws3.cell(row=r, column=1).font = BLUE
    ws3.cell(row=r, column=2).font = BLUE
    ws3.cell(row=r, column=2).number_format = '$#,##0'
    if idx < len(sample_dates):
        if sample_dates[idx] is not None:
            ws3.cell(row=r, column=1, value=sample_dates[idx])
        ws3.cell(row=r, column=2, value=sample_money[idx])

    if r == data_start:
        change_cell = ws3.cell(row=r, column=3, value='')
    else:
        change_f = f'=IF(OR(B{r}="",B{r-1}=""),"",B{r}-B{r-1})'
        change_cell = ws3.cell(row=r, column=3, value=change_f)
    change_cell.font = BLACK
    change_cell.number_format = '$#,##0;($#,##0);-'

    status_f = f'=IF(C{r}="","",IF(C{r}>0,"Gain",IF(C{r}<0,"Spent","No Change")))'
    status_cell = ws3.cell(row=r, column=4, value=status_f)
    status_cell.font = BLACK

    month_f = f'=IF(A{r}="","",TEXT(A{r},"MMM"))'
    month_cell = ws3.cell(row=r, column=5, value=month_f)
    month_cell.font = BLACK

    for col in range(1,6):
        ws3.cell(row=r, column=col).border = BORDER

ws3.column_dimensions['E'].hidden = True

change_range = f'C{data_start}:C{DAILY_END}'
ws3.conditional_formatting.add(
    change_range,
    CellIsRule(operator='greaterThan', formula=['0'], fill=GREEN_FILL, font=GREEN_TEXT)
)
ws3.conditional_formatting.add(
    change_range,
    CellIsRule(operator='lessThan', formula=['0'], fill=RED_FILL, font=RED_TEXT)
)

status_range = f'D{data_start}:D{DAILY_END}'
ws3.conditional_formatting.add(
    status_range,
    CellIsRule(operator='equal', formula=['"Gain"'], fill=GREEN_FILL, font=GREEN_TEXT)
)
ws3.conditional_formatting.add(
    status_range,
    CellIsRule(operator='equal', formula=['"Spent"'], fill=RED_FILL, font=RED_TEXT)
)

# ---------------- Sheet 4: Dashboard ----------------
ws4 = wb.create_sheet('Dashboard')
ws4['A1'] = 'Gacha Planner Dashboard'
ws4['A1'].font = TITLE_FONT
ws4.merge_cells('A1:E1')

ws4['A3'] = 'Simulator Stats'
ws4['A3'].font = SUB_FONT
stats = [
    ('Pulls Simulated', "='Roll Simulator'!B3"),
    ('Total Spent on Pulls', "='Roll Simulator'!B4"),
    ('SSR Obtained', "=INDEX('Roll Simulator'!D7:D506,'Roll Simulator'!B3)"),
    ('SR Obtained', "=COUNTIF(INDEX('Roll Simulator'!C7:C506,1):INDEX('Roll Simulator'!C7:C506,'Roll Simulator'!B3),\"SR\")"),
    ('R Obtained', "=COUNTIF(INDEX('Roll Simulator'!C7:C506,1):INDEX('Roll Simulator'!C7:C506,'Roll Simulator'!B3),\"R\")"),
    ('Avg Cost per SSR', "=IFERROR(B5/B6,\"N/A\")"),
]
for i,(label,formula) in enumerate(stats, start=4):
    ws4.cell(row=i, column=1, value=label).font = BLACK
    c = ws4.cell(row=i, column=2, value=formula)
    c.font = GREEN
    if 'Spent' in label or 'Cost' in label:
        c.number_format = '$#,##0.00'
    ws4.cell(row=i, column=1).border = BORDER
    ws4.cell(row=i, column=2).border = BORDER

ws4['A11'] = 'Financial Stats (Year)'
ws4['A11'].font = SUB_FONT
fin_stats = [
    ('Total Income', "='Income & Spending'!B17"),
    ('Total Spending', "='Income & Spending'!C17"),
    ('Net Change', "='Income & Spending'!D17"),
    ('Gacha % of Income', "=IFERROR('Roll Simulator'!B4/'Income & Spending'!B17,\"N/A\")"),
]
for i,(label,formula) in enumerate(fin_stats, start=12):
    ws4.cell(row=i, column=1, value=label).font = BLACK
    c = ws4.cell(row=i, column=2, value=formula)
    c.font = GREEN
    if '%' in label:
        c.number_format = '0.0%'
    else:
        c.number_format = '$#,##0;($#,##0)'
    ws4.cell(row=i, column=1).border = BORDER
    ws4.cell(row=i, column=2).border = BORDER

set_widths(ws4, {'A':24,'B':16,'C':2,'D':2,'E':2})

ws4['G3'] = 'Pull Breakdown'
ws4['G3'].font = SUB_FONT
ws4['G4'] = 'SSR'; ws4['H4'] = '=B6'
ws4['G5'] = 'SR'; ws4['H5'] = '=B7'
ws4['G6'] = 'R'; ws4['H6'] = '=B8'

pie = PieChart()
pie.title = 'Roll Outcome Breakdown'
data_ref = Reference(ws4, min_col=8, min_row=4, max_row=6)
cats_ref = Reference(ws4, min_col=7, min_row=4, max_row=6)
pie.add_data(data_ref, titles_from_data=False)
pie.set_categories(cats_ref)
ws4.add_chart(pie, 'A20')

bar = BarChart()
bar.title = 'Income vs Spending by Month'
bar.style = 10
bar.x_axis.title = 'Month'
bar.y_axis.title = '$'
cats = Reference(ws3, min_col=1, min_row=5, max_row=16)
data_income = Reference(ws3, min_col=2, min_row=4, max_row=16)
data_spending = Reference(ws3, min_col=3, min_row=4, max_row=16)
bar.add_data(data_income, titles_from_data=True)
bar.add_data(data_spending, titles_from_data=True)
bar.set_categories(cats)
ws4.add_chart(bar, 'A38')

wb.save('gacha_income_planner.xlsx')
print('saved')
