import pandas as pd
import xlsxwriter
from datetime import datetime, timedelta

# --- CONFIGURATION ---
FILENAME = 'budget_tracker.xlsx'
TOTAL_STARTING_CASH = 459
TOTAL_WEEKS = 12
DEFAULT_FOOD_BUDGET = 31
DEFAULT_MISC_BUDGET = 15

# Define which weeks have $0 food budget (User said 3 specific weeks)
# Change these numbers to whichever weeks you want to be $0
ZERO_FOOD_WEEKS = [10, 11, 12] 

# --- CREATE DATAFRAME FOR CALCULATIONS TAB ---
# This table handles the weekly logic
weeks_data = []
for i in range(1, TOTAL_WEEKS + 1):
    food_b = 0 if i in ZERO_FOOD_WEEKS else DEFAULT_FOOD_BUDGET
    weeks_data.append({
        "Week": i,
        "Food Budget": food_b,
        "Misc Budget": DEFAULT_MISC_BUDGET,
        # Placeholders for formulas
        "Food Spent": 0,
        "Misc Spent": 0,
        "Food Left": 0,
        "Misc Left": 0,
        "Net Over/Under": 0,
        "Cumulative Net": 0
    })

df_calc = pd.DataFrame(weeks_data)

# --- WRITING TO EXCEL ---
writer = pd.ExcelWriter(FILENAME, engine='xlsxwriter')
workbook = writer.book

# Format objects
bold_fmt = workbook.add_format({'bold': True, 'align': 'center', 'valign': 'vcenter'})
header_fmt = workbook.add_format({'bold': True, 'align': 'center', 'bg_color': '#D9EAD3', 'border': 1})
money_fmt = workbook.add_format({'num_format': '$#,##0.00', 'align': 'center'})
date_fmt = workbook.add_format({'num_format': 'mm/dd', 'align': 'center'})
general_fmt = workbook.add_format({'align': 'center'})

# ---------------------------------------------------------
# SHEET 1: DASHBOARD (Main Interaction Layer)
# ---------------------------------------------------------
ws_main = workbook.add_worksheet('Dashboard')

# 1. Top Stats Row (The "Pinned" Dashboard)
ws_main.write('A1', 'Food Left (This Wk)', bold_fmt)
ws_main.write('B1', 'Misc Left (This Wk)', bold_fmt)
ws_main.write('C1', 'Past Net (+/-)', bold_fmt)
ws_main.write('D1', 'Total Cash Left', bold_fmt)

# 2. The Stat Formulas (Row 2)
# We assume current week # is typed in Cell E1 (or calculated)
# For now, we will put a default "1" in E1 (hidden helper)
ws_main.write('E1', 1) 
ws_main.write_comment('E1', 'Current Week Number')

# Lookup formulas based on E1
ws_main.write_formula('A2', '=INDEX(Calculations!F:F, MATCH(E1, Calculations!A:A, 0))', money_fmt) # Food Left
ws_main.write_formula('B2', '=INDEX(Calculations!G:G, MATCH(E1, Calculations!A:A, 0))', money_fmt) # Misc Left
ws_main.write_formula('C2', '=INDEX(Calculations!I:I, MATCH(E1, Calculations!A:A, 0))', money_fmt) # Cumulative Net
# Total Cash Left: 459 - Sum of all spending columns
ws_main.write_formula('D2', f'={TOTAL_STARTING_CASH}-SUM(C5:C1000)-SUM(D5:D1000)', money_fmt)

# 3. Log Headers (Row 4 - Row 3 is a spacer)
headers = ['Date', 'Week #', 'Food Spent', 'Misc Spent']
for col_num, header in enumerate(headers):
    ws_main.write(3, col_num, header, header_fmt)

# 4. Freeze Panes (Freeze top 4 rows so dashboard sticks)
ws_main.freeze_panes(4, 0)

# Set Column Widths for readability
ws_main.set_column('A:D', 18)

# ---------------------------------------------------------
# SHEET 2: CALCULATIONS (The Engine)
# ---------------------------------------------------------
df_calc.to_excel(writer, sheet_name='Calculations', startrow=0, index=False)
ws_calc = writer.sheets['Calculations']

# Overwrite the data columns with Formulas
# We assume the Log data is in Dashboard!C:C and D:D
# Row 2 in Excel corresponds to index 2 in 1-based logic (Data starts at row 2)

for row in range(2, TOTAL_WEEKS + 2):
    # A=Week, B=FoodBud, C=MiscBud
    # D=FoodSpent, E=MiscSpent, F=FoodLeft, G=MiscLeft, H=Net, I=Cumul
    
    week_num_cell = f'A{row}'
    
    # Food Spent Formula: SUMIFS(Dashboard!FoodCol, Dashboard!WeekCol, ThisWeekRow)
    ws_calc.write_formula(f'D{row}', f'=SUMIFS(Dashboard!C:C, Dashboard!B:B, {week_num_cell})', money_fmt)
    
    # Misc Spent Formula
    ws_calc.write_formula(f'E{row}', f'=SUMIFS(Dashboard!D:D, Dashboard!B:B, {week_num_cell})', money_fmt)
    
    # Food Left (Budget - Spent)
    ws_calc.write_formula(f'F{row}', f'=B{row}-D{row}', money_fmt)
    
    # Misc Left
    ws_calc.write_formula(f'G{row}', f'=C{row}-E{row}', money_fmt)
    
    # Net Over/Under for THIS week (Sum of Budgets - Sum of Spent)
    ws_calc.write_formula(f'H{row}', f'=(B{row}+C{row})-(D{row}+E{row})', money_fmt)
    
    # Cumulative Net
    if row == 2:
        ws_calc.write_formula(f'I{row}', f'=H{row}', money_fmt)
    else:
        ws_calc.write_formula(f'I{row}', f'=I{row-1}+H{row}', money_fmt)

writer.close()
print(f"File '{FILENAME}' generated successfully.")