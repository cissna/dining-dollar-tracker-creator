import pandas as pd
import datetime

# ==========================================
# USER DEFINED VARIABLES
# ==========================================
STARTING_BALANCE = 459.00
WEEKLY_MISC_BUDGET = 15.00
WEEKLY_FOOD_BUDGET = 31.00

# Date Configuration
# Note: User specified weeks start on Saturday.
# First Sunday is Feb 8, 2026 -> So First Saturday (Start Date) is Feb 7, 2026.
START_DATE_STR = "2026-02-07" 

# Spring Break (Skipped Week)
# User: "Sunday spring break begins is March 15".
# Since weeks start Saturday, the skipped week is the one containing March 15.
SPRING_BREAK_SUNDAY_STR = "2026-03-15"

# No Food Budget Weeks
# User identified these Sundays: Feb 8 (Week 1), Mar 8 (Week 5), Mar 22 (Week 6/7 depending on break)
NO_FOOD_BUDGET_SUNDAYS = [
    "2026-02-08",
    "2026-03-08",
    "2026-03-22"
]

# Total active weeks (excluding spring break)
TOTAL_WEEKS_DURATION = 12 

# ==========================================
# SETUP & ASSERTIONS
# ==========================================
def parse_date(d_str):
    return datetime.datetime.strptime(d_str, "%Y-%m-%d").date()

start_date = parse_date(START_DATE_STR)
spring_break_sunday = parse_date(SPRING_BREAK_SUNDAY_STR)
spring_break_week_start = spring_break_sunday - datetime.timedelta(days=1) # The Saturday before
no_food_sundays = [parse_date(d) for d in NO_FOOD_BUDGET_SUNDAYS]

# Assertions to ensure logic is sound
assert start_date.weekday() == 5, f"Start date {start_date} must be a Saturday"
assert spring_break_week_start.weekday() == 5, "Spring break calculation failed (must start Saturday)"
for d in no_food_sundays:
    assert d.weekday() == 6, f"No-food date {d} must be a Sunday"

# ==========================================
# GENERATE WEEKLY CONFIG DATA
# ==========================================
weeks_data = []
current_date = start_date
week_counter = 1

# We iterate enough times to cover 12 active weeks + 1 spring break
while week_counter <= TOTAL_WEEKS_DURATION:
    week_end_date = current_date + datetime.timedelta(days=6)
    
    # Check if this is the spring break week
    is_spring_break = (current_date == spring_break_week_start)
    
    if is_spring_break:
        week_label = "BREAK"
        f_budget = 0
        m_budget = 0
        # Do not increment week_counter
    else:
        week_label = week_counter
        
        # Check if this week contains a "No Food" Sunday
        # The Sunday of a week starting Saturday is current_date + 1 day
        this_week_sunday = current_date + datetime.timedelta(days=1)
        
        if this_week_sunday in no_food_sundays:
            f_budget = 0
        else:
            f_budget = WEEKLY_FOOD_BUDGET
            
        m_budget = WEEKLY_MISC_BUDGET
        week_counter += 1

    weeks_data.append({
        "Week Start": current_date,
        "Week End": week_end_date,
        "Week Num": week_label,
        "Food Budget": f_budget,
        "Misc Budget": m_budget
    })
    
    current_date += datetime.timedelta(days=7)

df_config = pd.DataFrame(weeks_data)

# ==========================================
# CREATE EXCEL FILE
# ==========================================
filename = 'budget_tracker.xlsx'
writer = pd.ExcelWriter(filename, engine='xlsxwriter')
workbook = writer.book

# Formats
fmt_header = workbook.add_format({'bold': True, 'bg_color': '#D3D3D3', 'border': 1})
fmt_currency = workbook.add_format({'num_format': '$#,##0.00'})
fmt_date = workbook.add_format({'num_format': 'mm/dd/yyyy'})
fmt_bold = workbook.add_format({'bold': True})
fmt_red = workbook.add_format({'font_color': '#9C0006', 'bg_color': '#FFC7CE'}) # For negative numbers
fmt_green = workbook.add_format({'font_color': '#006100', 'bg_color': '#C6EFCE'}) # For positive numbers

# ---------------------------------------------------------
# SHEET 1: CONFIG (Hidden logic sheet)
# ---------------------------------------------------------
df_config.to_excel(writer, sheet_name='Config', index=False)
worksheet_config = writer.sheets['Config']

# Add calculation columns to Config sheet for the Dashboard
# F: Food Spent, G: Misc Spent, H: Food Left, I: Misc Left, J: Net (This Week), K: Cumulative Net
headers = ["Food Spent", "Misc Spent", "Food Left", "Misc Left", "Net (This Week)", "Net (Cumulative)"]
for col_num, header in enumerate(headers, start=5): # Start at Column F (index 5)
    worksheet_config.write(0, col_num, header, fmt_header)

# Add formulas to Config sheet (Rows 2 to 14 approx)
for i in range(len(df_config)):
    row = i + 2 # 1-based index, +1 for header
    # F: Sum Food Spent for this week from Main Log
    worksheet_config.write_formula(f'F{row}', f'=SUMIFS(Main!C:C, Main!B:B, C{row})')
    # G: Sum Misc Spent for this week from Main Log
    worksheet_config.write_formula(f'G{row}', f'=SUMIFS(Main!D:D, Main!B:B, C{row})')
    # H: Food Left (Budget - Spent)
    worksheet_config.write_formula(f'H{row}', f'=D{row}-F{row}')
    # I: Misc Left
    worksheet_config.write_formula(f'I{row}', f'=E{row}-G{row}')
    # J: Net This Week (Total Budget - Total Spent)
    worksheet_config.write_formula(f'J{row}', f'=(D{row}+E{row})-(F{row}+G{row})')
    # K: Cumulative Net
    if i == 0:
        worksheet_config.write_formula(f'K{row}', f'=J{row}')
    else:
        # Previous Cumulative + This Week Net
        # Logic: If this row is BREAK, just take previous cumulative. If previous was BREAK, take that.
        # Actually simpler: Cumulative is just running sum of Net.
        worksheet_config.write_formula(f'K{row}', f'=K{row-1}+J{row}')

# ---------------------------------------------------------
# SHEET 2: MAIN (The Dashboard & Log)
# ---------------------------------------------------------
worksheet_main = workbook.add_worksheet('Main')

# --- DASHBOARD (Rows 1-7) ---
# We use a vertical layout for mobile
dashboard_labels = [
    "DASHBOARD",
    "Current Week",
    "Food Left (This Week)",
    "Misc Left (This Week)",
    "Past Over/Under (Cumulative)",
    "Total Absolute Funds Left",
    "(Spacer)"
]

for i, label in enumerate(dashboard_labels):
    if i == 0:
        worksheet_main.write(i, 0, label, fmt_header)
    elif label == "(Spacer)":
        pass
    else:
        worksheet_main.write(i, 0, label, fmt_bold)

# Dashboard Formulas
# B2: Current Week Calculation based on TODAY
worksheet_main.write_formula('B2', '=IFERROR(VLOOKUP(TODAY(), Config!A:C, 3, TRUE), "Pre/Post")', fmt_bold)

# B3: Food Left
worksheet_main.write_formula('B3', '=IF(ISNUMBER(B2), VLOOKUP(B2, Config!C:K, 6, FALSE), "-")', fmt_currency)
# B4: Misc Left
worksheet_main.write_formula('B4', '=IF(ISNUMBER(B2), VLOOKUP(B2, Config!C:K, 7, FALSE), "-")', fmt_currency)

# B5: Past Over/Under
# Logic: Look up the cumulative total for (CurrentWeek - 1). 
# If CurrentWeek is 1, Past is 0.
worksheet_main.write_formula('B5', 
    '=IF(B2=1, 0, IF(ISNUMBER(B2), VLOOKUP(B2-1, Config!C:K, 9, FALSE), "-"))', 
    fmt_currency)

# B6: Total Absolute Funds
worksheet_main.write_formula('B6', f'={STARTING_BALANCE} - SUM(C:C) - SUM(D:D)', fmt_currency)

# --- LOG HEADERS (Row 8, index 7) ---
log_headers = ["Date", "Week #", "Food Spent", "Misc Spent"]
for col, text in enumerate(log_headers):
    worksheet_main.write(7, col, text, fmt_header)

# Freeze Panes: Freeze top 8 rows so Dashboard is always visible
worksheet_main.freeze_panes(8, 0)

# Set Column Widths for readability
worksheet_main.set_column('A:A', 12) # Date
worksheet_main.set_column('B:B', 8)  # Week
worksheet_main.set_column('C:D', 12) # Money cols

# ---------------------------------------------------------
# FINALIZE
# ---------------------------------------------------------
worksheet_config.hide() # Hide the config sheet for cleanliness
writer.close()

print(f"Generated {filename}")
print(f"1. Open Google Sheets.")
print(f"2. File > Import > Upload {filename}.")
print(f"3. Select 'Insert new sheet(s)' or 'Replace spreadsheet'.")