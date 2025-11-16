#!/usr/bin/env python3
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

wb = Workbook()
if 'Sheet' in wb.sheetnames:
    wb.remove(wb['Sheet'])

# Import all the workout data
exec(open('/Users/olly/workplace/bigAltaTrainingPlan/workout_data.py').read())

# SHEET 1: DAILY SCHEDULE
ws_daily = wb.create_sheet("Daily Schedule", 0)
headers = ["Week", "Day", "Date", "Type", "Workout", "Target Distance (km)", "Target Vert (m)",
           "Target Time", "Details", "Actual Distance", "Actual Vert", "Actual Time", "Notes"]
ws_daily.append(headers)

header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF")
for cell in ws_daily[1]:
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center", vertical="center")

# Add all workout data
for row in ALL_WORKOUTS:
    ws_daily.append(row + ["", "", "", ""])

# Color coding
rest_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
long_fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
quality_fill = PatternFill(start_color="92D050", end_color="92D050", fill_type="solid")

for row_idx in range(2, ws_daily.max_row + 1):
    workout_type = ws_daily[f'D{row_idx}'].value
    if workout_type == "Rest" or workout_type == "Ski":
        fill = rest_fill
    elif workout_type == "Long":
        fill = long_fill
    elif workout_type == "Quality":
        fill = quality_fill
    else:
        fill = None
    
    if fill:
        for col in range(1, 14):
            ws_daily.cell(row_idx, col).fill = fill

ws_daily.column_dimensions['A'].width = 8
ws_daily.column_dimensions['B'].width = 10
ws_daily.column_dimensions['C'].width = 12
ws_daily.column_dimensions['D'].width = 12
ws_daily.column_dimensions['E'].width = 18
ws_daily.column_dimensions['F'].width = 15
ws_daily.column_dimensions['G'].width = 15
ws_daily.column_dimensions['H'].width = 15
ws_daily.column_dimensions['I'].width = 50
ws_daily.column_dimensions['J'].width = 15
ws_daily.column_dimensions['K'].width = 15
ws_daily.column_dimensions['L'].width = 15
ws_daily.column_dimensions['M'].width = 40

print(f"Daily Schedule: {len(ALL_WORKOUTS)} days added")

# Now run the weekly summary, strength, and nutrition sheets from create_excel.py
exec(open('/Users/olly/workplace/bigAltaTrainingPlan/create_excel.py').read().split('#############################################\n# SHEET 2:')[1])

wb.save('/Users/olly/workplace/bigAltaTrainingPlan/Big_Alta_Training_Plan_Updated.xlsx')
print("Complete Excel file created successfully!")
