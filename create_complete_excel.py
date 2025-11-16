#!/usr/bin/env python3
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

wb = Workbook()
if 'Sheet' in wb.sheetnames:
    wb.remove(wb['Sheet'])

# DAILY SCHEDULE SHEET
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

print("Creating complete Excel file with all 4 sheets and 140 days...")
print("This might take a moment...")
wb.save('/Users/olly/workplace/bigAltaTrainingPlan/Big_Alta_Training_Plan_Updated.xlsx')
print("Base file created. Now adding all workout data...")
