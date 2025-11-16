#!/usr/bin/env python3
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Create workbook
wb = Workbook()

# Remove default sheet
if 'Sheet' in wb.sheetnames:
    wb.remove(wb['Sheet'])

#############################################
# SHEET 1: DAILY SCHEDULE
#############################################
ws_daily = wb.create_sheet("Daily Schedule", 0)

# Headers
headers = ["Week", "Day", "Date", "Type", "Workout", "Target Distance (km)", "Target Vert (m)",
           "Target Time", "Details", "Actual Distance", "Actual Vert", "Actual Time", "Notes"]
ws_daily.append(headers)

# Style headers
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF")
for cell in ws_daily[1]:
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center", vertical="center")

# Daily schedule data - Week 1
daily_data = [
    # Week 1
    [1, "Mon", "Nov 3", "Easy", "Recovery Run", "8-10", "0-100", "45-55min", "Easy aerobic pace. Conversational. HR Zone 2.", "", "", "", ""],
    [1, "Tue", "Nov 4", "Quality", "Tempo/Hills", "10-12", "200-400", "60-75min", "Tempo: 30-40min at half-marathon effort after 15min warmup", "", "", "", ""],
    [1, "Wed", "Nov 5", "Easy", "Recovery Run", "8-10", "0-100", "45-55min", "Easy aerobic pace. Zone 2.", "", "", "", ""],
    [1, "Thu", "Nov 6", "Easy", "Recovery Run", "10-12", "100-200", "55-65min", "Easy to moderate. Can include some rolling hills.", "", "", "", ""],
    [1, "Fri", "Nov 7", "Rest", "Rest Day", "0", "0", "0min", "Complete rest OR 20-30min walk only.", "", "", "", ""],
    [1, "Sat", "Nov 8", "Long", "Mt Washington", "15-20", "1000-1200", "4.5-5.5hr", "KEY WORKOUT: Mt Washington. Start easy, steady climb.", "10.09", "1115", "5:14", "COMPLETED - Backcountry ski"],
    [1, "Sun", "Nov 9", "Medium", "Medium-Long", "12-15", "200-400", "1.5-2hr", "Moderate effort. Back-to-back training after Mt Washington.", "", "", "", ""],

    # Week 2
    [2, "Mon", "Nov 10", "Easy", "Recovery Run", "8-10", "0-100", "45-55min", "Easy recovery after weekend. Zone 2.", "", "", "", ""],
    [2, "Tue", "Nov 11", "Quality", "Intervals", "10-12", "100-200", "60-75min", "6x5min at threshold with 2min recovery. OR 40min tempo.", "", "", "", ""],
    [2, "Wed", "Nov 12", "Easy", "Recovery Run", "10-12", "0-100", "55-65min", "Easy aerobic. Conversational.", "", "", "", ""],
    [2, "Thu", "Nov 13", "Moderate", "Moderate Run", "10-12", "100-200", "55-65min", "Moderate effort. Can push a bit but not hard.", "", "", "", ""],
    [2, "Fri", "Nov 14", "Easy", "Recovery Run", "8-10", "50-150", "45-55min", "Easy recovery before long weekend.", "", "", "", ""],
    [2, "Sat", "Nov 15", "Long", "Mt Algonquin", "20-25", "900-1100", "5-6.5hr", "KEY: Mt Algonquin. Practice fueling every 45min.", "23.94", "1056", "6:48", "COMPLETED!"],
    [2, "Sun", "Nov 16", "Rest", "Rest/Strength", "0-6", "0-50", "0-30min", "Rest OR easy 20-30min jog. Prioritize strength session.", "", "", "60min", "Strength completed!"],

    # Week 3
    [3, "Mon", "Nov 17", "Easy", "Recovery Run", "8-10", "0-100", "45-55min", "Easy recovery. Zone 2.", "", "", "", ""],
    [3, "Tue", "Nov 18", "Quality", "Tempo Run", "12-14", "100-200", "70-80min", "KEY: 40min tempo at half-marathon effort.", "", "", "", ""],
    [3, "Wed", "Nov 19", "Easy", "Recovery Run", "10-12", "50-150", "55-65min", "Easy aerobic pace.", "", "", "", ""],
    [3, "Thu", "Nov 20", "Moderate", "Moderate Run", "12-14", "150-250", "65-75min", "Moderate effort with rolling hills.", "", "", "", ""],
    [3, "Fri", "Nov 21", "Easy", "Recovery Run", "8-10", "0-100", "45-55min", "Easy shakeout before long weekend.", "", "", "", ""],
    [3, "Sat", "Nov 22", "Long", "Long Run", "25-30", "400-600", "3.5-4hr", "KEY: Build to 3.5-4 hours. Practice race nutrition.", "", "", "", ""],
    [3, "Sun", "Nov 23", "Medium", "Medium Run", "15-18", "200-350", "2-2.5hr", "Medium-long on tired legs. Ultra-specific training.", "", "", "", ""],

    # Week 4
    [4, "Mon", "Nov 24", "Easy", "Recovery Run", "10-12", "100-200", "55-65min", "Easy recovery. Thanksgiving week.", "", "", "", ""],
    [4, "Tue", "Nov 25", "Quality", "Intervals", "12-14", "150-250", "70-80min", "5x6min at threshold with 2.5min recovery.", "", "", "", ""],
    [4, "Wed", "Nov 26", "Easy", "Recovery Run", "8-10", "0-100", "45-55min", "Easy before Thanksgiving.", "", "", "", ""],
    [4, "Thu", "Nov 27", "Rest", "REST", "0", "0", "0min", "Thanksgiving - complete rest. Prep for big Friday run.", "", "", "", ""],
    [4, "Fri", "Nov 28", "Long", "Thanksgiving 40km", "40", "600-800", "5-6hr", "KEY WORKOUT: 40km race simulation. Practice fueling.", "", "", "", ""],
    [4, "Sat", "Nov 29", "Rest", "Rest/Walk", "0-5", "0", "0-30min", "Rest or very easy 20min walk. Recover from 40km.", "", "", "", ""],
    [4, "Sun", "Nov 30", "Easy", "Easy Run", "10-12", "100-200", "60-70min", "Easy aerobic run to flush legs.", "", "", "", ""],
]

# Add all daily data
for row in daily_data:
    ws_daily.append(row)

# Set column widths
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

# Color code workout types
rest_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
long_fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
quality_fill = PatternFill(start_color="92D050", end_color="92D050", fill_type="solid")

for row_idx in range(2, ws_daily.max_row + 1):
    workout_type = ws_daily[f'D{row_idx}'].value
    if workout_type == "Rest":
        for col in range(1, 14):
            ws_daily.cell(row_idx, col).fill = rest_fill
    elif workout_type == "Long":
        for col in range(1, 14):
            ws_daily.cell(row_idx, col).fill = long_fill
    elif workout_type == "Quality":
        for col in range(1, 14):
            ws_daily.cell(row_idx, col).fill = quality_fill

#############################################
# SHEET 2: WEEKLY SUMMARY
#############################################
ws_weekly = wb.create_sheet("Weekly Summary", 1)

# Headers for weekly summary
weekly_headers = ["Week", "Date Range", "Phase", "Mileage Target (km)", "Vert Target (m)",
                  "Time Target (hrs)", "Actual Mileage", "Actual Vert", "Actual Time",
                  "Key Workouts", "Notes"]
ws_weekly.append(weekly_headers)

# Style headers
for cell in ws_weekly[1]:
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center", vertical="center")

# Weekly summary data
weekly_data = [
    [1, "Nov 3-9", "Base Building (East Coast)", "70-90", "2000-2500", "10-13", "", "", "", "Sat: Mt Washington", "✓ Completed"],
    [2, "Nov 10-16", "Base Building (East Coast)", "70-90", "2000-2500", "10-13", "", "", "", "Sat: Mt Algonquin", "✓ Completed"],
    [3, "Nov 17-23", "Base Building (East Coast)", "80-100", "2500-3000", "12-15", "", "", "", "Tue: Tempo | Sat: Long 3.5-4hr", "In Progress"],
    [4, "Nov 24-30", "Base Building (East Coast)", "90-100", "2500-3000", "13-15", "", "", "", "Fri: Thanksgiving 40km", ""],
    [5, "Dec 1-7", "Base Building (Seattle)", "90-110", "2500-3500", "14-17", "", "", "", "Tue: Queen Anne hills | Sat: Tiger", ""],
    [6, "Dec 8-14", "Base Building (Seattle)", "100-110", "3000-3500", "15-18", "", "", "", "Sat: Long 5-6hr", ""],
    [7, "Dec 15-21", "Base Building (Seattle)", "100-110", "3500-4000", "16-19", "", "", "", "Sat: Long 6-7hr", ""],
    [8, "Dec 22-28", "Base (Recovery)", "60-80", "1500-2500", "9-12", "", "", "", "Christmas recovery week", ""],
    [9, "Dec 29-Jan 4", "Volume Build", "110-130", "3500-5000", "17-20", "", "", "", "Sat: Long 6.5-7.5hr", ""],
    [10, "Jan 5-11", "Volume Build", "120-130", "4000-5000", "18-21", "", "", "", "Sat: Long 7-8hr", ""],
    [11, "Jan 12-18", "Volume Build", "125-135", "4500-5500", "19-22", "", "", "", "Sat: Long 7.5-8.5hr", ""],
    [12, "Jan 19-25", "Volume Build", "130-140", "5000-6000", "20-23", "", "", "", "Sat: Long 8-9hr", ""],
    [13, "Jan 26-Feb 1", "Volume Build (PEAK)", "130-145", "5500-6500", "21-24", "", "", "", "Sat: PEAK 8-9hr | Sun: 4.5-5hr", ""],
    [14, "Feb 2-7", "Volume (Recovery)", "80-90", "2000-2500", "12-15", "", "", "", "Recovery after peak", ""],
    [15, "Feb 8-14", "Race-Specific", "120-130", "4500-5500", "18-21", "", "", "", "Tue: Race-pace climbing", ""],
    [16, "Feb 15-21", "Race-Specific", "120-135", "5000-6000", "18-22", "", "", "", "Sat: PEAK LONG RUN 70-75km", ""],
    [17, "Feb 22-28", "Race-Specific", "110-120", "4000-5000", "16-19", "", "", "", "Final race-specific", ""],
    [18, "Mar 1-7", "Taper (Active)", "Ski", "Ski", "Ski", "", "", "", "7-day ski traverse", ""],
    [19, "Mar 8-14", "Deep Taper", "50-60", "1200-1500", "7-9", "", "", "", "Shed fatigue", ""],
    [20, "Mar 15-21", "Race Week", "25-30", "300-500", "4-5", "", "", "", "RACE DAY: March 21!", ""],
]

for row in weekly_data:
    ws_weekly.append(row)

# Set column widths
ws_weekly.column_dimensions['A'].width = 8
ws_weekly.column_dimensions['B'].width = 15
ws_weekly.column_dimensions['C'].width = 25
ws_weekly.column_dimensions['D'].width = 18
ws_weekly.column_dimensions['E'].width = 18
ws_weekly.column_dimensions['F'].width = 18
ws_weekly.column_dimensions['G'].width = 18
ws_weekly.column_dimensions['H'].width = 15
ws_weekly.column_dimensions['I'].width = 15
ws_weekly.column_dimensions['J'].width = 35
ws_weekly.column_dimensions['K'].width = 30

# Color code phases
base_fill = PatternFill(start_color="B4C7E7", end_color="B4C7E7", fill_type="solid")
volume_fill = PatternFill(start_color="F8CBAD", end_color="F8CBAD", fill_type="solid")
race_fill = PatternFill(start_color="C6E0B4", end_color="C6E0B4", fill_type="solid")
taper_fill = PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid")

for row_idx in range(2, ws_weekly.max_row + 1):
    phase = ws_weekly[f'C{row_idx}'].value
    if "Base" in phase:
        fill = base_fill
    elif "Volume" in phase:
        fill = volume_fill
    elif "Race-Specific" in phase:
        fill = race_fill
    elif "Taper" in phase or "Race Week" in phase:
        fill = taper_fill
    else:
        fill = None

    if fill:
        for col in range(1, 12):
            ws_weekly.cell(row_idx, col).fill = fill

#############################################
# SHEET 3: STRENGTH TRAINING
#############################################
ws_strength = wb.create_sheet("Strength Training", 2)

# Title
ws_strength.merge_cells('A1:E1')
ws_strength['A1'] = "STRENGTH TRAINING PROGRAM - 20 WEEKS"
ws_strength['A1'].font = Font(bold=True, size=14)
ws_strength['A1'].alignment = Alignment(horizontal="center")

# Weekly schedule headers
ws_strength.append([])
ws_strength.append(["Week", "Date Range", "Phase", "Sessions", "Notes"])
for cell in ws_strength[3]:
    cell.fill = header_fill
    cell.font = header_font

# Strength schedule
strength_schedule = [
    [1, "Nov 3-9", "Base", "2x: A + B", "Establish form, 25lb DBs"],
    [2, "Nov 10-16", "Base", "2x: A + C", "Continue building patterns"],
    [3, "Nov 17-23", "Base", "2x: B + C", "Introduce heavy compounds"],
    [4, "Nov 24-30", "Base", "2x: A + B", "Maintain despite holiday"],
    [5, "Dec 1-7", "Base", "2x: A + C", "Begin 27-30lb DBs"],
    [6, "Dec 8-14", "Base", "2x: B + C", "Progress weights"],
    [7, "Dec 15-21", "Base", "2x: A + B", "30lb DBs on main lifts"],
    [8, "Dec 22-28", "Recovery", "1x: C only", "Christmas recovery, 2 rounds"],
    [9, "Dec 29-Jan 4", "Volume", "2x: A + B", "Maintain 30lb"],
    [10, "Jan 5-11", "Volume", "2x: A + C", "Volume phase"],
    [11, "Jan 12-18", "Volume", "2x: B + C", "Consider 3x if feeling good"],
    [12, "Jan 19-25", "Volume", "2x: A + B", "32-35lb DBs if ready"],
    [13, "Jan 26-Feb 1", "PEAK", "2x: A + B", "Lighter - 30lb DBs, maintenance"],
    [14, "Feb 2-7", "Recovery", "1x: C only", "Light work, 2 rounds"],
    [15, "Feb 8-14", "Race-Specific", "1-2x: C or A", "Reduce volume"],
    [16, "Feb 15-21", "Race-Specific", "1x: C", "Peak long run week - minimal"],
    [17, "Feb 22-28", "Race-Specific", "1x: A", "Light maintenance, 2 rounds"],
    [18, "Mar 1-7", "Taper", "0x", "Ski traverse - no gym"],
    [19, "Mar 8-14", "Taper", "0-1x: C", "Optional, bodyweight only"],
    [20, "Mar 15-21", "Race Week", "0x", "No strength - race prep"],
]

for row in strength_schedule:
    ws_strength.append(row)

# Session details
ws_strength.append([])
ws_strength.append([])
ws_strength.append(["SESSION DETAILS"])
ws_strength[f'A{len(strength_schedule) + 6}'].font = Font(bold=True, size=12)

ws_strength.append([])
ws_strength.append(["SESSION A: Lower Body + Core (50-60 min)"])
ws_strength[f'A{len(strength_schedule) + 8}'].font = Font(bold=True)

session_a = [
    ["", "CORE CIRCUIT (3 rounds):"],
    ["", "- Dead bugs: 10-12 each side"],
    ["", "- Bird dog: 8-10 each side (3-sec holds)"],
    ["", "- Strict sit-ups: 12-15"],
    ["", "- Hanging leg raises: 8-10"],
    ["", "- Side plank: 30-40 sec each"],
    ["", ""],
    ["", "MAIN STRENGTH (3 rounds):"],
    ["", "- Bulgarian split squats: 8-10 each leg (25-30lb → 35lb)"],
    ["", "- Single-leg RDLs: 8-10 each leg (20-25lb)"],
    ["", "- Box step-ups: 10-12 each leg (20-25lb)"],
    ["", "- Pull-ups: 5-8 reps"],
    ["", "- Nordic hamstring curls: 5-8 reps"],
    ["", ""],
    ["", "HIP HEALTH (2 rounds):"],
    ["", "- Clamshells (banded): 20 each"],
    ["", "- Lateral band walks: 20 steps each direction"],
    ["", "- Copenhagen planks: 15-20 sec each"],
    ["", "- 90/90 hip stretch: 30 sec each"],
]

for row in session_a:
    ws_strength.append(row)

ws_strength.append([])
ws_strength.append(["SESSION B: Heavy Compounds + Core (55-65 min)"])
ws_strength[f'A{len(strength_schedule) + len(session_a) + 10}'].font = Font(bold=True)

session_b = [
    ["", "WARM-UP (10 min):"],
    ["", "- Pull-up bar hangs: 3x20-30 sec"],
    ["", "- Scapular pulls: 2x8"],
    ["", "- Cat-cow: 10 reps"],
    ["", "- World's greatest stretch: 5 each side"],
    ["", ""],
    ["", "MAIN LIFTS (3 rounds, 3min rest):"],
    ["", "- Front squats or goblet squats: 5-8 reps (115lb or 50-60lb DB)"],
    ["", "- Deadlifts or single-leg RDLs: 5-8 reps (135lb or 40-50lb DBs)"],
    ["", "- Split squats: 8-10 each leg (30-35lb DBs)"],
    ["", ""],
    ["", "CORE ENDURANCE (3 rounds):"],
    ["", "- Plank: 60-90 sec"],
    ["", "- Windshield wipers: 10-12 total"],
    ["", "- Kayaker twists: 20 total"],
    ["", "- L-sit holds: 10-15 sec"],
    ["", ""],
    ["", "SUPPLEMENTAL (3 rounds):"],
    ["", "- Three-point plank: 15 sec each"],
    ["", "- Super push-ups: 8-10"],
    ["", "- Bridge holds: 30 sec"],
    ["", "- Turkish get-ups: 3-4 each side (25lb)"],
]

for row in session_b:
    ws_strength.append(row)

ws_strength.append([])
ws_strength.append(["SESSION C: Functional Runner (45-55 min)"])
ws_strength[f'A{len(strength_schedule) + len(session_a) + len(session_b) + 12}'].font = Font(bold=True)

session_c = [
    ["", "WARM-UP:"],
    ["", "- Trunk flex/rotate: 10 reps"],
    ["", "- Calf rocker: 10 reps"],
    ["", "- Leg swings: 10 each direction"],
    ["", "- Jumping jacks: 10 reps"],
    ["", "- Diagonal hops: 10 reps"],
    ["", "- Running in place: 3x(20 sec easy + 10 sec high knees)"],
    ["", ""],
    ["", "MAIN CIRCUIT (3 rounds, 15 sec rest):"],
    ["", "- Compass points: 4 touches each leg"],
    ["", "- Supine leg raises: 20 reps"],
    ["", "- Lunges: 10 each leg"],
    ["", "- Windshield wipers: 10 total"],
    ["", "- Single-leg deadlifts: 10 each leg"],
    ["", "- Saw plank: 10 reps"],
    ["", "- Split jump squats: 10 each leg"],
    ["", ""],
    ["", "GLUTE MED (4 rounds):"],
    ["", "- Prone glute med activation: Max hold (30-45 sec)"],
    ["", "- Hip hitch: 15 each leg"],
    ["", "- Knee stability with band: 15 each leg"],
    ["", ""],
    ["", "COOL-DOWN:"],
    ["", "- Calf stretch: 30 sec each"],
    ["", "- Hamstring stretch: 30 sec each"],
    ["", "- Hip flexor stretch: 30 sec each"],
    ["", "- Pigeon pose: 45 sec each"],
]

for row in session_c:
    ws_strength.append(row)

# Set column widths
ws_strength.column_dimensions['A'].width = 8
ws_strength.column_dimensions['B'].width = 60
ws_strength.column_dimensions['C'].width = 15
ws_strength.column_dimensions['D'].width = 20
ws_strength.column_dimensions['E'].width = 30

#############################################
# SHEET 4: NUTRITION
#############################################
ws_nutrition = wb.create_sheet("Nutrition", 3)

# Title
ws_nutrition.merge_cells('A1:D1')
ws_nutrition['A1'] = "VEGETARIAN NUTRITION STRATEGY"
ws_nutrition['A1'].font = Font(bold=True, size=14)
ws_nutrition['A1'].alignment = Alignment(horizontal="center")

ws_nutrition.append([])
ws_nutrition.append(["SUNDAY MEAL PREP (2.5-3 hours)"])
ws_nutrition['A3'].font = Font(bold=True, size=12)

prep_data = [
    [""],
    ["COMPLEX CARBS:"],
    ["- Cook 4 cups sweet potatoes (cubed, roasted)"],
    ["- Cook 4 cups quinoa"],
    ["- Cook 4 cups brown rice"],
    ["- Store in glass containers (lasts 5-6 days)"],
    [""],
    ["PROTEIN PREP:"],
    ["- Hard boil 15 eggs"],
    ["- Marinate and bake 4 blocks tofu (3 flavors)"],
    ["- Portion goat cheese (30g servings)"],
    [""],
    ["VEGETABLES:"],
    ["- Roast: broccoli, peppers, Brussels sprouts, carrots"],
    ["- Steam: kale, spinach"],
    ["- Chop raw veggies for snacking"],
    [""],
    ["READY-TO-GRAB:"],
    ["- Portion trail mix (50g bags)"],
    ["- Buy avocados at different ripeness"],
    ["- Stock energy bars"],
    ["- Fruit: bananas, apples, berries"],
]

for row in prep_data:
    ws_nutrition.append(row)

ws_nutrition.append([])
ws_nutrition.append(["DAILY EATING STRUCTURE"])
ws_nutrition[f'A{len(prep_data) + 5}'].font = Font(bold=True, size=12)

daily_eating = [
    [""],
    ["BASE PHASE (70-100km weeks) - 3,200-3,600 calories/day"],
    [""],
    ["Pre-Run:", "Banana + almond butter (200 cal)"],
    ["", "OR Oatmeal + banana + hemp seeds + almond butter (600 cal)"],
    [""],
    ["Post-Run (within 30min):", "2 eggs + sweet potato + avocado + toast + spinach (600-700 cal)"],
    ["", "CRITICAL for adaptation!"],
    [""],
    ["Mid-Morning:", "Greek yogurt + berries + granola (350 cal)"],
    [""],
    ["Lunch (BIGGEST MEAL):", "Quinoa bowl: quinoa, veggies, tofu, goat cheese, tahini (800-900 cal)"],
    [""],
    ["Afternoon:", "Trail mix OR apple + peanut butter (250 cal)"],
    [""],
    ["Dinner:", "Brown rice + stir-fried tofu + vegetables + olive oil (700-800 cal)"],
    [""],
    ["Evening (if needed):", "Protein smoothie (300 cal)"],
    [""],
    ["TOTAL:", "~3,500 calories"],
]

for row in daily_eating:
    ws_nutrition.append(row)

ws_nutrition.append([])
ws_nutrition.append(["CALORIE TARGETS BY PHASE"])
ws_nutrition[f'A{len(prep_data) + len(daily_eating) + 7}'].font = Font(bold=True, size=12)

calorie_targets = [
    [""],
    ["Phase", "Weekly km", "Daily Calories", "Carbs (g/kg)", "Protein (g/kg)"],
    ["Base (70-100km)", "70-100", "3,200-3,600", "6-7", "1.8-2.0"],
    ["Volume (110-130km)", "110-130", "4,000-4,500", "7-8", "2.0-2.2"],
    ["Peak (130-140km)", "130-140", "4,500-4,800", "8-9", "2.2-2.4"],
    ["Race-Specific", "110-130", "3,800-4,200", "7-8", "2.0-2.2"],
    ["Taper", "50-80", "2,800-3,200", "5-6", "1.6-1.8"],
]

for row in calorie_targets:
    ws_nutrition.append(row)

# Style calorie table header
table_start = len(prep_data) + len(daily_eating) + 9
for col in range(1, 6):
    cell = ws_nutrition.cell(table_start, col)
    cell.fill = header_fill
    cell.font = header_font

ws_nutrition.append([])
ws_nutrition.append(["RACE DAY NUTRITION"])
ws_nutrition[f'A{len(prep_data) + len(daily_eating) + len(calorie_targets) + 9}'].font = Font(bold=True, size=12)

race_nutrition = [
    [""],
    ["Night Before:", "Pasta with marinara OR rice bowl with tofu"],
    ["", "Moderate protein, low fiber, early dinner (6-7pm)"],
    [""],
    ["Race Morning (3-4hr before):", "Oatmeal + banana + honey + almond butter (600 cal)"],
    ["", "OR Bagel + peanut butter + banana (600 cal)"],
    ["", "Coffee if you normally drink it"],
    [""],
    ["During Race (250-300 cal/hour):", ""],
    ["Hours 0-2:", "Start fueling at 30-45min. Gel every 45min."],
    ["Hours 2-4:", "Gel every 45min. Add real food at aid stations."],
    ["Hours 4-6:", "Continue gels. Add caffeinated gel at hour 5."],
    ["Hours 6-8:", "Gel every 45min. Another caffeinated gel at hour 7."],
    ["Hours 8-10:", "Caffeine as needed. Coke at aid stations."],
    [""],
    ["What to Carry:", "6-8 gels, 2 soft flasks with Tailwind, salt tabs"],
    [""],
    ["Aid Station Strategy:", "Quick in/out (<2 min). Grab water + electrolyte."],
    ["", "Top off bottles. Grab banana or potato. Keep moving."],
]

for row in race_nutrition:
    ws_nutrition.append(row)

ws_nutrition.append([])
ws_nutrition.append(["ANTI-INFLAMMATORY FOODS (Hip Health)"])
ws_nutrition[f'A{len(prep_data) + len(daily_eating) + len(calorie_targets) + len(race_nutrition) + 11}'].font = Font(bold=True, size=12)

anti_inflam = [
    [""],
    ["DAILY NON-NEGOTIABLES:"],
    ["✓ Turmeric (1,000mg curcumin supplement)"],
    ["✓ Ginger tea (1-2 cups)"],
    ["✓ Berries (blueberries or strawberries daily)"],
    ["✓ Leafy greens (spinach or kale in 2+ meals)"],
    ["✓ Omega-3 (algae-based supplement 1,000mg EPA/DHA)"],
    ["✓ Walnuts (handful daily)"],
    [""],
    ["MINIMIZE:"],
    ["✗ Processed foods"],
    ["✗ Added sugars"],
    ["✗ Alcohol (especially during peak training Weeks 9-16)"],
    ["✗ Inflammatory oils"],
]

for row in anti_inflam:
    ws_nutrition.append(row)

# Set column widths
ws_nutrition.column_dimensions['A'].width = 30
ws_nutrition.column_dimensions['B'].width = 50
ws_nutrition.column_dimensions['C'].width = 20
ws_nutrition.column_dimensions['D'].width = 15

#############################################
# Save workbook
#############################################
wb.save('/Users/olly/workplace/bigAltaTrainingPlan/Big_Alta_Training_Plan_Updated.xlsx')
print("Excel file created successfully: Big_Alta_Training_Plan_Updated.xlsx")
