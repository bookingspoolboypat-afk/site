"""Builds Route-Planner-Weekly-Schedule.xlsx into files/."""
import sys, pathlib, datetime
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1] / "_build"))
from helpers import *  # noqa

OUT = pathlib.Path(__file__).resolve().parent / "files"
OUT.mkdir(exist_ok=True)

RED = PatternFill(start_color="F8B4B4", end_color="F8B4B4", fill_type="solid")
AMBER = PatternFill(start_color="FDE68A", end_color="FDE68A", fill_type="solid")
TEALISH = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
F_RED = Font(name="Calibri", size=11, bold=True, color="991B1B")

CL_FIRST, CL_LAST = 6, 155          # Customer List data rows (150 rows)
CL = "'Customer List'!"
DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]
DAYCOLS = ["B", "C", "D", "E", "F", "G"]


def range_dv(ws, rng, ref):
    dv = DataValidation(type="list", formula1=ref, allow_blank=True)
    ws.add_data_validation(dv); dv.add(rng)


def cf(ws, rng, formula, fill, font=None):
    ws.conditional_formatting.add(rng, FormulaRule(formula=[formula], fill=fill, font=font))


def print_setup(ws, landscape=True, area=None, titles=None):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    if area: ws.print_area = area
    if titles: ws.print_title_rows = titles


def section(ws, ref, text):
    c = ws[ref]; c.value = text; c.font = Font(name="Calibri", size=12, bold=True, color=TEAL)


wb = Workbook()
start_here_sheet(wb, "Route Planner & Weekly Schedule", steps=[
    "Settings: enter your techs (up to 6) with start time, hours available, max stops per day, hourly cost and truck cost. Rename the service days and zones A–F to match your town.",
    "Customer List: one row per customer. Zone, Service day, Tech and Frequency are dropdowns. Enter minutes on site and the monthly rate. Set Active to N to pause a customer without deleting them.",
    "Weekly Board: stops, hours, capacity used and revenue for every tech on every day. Red = over capacity, yellow = 85%+. Move customers between days and techs until the reds clear.",
    "Zone Summary: see which zones are visited on which days. A zone that shows up on 3+ days means a tech is criss-crossing town — regroup those customers onto one or two days.",
    "Day Sheets: pick a day and a tech, then print. It pulls every stop for that route with address, gate code, minutes and notes, plus a box to check off and space for readings.",
    "Profit per Route Day: revenue vs. labor, truck and chemical cost for every tech-day, so you can see which routes actually make money and which need a price bump or a tighter route.",
], tips=[
    "Replace the 25 example customers with your own; the example rows are just there so you can see how the board fills in.",
    "Route order (Customer List, column O) is optional. Leave it blank and the day sheet lists stops in the order you typed them; number the stops 1, 2, 3… to print them in driving order.",
    "Biweekly and monthly customers are counted on every week's board. That is on purpose: it shows the worst-case week so you never over-book a tech.",
    "Leave 'Minutes on site' blank and the tool uses the default from Settings. Set it per customer for big pools, long drives or extra services.",
    "Only blue cells are meant to be edited. Grey cells are formulas — if you overwrite one by accident, undo (Ctrl+Z).",
])

# ------------------------------------------------------------------ Settings
ws = wb.create_sheet("Settings")
title_block(ws, "Settings", "Set up techs, defaults, service days and zones once. Every other sheet reads from here.", 6)
section(ws, "A4", "1. Your techs (up to 6)")
header_row(ws, 5, ["Tech name", "Start time", "Hours available / day", "Max stops / day", "Hourly cost (wage + taxes)", "Truck & fuel cost / route day"])
techs = [("Mike R.", datetime.time(7, 0), 9, 16, 26, 38),
         ("Dana K.", datetime.time(8, 0), 4, 4, 20, 25)]
for i in range(6):
    r = 6 + i
    t = techs[i] if i < len(techs) else ("", None, None, None, None, None)
    input_cell(ws, f"A{r}", t[0]); input_cell(ws, f"B{r}", t[1], "h:mm AM/PM")
    input_cell(ws, f"C{r}", t[2], NUM1); input_cell(ws, f"D{r}", t[3], "0")
    input_cell(ws, f"E{r}", t[4], MONEY); input_cell(ws, f"F{r}", t[5], MONEY)
note(ws, "A12", "Hourly cost = wage plus payroll taxes and comp (roughly wage × 1.2). Truck & fuel is what one route day costs you in fuel, wear and insurance.")

section(ws, "A13", "2. Route defaults")
label(ws, "A14", "Default minutes on site per stop"); input_cell(ws, "B14", 25, "0", "Used when a customer's 'Minutes on site' is blank.")
label(ws, "A15", "Drive minutes between stops (average)"); input_cell(ws, "B15", 12, "0")
label(ws, "A16", "Materials / chemicals per stop ($)"); input_cell(ws, "B16", 4.5, MONEY, "Average chemical or material cost per visit. Used on the Profit sheet.")

section(ws, "A18", "3. Frequency → visits per month")
header_row(ws, 19, ["Frequency", "Visits / month"])
for i, (f, v) in enumerate([("Weekly", 4.33), ("Biweekly", 2.17), ("Monthly", 1)]):
    input_cell(ws, f"A{20 + i}", f); input_cell(ws, f"B{20 + i}", v, "0.00")
note(ws, "C20", "Revenue per visit = monthly rate ÷ visits per month.")

section(ws, "A24", "4. Service days"); header_row(ws, 25, ["Day"])
for i, d in enumerate(DAYS): input_cell(ws, f"A{26 + i}", d)
section(ws, "D24", "5. Zones"); header_row(ws, 25, ["Zone", "Area / neighborhood"], start_col=4)
zones = [("A", "Northeast – Lakewood Ranch"), ("B", "North – University Park"), ("C", "Downtown / Bayfront"),
         ("D", "West – Siesta Key"), ("E", "South – Palmer Ranch"), ("F", "East – Fruitville")]
for i, (z, d) in enumerate(zones):
    input_cell(ws, f"D{26 + i}", z); input_cell(ws, f"E{26 + i}", d)
legend(ws, 33)
set_widths(ws, {"A": 36, "B": 14, "C": 20, "D": 16, "E": 28, "F": 28})
print_setup(ws, landscape=False)

# ------------------------------------------------------------- Customer List
ws = wb.create_sheet("Customer List")
title_block(ws, "Customer List", "One row per customer. Zone, Service day, Tech and Frequency are dropdowns from Settings. Columns P–S are calculated — leave them alone.", 12)
label(ws, "A3", "Active customers:", bold=True); calc_cell(ws, "B3", f'=COUNTIF($N${CL_FIRST}:$N${CL_LAST},"Y")', "0", bold=True)
label(ws, "C3", "Monthly recurring revenue:", bold=True); calc_cell(ws, "D3", f'=SUMIF($N${CL_FIRST}:$N${CL_LAST},"Y",$K${CL_FIRST}:$K${CL_LAST})', MONEY0, bold=True)
legend(ws, 3, col=6)
header_row(ws, 5, ["No.", "Customer", "Address", "City", "Zip", "Zone", "Service day", "Tech", "Frequency",
                   "Minutes on site", "Monthly rate", "Gate code", "Notes", "Active (Y/N)", "Route order (optional)",
                   "Rev / visit", "Weekly rev", "Sort key", "Day sheet #"])
customers = [
    # name, address, city, zip, zone, day, tech, freq, minutes, rate, gate, notes, active, order
    ("Anderson, Paul", "4120 Lakeview Terrace", "Bradenton", 34211, "A", "Monday", "Mike R.", "Weekly", 25, 165, "4410#", "Salt system – check cell monthly", "Y", 1),
    ("Chen, Rebecca", "6377 Marsh Hawk Ct", "Bradenton", 34211, "A", "Monday", "Mike R.", "Weekly", 30, 185, "", "Screen enclosure – use side gate", "Y", 2),
    ("Whitfield, Tom & Ann", "14022 Nighthawk Terrace", "Bradenton", 34202, "A", "Monday", "Mike R.", "Weekly", 20, 150, "1915#", "", "Y", 3),
    ("Turner, Hank", "13005 Rinella St", "Bradenton", 34211, "A", "Monday", "Mike R.", "Weekly", 25, 170, "", "", "Y", 4),
    ("Espinoza, Luis", "15210 Castle Park Terrace", "Bradenton", 34202, "A", "Monday", "Mike R.", "Biweekly", 25, 110, "", "Every other Monday", "Y", 5),
    ("Patel, Sunil", "7310 Greystone St", "Sarasota", 34243, "B", "Monday", "Mike R.", "Weekly", 30, 175, "", "Dog in yard – text before arrival", "Y", 6),
    ("Baxter, Lorraine", "7855 Bergamo Ave", "Sarasota", 34243, "B", "Monday", "Mike R.", "Weekly", 25, 160, "", "", "Y", 7),
    ("Delgado, Marco", "5218 Kestral Park Way", "Sarasota", 34243, "B", "Monday", "Mike R.", "Weekly", 35, 210, "0522", "Spa + pool, heater on", "Y", 8),
    ("Rowe, Katherine", "8107 Grande Shores Dr", "Sarasota", 34243, "B", "Monday", "Mike R.", "Weekly", 25, 165, "", "", "Y", 9),
    ("Haddad, Nadia", "6030 Cattleman Ln", "Sarasota", 34232, "B", "Monday", "Mike R.", "Weekly", None, 145, "", "Blank minutes = uses the default from Settings", "Y", 10),
    ("Okafor, Grace", "2245 Bay St", "Sarasota", 34237, "C", "Monday", "Mike R.", "Weekly", 25, 155, "", "Downtown – out of the way on Monday, move to Tuesday?", "Y", 11),
    ("Sorensen, Erik", "1620 Hillview St", "Sarasota", 34239, "C", "Tuesday", "Mike R.", "Weekly", 25, 170, "", "", "Y", 1),
    ("Yamamoto, Kenji", "1000 Blvd of the Arts", "Sarasota", 34236, "C", "Tuesday", "Mike R.", "Weekly", 30, 180, "Lobby", "Condo – check in at front desk", "Y", 2),
    ("Hughes, Colin", "1550 Main St", "Sarasota", 34236, "C", "Tuesday", "Mike R.", "Weekly", 25, 165, "", "", "Y", 3),
    ("Brennan, Walt", "1224 Ringling Blvd", "Sarasota", 34236, "C", "Tuesday", "Mike R.", "Weekly", 25, 160, "", "On hold until November", "N", 4),
    ("Lindqvist, Sara", "5432 Avenida del Mare", "Sarasota", 34242, "D", "Tuesday", "Mike R.", "Weekly", 30, 195, "7788#", "Beach house – salt air, brush tiles", "Y", 5),
    ("Morales, Javier", "621 Beach Rd", "Sarasota", 34242, "D", "Tuesday", "Mike R.", "Weekly", 30, 200, "", "Rental – check chemicals twice", "Y", 6),
    ("Greenberg, Alan", "5109 Sandy Cove Ave", "Sarasota", 34242, "D", "Tuesday", "Mike R.", "Weekly", 30, 190, "", "", "Y", 7),
    ("Kaplan, David", "4910 Central Sarasota Pkwy", "Sarasota", 34238, "E", "Tuesday", "Mike R.", "Weekly", 25, 165, "", "", "Y", 8),
    ("Nguyen, Linh", "7112 Prestbury Cir", "Sarasota", 34238, "E", "Tuesday", "Mike R.", "Monthly", None, 95, "", "Filter clean only – monthly", "Y", 9),
    ("Vasquez, Maria", "6718 Midnight Pass Rd", "Sarasota", 34242, "D", "Thursday", "Dana K.", "Weekly", 25, 175, "3311#", "", "Y", 1),
    ("Sato, Emily", "5751 Midnight Pass Rd", "Sarasota", 34242, "D", "Thursday", "Dana K.", "Weekly", 30, 185, "", "Twins – gate must latch", "Y", 2),
    ("Foster, Brian", "8580 Midnight Pass Rd", "Sarasota", 34242, "D", "Thursday", "Dana K.", "Weekly", 30, 175, "1234", "Baby in house – no doorbell", "Y", 3),
    ("O'Connell, Megan", "1250 N Palm Ave", "Sarasota", 34236, "C", "Thursday", "Dana K.", "Weekly", 25, 165, "", "", "Y", 4),
    ("Bishop, Ray", "3390 Fruitville Rd", "Sarasota", 34237, "C", "Thursday", "Dana K.", "Weekly", 35, 205, "", "Large pool 30k gal", "Y", 5),
]
for i in range(CL_FIRST, CL_LAST + 1):
    n = i - CL_FIRST
    c = customers[n] if n < len(customers) else ("",) * 14
    ws.cell(row=i, column=1, value=n + 1).font = F_BODY; ws.cell(row=i, column=1).border = BORDER
    for col, val in zip("BCDEFGHILMNO", [c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], c[10], c[11], c[12], c[13]]):
        input_cell(ws, f"{col}{i}", val if val != "" else None)
    input_cell(ws, f"J{i}", c[8] if c[8] != "" else None, "0")
    input_cell(ws, f"K{i}", c[9] if c[9] != "" else None, MONEY0)
    ws[f"O{i}"].number_format = "0"
    calc_cell(ws, f"P{i}", f'=IF(OR(B{i}="",K{i}=""),"",IFERROR(K{i}/VLOOKUP(I{i},Settings!$A$20:$B$22,2,FALSE),K{i}/Settings!$B$20))', MONEY)
    calc_cell(ws, f"Q{i}", f'=IF(B{i}="","",IF(N{i}="Y",N(K{i})*12/52,0))', MONEY)
    calc_cell(ws, f"R{i}", f'=IF(B{i}="","",IF(ISNUMBER(O{i}),O{i},999))', "0")
    calc_cell(ws, f"S{i}",
              f"=IF(AND(B{i}<>\"\",N{i}=\"Y\",G{i}='Day Sheets'!$B$4,H{i}='Day Sheets'!$B$5),"
              f"COUNTIFS($G${CL_FIRST}:$G${CL_LAST},'Day Sheets'!$B$4,$H${CL_FIRST}:$H${CL_LAST},'Day Sheets'!$B$5,$N${CL_FIRST}:$N${CL_LAST},\"Y\",$R${CL_FIRST}:$R${CL_LAST},\"<\"&R{i})"
              f"+COUNTIFS($G${CL_FIRST}:G{i},'Day Sheets'!$B$4,$H${CL_FIRST}:H{i},'Day Sheets'!$B$5,$N${CL_FIRST}:N{i},\"Y\",$R${CL_FIRST}:R{i},R{i}),\"\")", "0")
rng = f"{CL_FIRST}:{CL_LAST}"
range_dv(ws, f"F{CL_FIRST}:F{CL_LAST}", "Settings!$D$26:$D$31")
range_dv(ws, f"G{CL_FIRST}:G{CL_LAST}", "Settings!$A$26:$A$31")
range_dv(ws, f"H{CL_FIRST}:H{CL_LAST}", "Settings!$A$6:$A$11")
range_dv(ws, f"I{CL_FIRST}:I{CL_LAST}", "Settings!$A$20:$A$22")
dropdown(ws, f"N{CL_FIRST}:N{CL_LAST}", ["Y", "N"])
cf(ws, f"A{CL_FIRST}:S{CL_LAST}", f'$N{CL_FIRST}="N"', PatternFill(start_color="F3F4F6", end_color="F3F4F6", fill_type="solid"), Font(color="9CA3AF"))
ws.freeze_panes = "C6"
ws.auto_filter.ref = f"A5:S{CL_LAST}"
set_widths(ws, {"A": 5, "B": 22, "C": 26, "D": 12, "E": 8, "F": 7, "G": 12, "H": 12, "I": 11, "J": 10, "K": 10,
                "L": 10, "M": 34, "N": 9, "O": 11, "P": 11, "Q": 11, "R": 8, "S": 10})
print_setup(ws, landscape=True, titles="5:5")

# -------------------------------------------------------------- Weekly Board
ws = wb.create_sheet("Weekly Board")
title_block(ws, "Weekly Board", "Every tech, every day: stops, hours, capacity and revenue. Red = over capacity, yellow = 85% or more. Fix it by moving customers on the Customer List.", 9)
label(ws, "A4", "Active customers", bold=True); calc_cell(ws, "B4", f'=COUNTIF({CL}$N${CL_FIRST}:$N${CL_LAST},"Y")', "0", bold=True)
label(ws, "C4", "Stops / week", bold=True); calc_cell(ws, "D4", "=H14", "0", bold=True)
label(ws, "E4", "Monthly revenue", bold=True); calc_cell(ws, "F4", f'=SUMIF({CL}$N${CL_FIRST}:$N${CL_LAST},"Y",{CL}$K${CL_FIRST}:$K${CL_LAST})', MONEY0, bold=True)
label(ws, "G4", "Avg weekly revenue", bold=True); calc_cell(ws, "H4", f"=SUM({CL}$Q${CL_FIRST}:$Q${CL_LAST})", MONEY0, bold=True)

T_STOPS, T_HOURS, T_CAP, T_REV = 7, 17, 27, 36   # header rows


def tech_name(ws, r, i):
    calc_cell(ws, f"A{r}", f'=IF(Settings!$A${6 + i}="","",Settings!$A${6 + i})', bold=True)


def day_headers(ws, hr, first, last_cols):
    header_row(ws, hr, [first] + [""] * 6 + last_cols)
    for j, col in enumerate(DAYCOLS):
        ws[f"{col}{hr}"].value = f"=Settings!$A${26 + j}"


active = f'{CL}$N${CL_FIRST}:$N${CL_LAST},"Y"'
dayc = lambda hr: f"{CL}$G${CL_FIRST}:$G${CL_LAST},{{col}}${hr}"
techc = f"{CL}$H${CL_FIRST}:$H${CL_LAST},$A{{r}}"

section(ws, f"A{T_STOPS - 1}", "Stops scheduled per day")
day_headers(ws, T_STOPS, "Tech", ["Week total", "Max stops / day"])
for i in range(6):
    r = T_STOPS + 1 + i; tech_name(ws, r, i)
    for col in DAYCOLS:
        calc_cell(ws, f"{col}{r}", f'=IF($A{r}="","",COUNTIFS({dayc(T_STOPS).format(col=col)},{techc.format(r=r)},{active}))', "0")
    calc_cell(ws, f"H{r}", f'=IF($A{r}="","",SUM(B{r}:G{r}))', "0", bold=True)
    calc_cell(ws, f"I{r}", f'=IF($A{r}="","",Settings!$D${6 + i})', "0")
r = T_STOPS + 7; label(ws, f"A{r}", "All techs", bold=True)
for col in DAYCOLS + ["H"]: calc_cell(ws, f"{col}{r}", f"=SUM({col}{T_STOPS + 1}:{col}{T_STOPS + 6})", "0", bold=True)
cf(ws, f"B{T_STOPS + 1}:G{T_STOPS + 6}", f"AND(ISNUMBER(B{T_STOPS + 1}),ISNUMBER($I{T_STOPS + 1}),B{T_STOPS + 1}>$I{T_STOPS + 1})", RED, F_RED)
cf(ws, f"B{T_STOPS + 1}:G{T_STOPS + 6}", f"AND(ISNUMBER(B{T_STOPS + 1}),ISNUMBER($I{T_STOPS + 1}),B{T_STOPS + 1}>=$I{T_STOPS + 1}*0.85)", AMBER)

section(ws, f"A{T_HOURS - 1}", "Hours needed (minutes on site + drive time)")
day_headers(ws, T_HOURS, "Tech", ["Week total", "Hours available / day"])
for i in range(6):
    r = T_HOURS + 1 + i; sr = T_STOPS + 1 + i; tech_name(ws, r, i)
    for col in DAYCOLS:
        base = f"{dayc(T_HOURS).format(col=col)},{techc.format(r=r)},{active}"
        calc_cell(ws, f"{col}{r}",
                  f'=IF($A{r}="","",(SUMIFS({CL}$J${CL_FIRST}:$J${CL_LAST},{base})'
                  f'+COUNTIFS({base},{CL}$J${CL_FIRST}:$J${CL_LAST},"")*Settings!$B$14'
                  f'+{col}{sr}*Settings!$B$15)/60)', NUM1)
    calc_cell(ws, f"H{r}", f'=IF($A{r}="","",SUM(B{r}:G{r}))', NUM1, bold=True)
    calc_cell(ws, f"I{r}", f'=IF($A{r}="","",Settings!$C${6 + i})', NUM1)
r = T_HOURS + 7; label(ws, f"A{r}", "All techs", bold=True)
for col in DAYCOLS + ["H"]: calc_cell(ws, f"{col}{r}", f"=SUM({col}{T_HOURS + 1}:{col}{T_HOURS + 6})", NUM1, bold=True)
cf(ws, f"B{T_HOURS + 1}:G{T_HOURS + 6}", f"AND(ISNUMBER(B{T_HOURS + 1}),ISNUMBER($I{T_HOURS + 1}),B{T_HOURS + 1}>$I{T_HOURS + 1})", RED, F_RED)
cf(ws, f"B{T_HOURS + 1}:G{T_HOURS + 6}", f"AND(ISNUMBER(B{T_HOURS + 1}),ISNUMBER($I{T_HOURS + 1}),B{T_HOURS + 1}>=$I{T_HOURS + 1}*0.85)", AMBER)

section(ws, f"A{T_CAP - 1}", "Capacity used (hours needed ÷ hours available)")
day_headers(ws, T_CAP, "Tech", ["Busiest day (hours)", "Busiest day (stops)"])
for i in range(6):
    r = T_CAP + 1 + i; hr_ = T_HOURS + 1 + i; sr = T_STOPS + 1 + i; tech_name(ws, r, i)
    for col in DAYCOLS:
        calc_cell(ws, f"{col}{r}", f'=IF($A{r}="","",IF(N($I{hr_})=0,"",{col}{hr_}/$I{hr_}))', "0%")
    calc_cell(ws, f"H{r}", f'=IF($A{r}="","",IF(N($I{hr_})=0,"",MAX(B{hr_}:G{hr_})/$I{hr_}))', "0%", bold=True)
    calc_cell(ws, f"I{r}", f'=IF($A{r}="","",IF(N($I{sr})=0,"",MAX(B{sr}:G{sr})/$I{sr}))', "0%", bold=True)
cf(ws, f"B{T_CAP + 1}:I{T_CAP + 6}", f"AND(ISNUMBER(B{T_CAP + 1}),B{T_CAP + 1}>1)", RED, F_RED)
cf(ws, f"B{T_CAP + 1}:I{T_CAP + 6}", f"AND(ISNUMBER(B{T_CAP + 1}),B{T_CAP + 1}>=0.85)", AMBER)
note(ws, f"A{T_CAP + 7}", "Biweekly and monthly stops are counted every week (worst-case week). Aim for 70–85% on your busiest day so there is room for repairs and call-backs.")

section(ws, f"A{T_REV - 1}", "Revenue per route day (if every assigned stop is serviced)")
day_headers(ws, T_REV, "Tech", ["Week total", "Revenue / hour"])
for i in range(6):
    r = T_REV + 1 + i; hr_ = T_HOURS + 1 + i; tech_name(ws, r, i)
    for col in DAYCOLS:
        calc_cell(ws, f"{col}{r}", f'=IF($A{r}="","",SUMIFS({CL}$P${CL_FIRST}:$P${CL_LAST},{dayc(T_REV).format(col=col)},{techc.format(r=r)},{active}))', MONEY0)
    calc_cell(ws, f"H{r}", f'=IF($A{r}="","",SUM(B{r}:G{r}))', MONEY0, bold=True)
    calc_cell(ws, f"I{r}", f'=IF($A{r}="","",IF(N(H{hr_})=0,"",H{r}/H{hr_}))', MONEY)
r = T_REV + 7; label(ws, f"A{r}", "All techs", bold=True)
for col in DAYCOLS + ["H"]: calc_cell(ws, f"{col}{r}", f"=SUM({col}{T_REV + 1}:{col}{T_REV + 6})", MONEY0, bold=True)
set_widths(ws, {"A": 18, "B": 12, "C": 12, "D": 12, "E": 12, "F": 12, "G": 12, "H": 13, "I": 16})
ws.freeze_panes = "B5"
print_setup(ws, landscape=False)

# ---------------------------------------------------------------- Day Sheets
ws = wb.create_sheet("Day Sheets")
title_block(ws, "Day Sheet", "Pick a day and a tech, then print (File → Print). One page per route.", 12)
c = ws["A3"]; c.value = '=IF(B5="","",B5&"  ·  "&B4&IF(B6="",""," · "&TEXT(B6,"mmm d, yyyy")))'; c.font = Font(name="Calibri", size=13, bold=True, color=TEAL)
label(ws, "A4", "Day", bold=True); input_cell(ws, "B4", "Thursday")
label(ws, "A5", "Tech", bold=True); input_cell(ws, "B5", "Dana K.")
label(ws, "A6", "Date", bold=True); input_cell(ws, "B6", datetime.date(2026, 10, 1), "mmm d, yyyy")
range_dv(ws, "B4", "Settings!$A$26:$A$31"); range_dv(ws, "B5", "Settings!$A$6:$A$11")
S = f"{CL}$S${CL_FIRST}:$S${CL_LAST}"
label(ws, "D4", "Stops", bold=True); calc_cell(ws, "E4", f"=COUNT({S})", "0", bold=True)
label(ws, "D5", "Est. hours", bold=True)
calc_cell(ws, "E5", f'=(SUMIFS({CL}$J${CL_FIRST}:$J${CL_LAST},{S},">0")+COUNTIFS({S},">0",{CL}$J${CL_FIRST}:$J${CL_LAST},"")*Settings!$B$14+E4*Settings!$B$15)/60', NUM1, bold=True)
label(ws, "D6", "Revenue", bold=True); calc_cell(ws, "E6", f'=SUMIFS({CL}$P${CL_FIRST}:$P${CL_LAST},{S},">0")', MONEY0, bold=True)
label(ws, "G4", "Start time", bold=True); calc_cell(ws, "H4", '=IFERROR(INDEX(Settings!$B$6:$B$11,MATCH($B$5,Settings!$A$6:$A$11,0)),"")', "h:mm AM/PM")
label(ws, "G5", "Drive min / stop", bold=True); calc_cell(ws, "H5", "=Settings!$B$15", "0")
label(ws, "G6", "Max stops", bold=True); calc_cell(ws, "H6", '=IFERROR(INDEX(Settings!$D$6:$D$11,MATCH($B$5,Settings!$A$6:$A$11,0)),"")', "0")
cf(ws, "E4", "AND(ISNUMBER(H6),E4>H6)", RED, F_RED)
header_row(ws, 8, ["No.", "Customer", "Address", "City", "Zip", "Zone", "Gate code", "Min", "Freq", "Notes", "Done", "Readings / chemicals added"])


def pull(col_letter, i, default=None):
    rngc = f"{CL}${col_letter}${CL_FIRST}:${col_letter}${CL_LAST}"
    idx = f"INDEX({rngc},MATCH($A{i},{S},0))"
    if default is None:
        return f'=IFERROR(IF({idx}="","",{idx}),"")'
    return f'=IFERROR(IF({idx}="",{default},{idx}),"")'


for n in range(30):
    i = 9 + n
    a = ws.cell(row=i, column=1, value=n + 1); a.font = F_BOLD; a.border = BORDER; a.alignment = CENTER
    calc_cell(ws, f"B{i}", pull("B", i)); calc_cell(ws, f"C{i}", pull("C", i)); calc_cell(ws, f"D{i}", pull("D", i))
    calc_cell(ws, f"E{i}", pull("E", i), "0"); calc_cell(ws, f"F{i}", pull("F", i)); calc_cell(ws, f"G{i}", pull("L", i))
    calc_cell(ws, f"H{i}", pull("J", i, "Settings!$B$14"), "0"); calc_cell(ws, f"I{i}", pull("I", i)); calc_cell(ws, f"J{i}", pull("M", i))
    calc_cell(ws, f"K{i}", f'=IF(B{i}="","","☐")').alignment = CENTER
    x = ws[f"L{i}"]; x.border = BORDER
    ws.row_dimensions[i].height = 22
label(ws, "G39", "Total minutes on site", bold=True); calc_cell(ws, "H39", "=SUM(H9:H38)", "0", bold=True)
note(ws, "A40", "Blank rows = no more stops on this route. Stops print in Route order (Customer List column O); blank route orders list in the order typed.")
label(ws, "A42", "Notes / problems to report:", bold=True)
for i in range(43, 46):
    ws.merge_cells(f"A{i}:L{i}"); ws[f"A{i}"].border = Border(bottom=THIN); ws.row_dimensions[i].height = 20
set_widths(ws, {"A": 5, "B": 22, "C": 26, "D": 12, "E": 7, "F": 6, "G": 10, "H": 6, "I": 9, "J": 32, "K": 6, "L": 26})
print_setup(ws, landscape=True, area="A1:L45")

# -------------------------------------------------------------- Zone Summary
ws = wb.create_sheet("Zone Summary")
title_block(ws, "Zone Summary", "Which zones get visited on which days. A zone hit on 3+ days, or a tech covering 4+ zones, is windshield time you are paying for.", 11)
zone_days = lambda hr: None
section(ws, "A5", "Active customers by zone and day")
header_row(ws, 6, ["Zone", "Area", "", "", "", "", "", "", "Total", "Days visited", "Busiest day"])
for j, col in enumerate("CDEFGH"): ws[f"{col}6"].value = f"=Settings!$A${26 + j}"
for i in range(6):
    r = 7 + i
    calc_cell(ws, f"A{r}", f"=Settings!$D${26 + i}", bold=True); calc_cell(ws, f"B{r}", f"=Settings!$E${26 + i}")
    for col in "CDEFGH":
        calc_cell(ws, f"{col}{r}", f'=COUNTIFS({CL}$F${CL_FIRST}:$F${CL_LAST},$A{r},{CL}$G${CL_FIRST}:$G${CL_LAST},{col}$6,{active})', "0")
    calc_cell(ws, f"I{r}", f"=SUM(C{r}:H{r})", "0", bold=True)
    calc_cell(ws, f"J{r}", f'=COUNTIF(C{r}:H{r},">0")', "0", bold=True)
    calc_cell(ws, f"K{r}", f'=IF(I{r}=0,"",INDEX($C$6:$H$6,MATCH(MAX(C{r}:H{r}),C{r}:H{r},0)))')
label(ws, "A13", "All zones", bold=True)
for col in "CDEFGHI": calc_cell(ws, f"{col}13", f"=SUM({col}7:{col}12)", "0", bold=True)
label(ws, "A14", "Zones visited that day", bold=True)
for col in "CDEFGH": calc_cell(ws, f"{col}14", f'=COUNTIF({col}7:{col}12,">0")', "0", bold=True)
cf(ws, "C7:H12", "AND(ISNUMBER(C7),C7>0)", TEALISH)
cf(ws, "J7:J12", "AND(ISNUMBER(J7),J7>=3)", AMBER)
cf(ws, "C14:H14", "AND(ISNUMBER(C14),C14>=4)", AMBER)

section(ws, "A16", "Monthly revenue by zone and day")
header_row(ws, 17, ["Zone", "Area", "", "", "", "", "", "", "Total"])
for j, col in enumerate("CDEFGH"): ws[f"{col}17"].value = f"=Settings!$A${26 + j}"
for i in range(6):
    r = 18 + i
    calc_cell(ws, f"A{r}", f"=Settings!$D${26 + i}", bold=True); calc_cell(ws, f"B{r}", f"=Settings!$E${26 + i}")
    for col in "CDEFGH":
        calc_cell(ws, f"{col}{r}", f'=SUMIFS({CL}$K${CL_FIRST}:$K${CL_LAST},{CL}$F${CL_FIRST}:$F${CL_LAST},$A{r},{CL}$G${CL_FIRST}:$G${CL_LAST},{col}$17,{active})', MONEY0)
    calc_cell(ws, f"I{r}", f"=SUM(C{r}:H{r})", MONEY0, bold=True)
label(ws, "A24", "All zones", bold=True)
for col in "CDEFGHI": calc_cell(ws, f"{col}24", f"=SUM({col}18:{col}23)", MONEY0, bold=True)

section(ws, "A26", "Active customers by tech and zone")
header_row(ws, 27, ["Tech", "", "", "", "", "", "", "Zones covered", "Stops / week"])
for j, col in enumerate("BCDEFG"): ws[f"{col}27"].value = f"=Settings!$D${26 + j}"
for i in range(6):
    r = 28 + i
    calc_cell(ws, f"A{r}", f'=IF(Settings!$A${6 + i}="","",Settings!$A${6 + i})', bold=True)
    for col in "BCDEFG":
        calc_cell(ws, f"{col}{r}", f'=IF($A{r}="","",COUNTIFS({CL}$H${CL_FIRST}:$H${CL_LAST},$A{r},{CL}$F${CL_FIRST}:$F${CL_LAST},{col}$27,{active}))', "0")
    calc_cell(ws, f"H{r}", f'=IF($A{r}="","",COUNTIF(B{r}:G{r},">0"))', "0", bold=True)
    calc_cell(ws, f"I{r}", f'=IF($A{r}="","",SUM(B{r}:G{r}))', "0", bold=True)
cf(ws, "B28:G33", "AND(ISNUMBER(B28),B28>0)", TEALISH)
cf(ws, "H28:H33", "AND(ISNUMBER(H28),H28>=4)", AMBER)
note(ws, "A35", "Fix: sort the Customer List by Zone, then give each zone one or two service days. Fewer zones per tech per day = more stops per tank of gas.")
set_widths(ws, {"A": 12, "B": 26, "C": 11, "D": 11, "E": 11, "F": 11, "G": 11, "H": 12, "I": 11, "J": 12, "K": 13})
print_setup(ws, landscape=True)

# ------------------------------------------------------- Profit per Route Day
ws = wb.create_sheet("Profit per Route Day")
title_block(ws, "Profit per Route Day", "Revenue vs. what the day costs you in labor, truck and chemicals. Margin under 35% is yellow, negative is red.", 12)
note(ws, "A3", "Stops, hours and revenue come from the Weekly Board. Costs come from Settings (hourly cost, truck & fuel per route day, materials per stop).")
label(ws, "A4", "Target margin", bold=True); input_cell(ws, "B4", 0.35, PCT)
header_row(ws, 6, ["Tech", "Day", "Stops", "Hours", "Revenue", "Labor cost", "Truck & fuel", "Materials", "Profit", "Margin", "Profit / stop", "Revenue / hour"])
WB = "'Weekly Board'!"
for i in range(6):
    for j, col in enumerate(DAYCOLS):
        r = 7 + i * 6 + j
        calc_cell(ws, f"A{r}", f'=IF(Settings!$A${6 + i}="","",Settings!$A${6 + i})', bold=True)
        calc_cell(ws, f"B{r}", f"={WB}{col}${T_STOPS}")
        calc_cell(ws, f"C{r}", f'=IF($A{r}="","",{WB}{col}{T_STOPS + 1 + i})', "0")
        calc_cell(ws, f"D{r}", f'=IF($A{r}="","",{WB}{col}{T_HOURS + 1 + i})', NUM1)
        calc_cell(ws, f"E{r}", f'=IF($A{r}="","",{WB}{col}{T_REV + 1 + i})', MONEY0)
        calc_cell(ws, f"F{r}", f'=IF($A{r}="","",D{r}*Settings!$E${6 + i})', MONEY0)
        calc_cell(ws, f"G{r}", f'=IF($A{r}="","",IF(C{r}>0,Settings!$F${6 + i},0))', MONEY0)
        calc_cell(ws, f"H{r}", f'=IF($A{r}="","",C{r}*Settings!$B$16)', MONEY0)
        calc_cell(ws, f"I{r}", f'=IF($A{r}="","",E{r}-F{r}-G{r}-H{r})', MONEY0, bold=True)
        calc_cell(ws, f"J{r}", f'=IF($A{r}="","",IF(E{r}>0,I{r}/E{r},""))', "0%")
        calc_cell(ws, f"K{r}", f'=IF($A{r}="","",IF(C{r}>0,I{r}/C{r},""))', MONEY)
        calc_cell(ws, f"L{r}", f'=IF($A{r}="","",IF(D{r}>0,E{r}/D{r},""))', MONEY)
cf(ws, "J7:J42", "AND(ISNUMBER(J7),J7<0)", RED, F_RED)
cf(ws, "J7:J42", "AND(ISNUMBER(J7),J7<$B$4)", AMBER)
cf(ws, "A7:L42", 'AND($A7<>"",$C7=0)', PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid"), Font(color="9CA3AF"))

section(ws, "A44", "Weekly totals by tech")
header_row(ws, 45, ["Tech", "Stops", "Hours", "Revenue", "Total cost", "Profit", "Margin", "Revenue / hour"])
for i in range(6):
    r = 46 + i
    calc_cell(ws, f"A{r}", f'=IF(Settings!$A${6 + i}="","",Settings!$A${6 + i})', bold=True)
    sf = lambda c: f"SUMIFS(${c}$7:${c}$42,$A$7:$A$42,$A{r})"
    calc_cell(ws, f"B{r}", f'=IF($A{r}="","",{sf("C")})', "0")
    calc_cell(ws, f"C{r}", f'=IF($A{r}="","",{sf("D")})', NUM1)
    calc_cell(ws, f"D{r}", f'=IF($A{r}="","",{sf("E")})', MONEY0)
    calc_cell(ws, f"E{r}", f'=IF($A{r}="","",{sf("F")}+{sf("G")}+{sf("H")})', MONEY0)
    calc_cell(ws, f"F{r}", f'=IF($A{r}="","",D{r}-E{r})', MONEY0, bold=True)
    calc_cell(ws, f"G{r}", f'=IF($A{r}="","",IF(D{r}>0,F{r}/D{r},""))', "0%")
    calc_cell(ws, f"H{r}", f'=IF($A{r}="","",IF(C{r}>0,D{r}/C{r},""))', MONEY)
label(ws, "A52", "Whole company", bold=True)
for col, fmt in zip("BCDEF", ["0", NUM1, MONEY0, MONEY0, MONEY0]): calc_cell(ws, f"{col}52", f"=SUM({col}46:{col}51)", fmt, bold=True)
calc_cell(ws, "G52", '=IF(D52>0,F52/D52,"")', "0%", bold=True); calc_cell(ws, "H52", '=IF(C52>0,D52/C52,"")', MONEY, bold=True)
cf(ws, "G46:G52", "AND(ISNUMBER(G46),G46<0)", RED, F_RED)
cf(ws, "G46:G52", "AND(ISNUMBER(G46),G46<$B$4)", AMBER)
note(ws, "A54", "Revenue here is per-visit revenue for every assigned stop (monthly rate ÷ visits per month). Labor cost = hours × hourly cost; truck & fuel is charged once per day the tech runs a route.")
set_widths(ws, {"A": 16, "B": 12, "C": 8, "D": 8, "E": 11, "F": 11, "G": 12, "H": 11, "I": 11, "J": 9, "K": 12, "L": 13})
ws.freeze_panes = "A7"
print_setup(ws, landscape=False, titles="6:6")

for s in wb.worksheets:
    s.sheet_view.zoomScale = 100
wb.save(OUT / "Route-Planner-Weekly-Schedule.xlsx")
print("built", OUT / "Route-Planner-Weekly-Schedule.xlsx")
