"""Builds Lawn-Landscape-Bid-Calculator.xlsx into files/."""
import sys, pathlib, datetime
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1] / "_build"))
from helpers import *  # noqa

OUT = pathlib.Path(__file__).resolve().parent / "files"
OUT.mkdir(exist_ok=True)

RED = PatternFill(start_color="F8B4B4", end_color="F8B4B4", fill_type="solid")
AMBER = PatternFill(start_color="FDE68A", end_color="FDE68A", fill_type="solid")
GREEN = PatternFill(start_color="BBF7D0", end_color="BBF7D0", fill_type="solid")
F_RED = Font(name="Calibri", size=11, bold=True, color="991B1B")
F_GREEN = Font(name="Calibri", size=11, bold=True, color="166534")
RS = "'Rate Settings'!"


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
    ws.page_margins.left = ws.page_margins.right = 0.5
    if area: ws.print_area = area
    if titles: ws.print_title_rows = titles


def section(ws, ref, text):
    c = ws[ref]; c.value = text; c.font = Font(name="Calibri", size=12, bold=True, color=TEAL)


wb = Workbook()
start_here_sheet(wb, "Lawn & Landscape Bid Calculator", steps=[
    "Rate Settings: enter your crew size, wages, labor burden, equipment and overhead per hour and the margin you want. The sheet turns that into your loaded crew cost per hour and your billing rate. Then check the production rates, material prices and the cleanup price list.",
    "Mowing Bid: type the lot size, subtract the house and driveway, count obstacles and linear feet of trimming and edging, pick your mower. You get minutes per visit, cost, a suggested price, and weekly / biweekly / seasonal contract pricing.",
    "Landscape Project Bid: enter mulch bed area and depth, sod area, pavers, gravel, extra labor and dump loads, then list the plants with quantity and your cost. The bid prices materials at your markup and labor at your billing rate, shows margin, and calculates the deposit.",
    "Cleanup & Extras: a price list built from your rates plus a quick add-on quoter for spring/fall cleanups, shrub trimming, leaf removal, aeration, fertilization, overseeding and bed edging.",
    "Bid Log: log every bid as Won, Lost or Pending. Close rate, revenue won and results by bid type update on their own.",
], tips=[
    "Production rates are per person: one operator on a 48\" stand-on mows about 40,000 sq ft an hour on a typical residential lot. The Mowing Bid divides total man-minutes by your crew size to get time on site.",
    "Install minutes on Rate Settings are crew-minutes for the crew size you entered. If you change crew size, check that the install times still feel right.",
    "The suggested mowing price is your cost divided by (1 − target margin), rounded up. Overwrite 'Price you'll quote' with your own number and the sheet shows the real margin at that price.",
    "Lot sizes: 1/4 acre = 10,890 sq ft, 1/2 acre = 21,780 sq ft, 1 acre = 43,560 sq ft. Your county property appraiser's site lists lot and house square footage.",
    "Only blue cells are meant to be edited. Grey cells are formulas.",
])

# ------------------------------------------------------------ Rate Settings
ws = wb.create_sheet("Rate Settings")
title_block(ws, "Rate Settings", "Your crew cost, margin, production rates and material prices. Every bid reads from here.", 6)
section(ws, "A4", "1. Crew, overhead & margin")
crew = [("Crew size (people)", 2, "0", None),
        ("Wage per person per hour", 18, MONEY, None),
        ("Labor burden (payroll tax, comp, insurance)", 0.22, PCT, "Typically 18–30% on top of wages."),
        ("Equipment cost per crew-hour (mowers, truck, trailer, fuel)", 14, MONEY, "Payments + fuel + repairs, divided by billable hours."),
        ("Overhead per crew-hour (insurance, phone, software, admin)", 12, MONEY, "Monthly overhead ÷ monthly billable crew-hours."),
        ("Loaded crew cost per hour", "=B5*B6*(1+B7)+B8+B9", MONEY, None),
        ("Target gross margin", 0.35, PCT, None),
        ("Billing rate per crew-hour (cost ÷ (1 − margin))", "=B10/(1-B11)", MONEY, None),
        ("Materials markup", 0.30, PCT, None),
        ("Deposit required on projects", 0.50, PCT, None),
        ("Load / unload minutes per stop", 6, "0", None),
        ("Round prices up to the nearest $", 1, "0", None)]
for i, (lab, val, fmt, nt) in enumerate(crew):
    r = 5 + i; label(ws, f"A{r}", lab, bold=isinstance(val, str) and val.startswith("="))
    if isinstance(val, str) and val.startswith("="): calc_cell(ws, f"B{r}", val, fmt, bold=True)
    else: input_cell(ws, f"B{r}", val, fmt, nt)

section(ws, "D4", "2. Mowing production (per person)")
header_row(ws, 5, ["Mower deck", "Sq ft per hour"], start_col=4)
for i, (m, v) in enumerate([('21" push mower', 9000), ('36" walk-behind', 22000), ('48" stand-on', 40000), ('52" zero-turn', 50000), ('60" zero-turn', 62000)]):
    input_cell(ws, f"D{6 + i}", m); input_cell(ws, f"E{6 + i}", v, "#,##0")
mow = [("Trimming — linear ft per hour", 2200, "#,##0"), ("Edging — linear ft per hour", 3000, "#,##0"),
       ("Blowing — base minutes per visit", 6, "0"), ("Extra minutes per obstacle (trees, beds, play sets)", 0.75, "0.00"),
       ('Small gate (< 36") — mowing time multiplier', 1.35, "0.00"), ("Drive minutes between stops (average)", 10, "0"),
       ("Biweekly per-visit surcharge (taller grass)", 0.15, PCT)]
for i, (lab, val, fmt) in enumerate(mow):
    r = 12 + i; label(ws, f"D{r}", lab); input_cell(ws, f"E{r}", val, fmt)

section(ws, "A18", "3. Materials & install rates")
header_row(ws, 19, ["Item", "Material cost", "Unit", "Install minutes (crew) per unit", "Note"])
mats = [("Mulch", 38, "yard", 20, "Hardwood, delivered. Depth 3\" is standard."),
        ("Topsoil", 32, "yard", 25, "Spread & rake."),
        ("Sod", 0.55, "sq ft", 0.30, "≈ 30 min per 100 sq ft laid."),
        ("Remove existing turf", 0, "sq ft", 0.25, "Sod cutter + haul. Labor only."),
        ("Pavers incl. base & sand", 6.25, "sq ft", 8, "Excavate, base, screed, lay, compact."),
        ("Gravel / decorative rock", 55, "yard", 25, "Spread over fabric."),
        ("Dump fee", 45, "load", 0, "Landfill / transfer station ticket."),
        ("Hauling", 65, "load", 0, "Truck & trailer time per load.")]
for i, m in enumerate(mats):
    r = 20 + i; input_cell(ws, f"A{r}", m[0]); input_cell(ws, f"B{r}", m[1], MONEY); input_cell(ws, f"C{r}", m[2])
    input_cell(ws, f"D{r}", m[3], "0.00"); input_cell(ws, f"E{r}", m[4])
section(ws, "D29", "Plant install minutes by size"); header_row(ws, 30, ["Plant size", "Install minutes each"], start_col=4)
for i, (s, v) in enumerate([("1 gal", 8), ("3 gal", 12), ("7 gal", 25), ("15 gal", 45), ("B&B tree", 90)]):
    input_cell(ws, f"D{31 + i}", s); input_cell(ws, f"E{31 + i}", v, "0")

section(ws, "A29", "4. Cleanup & extras price list")
header_row(ws, 30, ["Service", "Unit", "Your rate"])
extras = [("Spring / fall cleanup — small lot (< 1/4 acre)", "per visit", 175), ("Spring / fall cleanup — medium (1/4–1/2 acre)", "per visit", 275),
          ("Spring / fall cleanup — large (1/2–1 acre)", "per visit", 425), ("Spring / fall cleanup — extra large (1+ acre)", "per visit", 650),
          ("Hedge / shrub trimming — small (< 4 ft)", "per shrub", 12), ("Hedge / shrub trimming — large (4 ft+)", "per shrub", 25),
          ("Leaf removal", "per crew-hour", 95), ("Core aeration", "per 1,000 sq ft", 18), ("Fertilization / weed control", "per 1,000 sq ft", 9),
          ("Overseeding", "per 1,000 sq ft", 28), ("Minimum charge — aeration / fert / seed", "per visit", 65), ("Bed edging (re-cut)", "per linear ft", 1.25)]
for i, (s, u, v) in enumerate(extras):
    r = 31 + i; input_cell(ws, f"A{r}", s); input_cell(ws, f"B{r}", u); input_cell(ws, f"C{r}", v, MONEY)
legend(ws, 44)
set_widths(ws, {"A": 50, "B": 15, "C": 14, "D": 44, "E": 16, "F": 4})
print_setup(ws, landscape=False)

# ---------------------------------------------------------------- Mowing Bid
ws = wb.create_sheet("Mowing Bid")
title_block(ws, "Mowing Bid", "Measure the lot, count the obstacles, pick the mower. Price per visit and contract pricing come out the other end.", 8)
label(ws, "A4", "Customer", bold=True); input_cell(ws, "B4", "Hendricks residence")
label(ws, "A5", "Address", bold=True); input_cell(ws, "B5", "88 Willow Bend Dr")
section(ws, "A7", "Property")
inputs = [("Lot size (sq ft)", 10890, "#,##0", "1/4 acre = 10,890 · 1/2 acre = 21,780 · 1 acre = 43,560"),
          ("House footprint (sq ft)", 2100, "#,##0", None),
          ("Driveway, patio, beds & other non-turf (sq ft)", 1400, "#,##0", None),
          ("Turf to mow (sq ft)", "=MAX(0,B8-B9-B10)", "#,##0", None),
          ("Mower deck", '48" stand-on', None, None),
          ("Obstacles (trees, beds, play sets, AC units)", 9, "0", None),
          ("Trimming (linear ft)", 320, "#,##0", "Fence lines, beds, tree rings, house perimeter."),
          ("Edging — walks & drive (linear ft)", 180, "#,##0", None),
          ("Small gate? (Y/N)", "N", None, None),
          ("Crew on this route (people)", 2, "0", None),
          ("Drive minutes to this stop", 10, "0", None)]
for i, (lab, val, fmt, nt) in enumerate(inputs):
    r = 8 + i; label(ws, f"A{r}", lab, bold=(lab.startswith("Turf")))
    if isinstance(val, str) and val.startswith("="): calc_cell(ws, f"B{r}", val, fmt, bold=True)
    else: input_cell(ws, f"B{r}", val, fmt, nt)
range_dv(ws, "B12", f"{RS}$D$6:$D$10"); dropdown(ws, "B16", ["Y", "N"])

section(ws, "D7", "Time & cost per visit")
calcs = [("Mowing minutes (per person)", f'=IFERROR(B11/VLOOKUP(B12,{RS}$D$6:$E$10,2,FALSE)*60,0)*IF(B16="Y",{RS}$E$16,1)', NUM1),
         ("Trimming minutes", f"=B14/{RS}$E$12*60", NUM1),
         ("Edging minutes", f"=B15/{RS}$E$13*60", NUM1),
         ("Blowing minutes", f"={RS}$E$14", NUM1),
         ("Obstacle allowance (minutes)", f"=B13*{RS}$E$15", NUM1),
         ("Load / unload minutes", f"={RS}$B$15", NUM1),
         ("Total man-minutes on site", "=SUM(E8:E13)", NUM1),
         ("Crew minutes on site (÷ crew)", "=IF(B17>0,E14/B17,E14)", NUM1),
         ("Drive minutes", "=B18", NUM1),
         ("Crew-hours per visit", "=(E15+E16)/60", "0.00"),
         ("Cost per visit (loaded crew rate)", f"=E17*{RS}$B$10", MONEY),
         ("Suggested price (target margin)", f"=CEILING(E18/(1-{RS}$B$11),{RS}$B$16)", MONEY)]
for i, (lab, f, fmt) in enumerate(calcs):
    r = 8 + i; label(ws, f"D{r}", lab, bold=(lab.startswith("Total") or lab.startswith("Suggested") or lab.startswith("Cost")))
    calc_cell(ws, f"E{r}", f, fmt, bold=(lab.startswith("Total") or lab.startswith("Suggested") or lab.startswith("Cost")))
label(ws, "D20", "Price you'll quote per visit", bold=True)
input_cell(ws, "E20", "=E19", MONEY, "Pre-filled with the suggested price. Type your own number over it.")
ws["E20"].font = F_BOLD
label(ws, "D21", "Margin at your price"); calc_cell(ws, "E21", '=IF(N(E20)>0,(E20-E18)/E20,"")', PCT)
label(ws, "D22", "Revenue per crew-hour at your price"); calc_cell(ws, "E22", '=IF(E17>0,E20/E17,"")', MONEY)
cf(ws, "E21", f"AND(ISNUMBER(E21),E21<{RS}$B$11)", AMBER)
cf(ws, "E21", "AND(ISNUMBER(E21),E21<0)", RED, F_RED)
cf(ws, "E21", f"AND(ISNUMBER(E21),E21>={RS}$B$11)", GREEN, F_GREEN)

section(ws, "A24", "Pricing options for the customer")
header_row(ws, 25, ["Plan", "Visits / month", "Price per visit", "Monthly price", "Notes"])
label(ws, "A26", "Weekly"); calc_cell(ws, "B26", "=52/12", "0.00"); calc_cell(ws, "C26", "=E20", MONEY); calc_cell(ws, "D26", "=ROUND(C26*B26,0)", MONEY, bold=True)
note(ws, "E26", "Flat monthly billing: price × 52 ÷ 12.")
label(ws, "A27", "Biweekly"); calc_cell(ws, "B27", "=26/12", "0.00"); calc_cell(ws, "C27", f"=CEILING(E20*(1+{RS}$E$18),{RS}$B$16)", MONEY); calc_cell(ws, "D27", "=ROUND(C27*B27,0)", MONEY, bold=True)
note(ws, "E27", "Includes the biweekly surcharge from Rate Settings.")
section(ws, "A29", "Seasonal contract")
label(ws, "A30", "Visits in the season"); input_cell(ws, "B30", 30, "0", "e.g. weekly April–October ≈ 30 visits")
label(ws, "A31", "Months to spread payments over"); input_cell(ws, "B31", 8, "0")
label(ws, "A32", "Season total", bold=True); calc_cell(ws, "B32", "=B30*E20", MONEY, bold=True)
label(ws, "A33", "Monthly installment", bold=True); calc_cell(ws, "B33", '=IF(B31>0,ROUND(B32/B31,0),"")', MONEY, bold=True)
label(ws, "A34", "Season profit at your price"); calc_cell(ws, "B34", "=B30*(E20-E18)", MONEY)
label(ws, "A35", "Season crew-hours"); calc_cell(ws, "B35", "=B30*E17", NUM1)
legend(ws, 37)
set_widths(ws, {"A": 42, "B": 16, "C": 14, "D": 36, "E": 14, "F": 4})
print_setup(ws, landscape=False)

# ---------------------------------------------------- Landscape Project Bid
ws = wb.create_sheet("Landscape Project Bid")
title_block(ws, "Landscape Project Bid", "Quantities in, priced bid out. Materials at your markup, labor at your billing rate, deposit calculated.", 8)
label(ws, "A4", "Customer", bold=True); input_cell(ws, "B4", "Patel residence")
label(ws, "A5", "Project", bold=True); input_cell(ws, "B5", "Front bed refresh, side-yard sod, paver walk")
label(ws, "D4", "Date", bold=True); input_cell(ws, "E4", datetime.date(2026, 9, 28), "mmm d, yyyy")
label(ws, "D5", "Address", bold=True); input_cell(ws, "E5", "2214 Cypress Point Ln"); ws.merge_cells("E5:H5")

section(ws, "A7", "1. Quantities")
q = [("Mulch bed area (sq ft)", 450, "Depth (inches)", 3, "Yards needed", "=ROUNDUP(B8*D8/12/27*2,0)/2", "0.0"),
     ("Topsoil area (sq ft)", 0, "Depth (inches)", 2, "Yards needed", "=ROUNDUP(B9*D9/12/27*2,0)/2", "0.0"),
     ("Sod area (sq ft)", 600, "Remove old turf? (Y/N)", "Y", "Turf to remove (sq ft)", '=IF(D10="Y",B10,0)', "#,##0"),
     ("Paver patio / walkway (sq ft)", 180, None, None, None, None, None),
     ("Gravel / rock area (sq ft)", 0, "Depth (inches)", 3, "Yards needed", "=ROUNDUP(B12*D12/12/27*2,0)/2", "0.0"),
     ("Extra labor — grading, hauling, cleanup (crew-hours)", 3, None, None, None, None, None),
     ("Dump loads", 1, "Equipment rental ($, sod cutter etc.)", 85, None, None, None)]
for i, row in enumerate(q):
    r = 8 + i; label(ws, f"A{r}", row[0]); input_cell(ws, f"B{r}", row[1], "#,##0" if isinstance(row[1], (int, float)) else None)
    if row[2]:
        label(ws, f"C{r}", row[2]); input_cell(ws, f"D{r}", row[3], "0" if isinstance(row[3], int) else None)
    if row[4]:
        label(ws, f"E{r}", row[4]); calc_cell(ws, f"F{r}", row[5], row[6])
ws["B13"].number_format = NUM1; ws["D14"].number_format = MONEY
dropdown(ws, "D10", ["Y", "N"])

section(ws, "A16", "2. Plants")
header_row(ws, 17, ["Plant", "Size", "Qty", "Your cost each", "Material cost", "Install min each", "Labor hours"])
plants = [("Dwarf yaupon holly", "3 gal", 12, 14.50), ("Knock Out rose", "3 gal", 6, 22.00), ("Crape myrtle 'Natchez'", "15 gal", 1, 165.00),
          ("Liriope 'Evergreen Giant'", "1 gal", 30, 4.25), ("Podocarpus", "7 gal", 4, 48.00)]
for n in range(8):
    r = 18 + n; p = plants[n] if n < len(plants) else (None, None, None, None)
    input_cell(ws, f"A{r}", p[0]); input_cell(ws, f"B{r}", p[1]); input_cell(ws, f"C{r}", p[2], "0"); input_cell(ws, f"D{r}", p[3], MONEY)
    calc_cell(ws, f"E{r}", f'=IF(A{r}="","",N(C{r})*N(D{r}))', MONEY)
    calc_cell(ws, f"F{r}", f'=IF(A{r}="","",IFERROR(VLOOKUP(B{r},{RS}$D$31:$E$35,2,FALSE),0))', "0")
    calc_cell(ws, f"G{r}", f'=IF(A{r}="","",N(C{r})*F{r}/60)', "0.00")
range_dv(ws, "B18:B25", f"{RS}$D$31:$D$35")
label(ws, "A26", "Plants total", bold=True); calc_cell(ws, "C26", "=SUM(C18:C25)", "0", bold=True); calc_cell(ws, "E26", "=SUM(E18:E25)", MONEY, bold=True); calc_cell(ws, "G26", "=SUM(G18:G25)", "0.00", bold=True)

section(ws, "A28", "3. Cost & price")
header_row(ws, 29, ["Line", "Qty", "Unit", "Material cost", "Labor hours", "Labor cost", "Line cost", "Line price"])
LOADED = f"{RS}$B$10"; BILL = f"{RS}$B$12"; MARKUP = f"{RS}$B$13"
lines = [("Mulch", "=F8", "yard", f"=B30*{RS}$B$20", f"=B30*{RS}$D$20/60"),
         ("Topsoil", "=F9", "yard", f"=B31*{RS}$B$21", f"=B31*{RS}$D$21/60"),
         ("Sod", "=B10", "sq ft", f"=B32*{RS}$B$22", f"=B32*{RS}$D$22/60"),
         ("Remove existing turf", "=F10", "sq ft", f"=B33*{RS}$B$23", f"=B33*{RS}$D$23/60"),
         ("Pavers incl. base & sand", "=B11", "sq ft", f"=B34*{RS}$B$24", f"=B34*{RS}$D$24/60"),
         ("Gravel / decorative rock", "=F12", "yard", f"=B35*{RS}$B$25", f"=B35*{RS}$D$25/60"),
         ("Plants (from table above)", "=C26", "plants", "=E26", "=G26"),
         ("Extra labor", "=B13", "crew-hrs", "=0", "=B13"),
         ("Dump fees & hauling", "=B14", "loads", f"=B37*({RS}$B$26+{RS}$B$27)", "=0"),
         ("Equipment rental", "=IF(N(D14)>0,1,0)", "each", "=N(D14)", "=0")]
for i, (lab, qty, unit, mat, hrs) in enumerate(lines):
    r = 30 + i; label(ws, f"A{r}", lab)
    calc_cell(ws, f"B{r}", qty, "#,##0.0" if unit in ("yard", "crew-hrs") else "#,##0"); calc_cell(ws, f"C{r}", unit)
    calc_cell(ws, f"D{r}", mat, MONEY); calc_cell(ws, f"E{r}", hrs, "0.00")
    calc_cell(ws, f"F{r}", f"=E{r}*{LOADED}", MONEY); calc_cell(ws, f"G{r}", f"=D{r}+F{r}", MONEY)
    calc_cell(ws, f"H{r}", f"=ROUND(D{r}*(1+{MARKUP})+E{r}*{BILL},0)", MONEY, bold=True)
label(ws, "A40", "Totals", bold=True)
for col, fmt in zip("DEFGH", [MONEY, "0.00", MONEY, MONEY, MONEY]): calc_cell(ws, f"{col}40", f"=SUM({col}30:{col}39)", fmt, bold=True)
cf(ws, "A30:H39", "$G30=0", PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid"), Font(color="9CA3AF"))

section(ws, "A42", "4. Bid summary")
summ = [("Subtotal (all lines)", "=H40", MONEY, False),
        ("Discount %", 0.0, PCT, False),
        ("Discount", "=-ROUND(B43*B44,0)", MONEY, False),
        ("PROJECT TOTAL", "=B43+B45", MONEY, True),
        ("Total cost (materials + labor + pass-throughs)", "=G40", MONEY, False),
        ("Gross profit", "=B46-B47", MONEY, True),
        ("Margin", '=IF(B46>0,B48/B46,"")', PCT, True),
        ("Target margin", f"={RS}$B$11", PCT, False),
        ("Crew-hours on site", "=E40", "0.0", False),
        ("Crew-days (8-hour days)", "=ROUNDUP(E40/8*2,0)/2", "0.0", False),
        ("Deposit due at signing", f"=ROUND(B46*{RS}$B$14,0)", MONEY, True),
        ("Balance due on completion", "=B46-B53", MONEY, True)]
for i, (lab, f, fmt, b) in enumerate(summ):
    r = 43 + i; label(ws, f"A{r}", lab, bold=b)
    if lab == "Discount %": input_cell(ws, f"B{r}", f, fmt)
    else: calc_cell(ws, f"B{r}", f, fmt, bold=b)
ws["B46"].fill = FILL_ACCENT; ws["B46"].font = Font(name="Calibri", size=12, bold=True, color=WHITE)
cf(ws, "B49", "AND(ISNUMBER(B49),B49<B50)", AMBER)
cf(ws, "B49", "AND(ISNUMBER(B49),B49<0)", RED, F_RED)
cf(ws, "B49", "AND(ISNUMBER(B49),B49>=B50)", GREEN, F_GREEN)
note(ws, "D43", "Line price = materials × (1 + markup) + labor hours × billing rate. Dump fees, hauling and rentals are marked up like materials.")
note(ws, "D44", "Margin is blended: labor is priced at your target margin, materials only at your markup (a 30% markup is a 23% margin). Yellow = a materials-heavy job; raise the markup on Rate Settings or add a delivery / handling line.")
note(ws, "D45", "Deposit uses the % on Rate Settings.")
legend(ws, 56)
set_widths(ws, {"A": 44, "B": 14, "C": 30, "D": 14, "E": 20, "F": 14, "G": 14, "H": 14})
print_setup(ws, landscape=False)

# --------------------------------------------------------- Cleanup & Extras
ws = wb.create_sheet("Cleanup & Extras")
title_block(ws, "Cleanup & Extras", "Your price list for one-off work, plus a quick quoter for add-ons.", 8)
section(ws, "A4", "Price list (edit on Rate Settings)")
header_row(ws, 5, ["Service", "Unit", "Rate"])
for i in range(12):
    r = 6 + i; calc_cell(ws, f"A{r}", f"={RS}$A${31 + i}"); calc_cell(ws, f"B{r}", f"={RS}$B${31 + i}"); calc_cell(ws, f"C{r}", f"={RS}$C${31 + i}", MONEY)
section(ws, "E4", "Quick quote")
label(ws, "E5", "Customer", bold=True); input_cell(ws, "F5", "Patel residence"); ws.merge_cells("F5:G5")
header_row(ws, 6, ["Add-on", "Quantity", "Price"], start_col=5)
qq = [("Spring / fall cleanup (pick lot size)", "Spring / fall cleanup — medium (1/4–1/2 acre)", None, f"=IFERROR(VLOOKUP(F7,{RS}$A$31:$C$34,3,FALSE),0)"),
      ("Small shrubs to trim (< 4 ft)", 8, "0", f"=N(F8)*{RS}$C$35"),
      ("Large shrubs to trim (4 ft+)", 3, "0", f"=N(F9)*{RS}$C$36"),
      ("Leaf removal (crew-hours)", 2, "0.0", f"=N(F10)*{RS}$C$37"),
      ("Lawn area for aeration / fert / seed (sq ft)", 7400, "#,##0", None),
      ("Core aeration? (Y/N)", "Y", None, f'=IF(F12="Y",MAX({RS}$C$41,ROUND(F11/1000*{RS}$C$38,0)),0)'),
      ("Fertilization / weed control? (Y/N)", "N", None, f'=IF(F13="Y",MAX({RS}$C$41,ROUND(F11/1000*{RS}$C$39,0)),0)'),
      ("Overseeding? (Y/N)", "Y", None, f'=IF(F14="Y",MAX({RS}$C$41,ROUND(F11/1000*{RS}$C$40,0)),0)'),
      ("Bed edging to re-cut (linear ft)", 120, "#,##0", f"=N(F15)*{RS}$C$42")]
for i, (lab, val, fmt, f) in enumerate(qq):
    r = 7 + i; label(ws, f"E{r}", lab); input_cell(ws, f"F{r}", val, fmt)
    if f: calc_cell(ws, f"G{r}", f, MONEY)
    else: calc_cell(ws, f"G{r}", "", None)
range_dv(ws, "F7", f"{RS}$A$31:$A$34")
for c in ("F12", "F13", "F14"): dropdown(ws, c, ["Y", "N"])
label(ws, "E17", "Extras total", bold=True); calc_cell(ws, "G17", "=SUM(G7:G15)", MONEY, bold=True)
ws["G17"].fill = FILL_ACCENT; ws["G17"].font = Font(name="Calibri", size=12, bold=True, color=WHITE)
note(ws, "E19", "Aeration, fertilization and overseeding each apply the minimum charge from Rate Settings. Bundle all three and knock 10% off — it is one trip.")
legend(ws, 21)
set_widths(ws, {"A": 46, "B": 16, "C": 12, "D": 3, "E": 44, "F": 40, "G": 12})
print_setup(ws, landscape=True)

# ------------------------------------------------------------------ Bid Log
ws = wb.create_sheet("Bid Log")
title_block(ws, "Bid Log", "Log every bid. Mark it Won, Lost or Pending and your close rate updates.", 9)
L1, L2 = 13, 112
label(ws, "A4", "Bids logged", bold=True); calc_cell(ws, "B4", f"=COUNTA(B{L1}:B{L2})", "0", bold=True)
label(ws, "A5", "Won", bold=True); calc_cell(ws, "B5", f'=COUNTIF(F{L1}:F{L2},"Won")', "0", bold=True)
label(ws, "A6", "Lost", bold=True); calc_cell(ws, "B6", f'=COUNTIF(F{L1}:F{L2},"Lost")', "0", bold=True)
label(ws, "A7", "Pending", bold=True); calc_cell(ws, "B7", f'=COUNTIF(F{L1}:F{L2},"Pending")', "0", bold=True)
label(ws, "A8", "Close rate (won ÷ won + lost)", bold=True); calc_cell(ws, "B8", '=IF(B5+B6=0,"",B5/(B5+B6))', PCT, bold=True)
label(ws, "D4", "One-time revenue won", bold=True); calc_cell(ws, "E4", f'=SUMIFS(D{L1}:D{L2},F{L1}:F{L2},"Won",E{L1}:E{L2},"")', MONEY0, bold=True)
label(ws, "D5", "Monthly recurring won", bold=True); calc_cell(ws, "E5", f'=SUMIF(F{L1}:F{L2},"Won",E{L1}:E{L2})', MONEY0, bold=True)
label(ws, "D6", "Recurring won, annual value", bold=True); calc_cell(ws, "E6", "=E5*12", MONEY0, bold=True)
label(ws, "D7", "Pending one-time $", bold=True); calc_cell(ws, "E7", f'=SUMIFS(D{L1}:D{L2},F{L1}:F{L2},"Pending",E{L1}:E{L2},"")', MONEY0, bold=True)
label(ws, "D8", "Lost to price", bold=True); calc_cell(ws, "E8", f'=COUNTIF(G{L1}:G{L2},"Price")', "0", bold=True)
header_row(ws, 4, ["Bid type", "Bids", "Won", "Close rate", "Won $ (monthly if recurring)"], start_col=7)
types = ["Mowing (recurring)", "Landscape project", "Cleanup / extras", "Other"]
for i, t in enumerate(types):
    r = 5 + i; input_cell(ws, f"G{r}", t)
    calc_cell(ws, f"H{r}", f'=COUNTIF($C${L1}:$C${L2},G{r})', "0")
    calc_cell(ws, f"I{r}", f'=COUNTIFS($C${L1}:$C${L2},G{r},$F${L1}:$F${L2},"Won")', "0")
    calc_cell(ws, f"J{r}", f'=IF(I{r}+COUNTIFS($C${L1}:$C${L2},G{r},$F${L1}:$F${L2},"Lost")=0,"",I{r}/(I{r}+COUNTIFS($C${L1}:$C${L2},G{r},$F${L1}:$F${L2},"Lost")))', PCT)
    calc_cell(ws, f"K{r}", f'=SUMIFS($E${L1}:$E${L2},$C${L1}:$C${L2},G{r},$F${L1}:$F${L2},"Won")+SUMIFS($D${L1}:$D${L2},$C${L1}:$C${L2},G{r},$F${L1}:$F${L2},"Won",$E${L1}:$E${L2},"")', MONEY0)
header_row(ws, 12, ["Date", "Customer", "Bid type", "Bid amount (per visit if recurring)", "Monthly value (if recurring)", "Status", "Lost reason", "Follow-up date", "Notes"])
d = datetime.date
log = [(d(2026, 9, 1), "Hendricks residence", "Mowing (recurring)", 55, 238, "Won", "", None, "Weekly, 48\" stand-on"),
       (d(2026, 9, 2), "Oakridge HOA entrance", "Landscape project", 4850, None, "Lost", "Price", None, "Board went with cheaper bid"),
       (d(2026, 9, 4), "Marta Reyes", "Cleanup / extras", 415, None, "Won", "", None, "Fall cleanup + aeration"),
       (d(2026, 9, 8), "Tom Blake", "Mowing (recurring)", 62, 269, "Pending", "", d(2026, 10, 2), "Wants to start in spring"),
       (d(2026, 9, 9), "Patel residence", "Landscape project", 3980, None, "Pending", "", d(2026, 10, 3), "From Landscape Project Bid"),
       (d(2026, 9, 12), "Greenway Dental", "Mowing (recurring)", 140, 607, "Won", "", None, "Commercial weekly + beds"),
       (d(2026, 9, 15), "Carol Nguyen", "Cleanup / extras", 180, None, "Lost", "DIY", None, ""),
       (d(2026, 9, 17), "Doug Ferris", "Landscape project", 2200, None, "Won", "", None, "Mulch + 20 shrubs"),
       (d(2026, 9, 19), "Ashley Cole", "Mowing (recurring)", 48, 208, "Won", "", None, "Small lot, 21\" gate"),
       (d(2026, 9, 24), "Riverbend Church", "Cleanup / extras", 650, None, "Won", "", None, "XL lot fall cleanup"),
       (d(2026, 9, 26), "Sam Whitaker", "Mowing (recurring)", 70, 303, "Lost", "Went with competitor", None, "")]
for n in range(L1, L2 + 1):
    i = n - L1; row = log[i] if i < len(log) else (None,) * 9
    input_cell(ws, f"A{n}", row[0], "mmm d, yyyy"); input_cell(ws, f"B{n}", row[1]); input_cell(ws, f"C{n}", row[2])
    input_cell(ws, f"D{n}", row[3], MONEY0); input_cell(ws, f"E{n}", row[4], MONEY0); input_cell(ws, f"F{n}", row[5])
    input_cell(ws, f"G{n}", row[6] or None); input_cell(ws, f"H{n}", row[7], "mmm d, yyyy"); input_cell(ws, f"I{n}", row[8] or None)
range_dv(ws, f"C{L1}:C{L2}", "'Bid Log'!$G$5:$G$8")
dropdown(ws, f"F{L1}:F{L2}", ["Pending", "Won", "Lost"])
dropdown(ws, f"G{L1}:G{L2}", ["Price", "Went with competitor", "Timing", "DIY", "Other"])
cf(ws, f"F{L1}:F{L2}", f'$F{L1}="Won"', GREEN, F_GREEN)
cf(ws, f"F{L1}:F{L2}", f'$F{L1}="Lost"', RED, F_RED)
cf(ws, f"H{L1}:H{L2}", f'AND(ISNUMBER($H{L1}),$H{L1}<=TODAY(),$F{L1}="Pending")', AMBER)
ws.freeze_panes = "A13"; ws.auto_filter.ref = f"A12:I{L2}"
set_widths(ws, {"A": 13, "B": 24, "C": 20, "D": 12, "E": 16, "F": 11, "G": 20, "H": 14, "I": 34, "J": 12, "K": 13})
print_setup(ws, landscape=True, titles="12:12")

wb.save(OUT / "Lawn-Landscape-Bid-Calculator.xlsx")
print("built", OUT / "Lawn-Landscape-Bid-Calculator.xlsx")
