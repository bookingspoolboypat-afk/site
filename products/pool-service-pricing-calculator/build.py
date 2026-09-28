"""Builds the Pool Service Pricing Calculator workbook into files/.
Run:  python3 products/pool-service-pricing-calculator/build.py
"""
import sys, pathlib
HERE = pathlib.Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parents[0] / "_build"))
from helpers import *  # noqa: F401,F403
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.page import PageMargins

OUT = HERE / "files"
OUT.mkdir(exist_ok=True)
FNAME = "Pool-Service-Pricing-Calculator.xlsx"

BC = "'Business Costs'!"
CC = "'Chemical Costs'!"
PB = "'Price Builder'!"

FILL_BAD = PatternFill("solid", fgColor="FEE2E2")
FILL_MARK = PatternFill("solid", fgColor="CCF2EE")
F_MARK = Font(name="Calibri", size=11, bold=True, color=DARK)
INT = '#,##0'
MIN = '0.0'


# ------------------------------------------------------------ local helpers --
def printable(ws, landscape=True, title_rows=None):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_options.horizontalCentered = True
    ws.page_margins = PageMargins(left=0.5, right=0.5, top=0.6, bottom=0.6)
    ws.oddFooter.center.text = f"{BRAND} · {BRAND_URL}"
    ws.oddFooter.center.size = 8
    if title_rows:
        ws.print_title_rows = title_rows


def irow(ws, r, text, value, fmt=None, n=None, ncol="C"):
    """Label in A, blue input in B, note in C (or ncol)."""
    label(ws, f"A{r}", text)
    input_cell(ws, f"B{r}", value, fmt)
    if n:
        note(ws, f"{ncol}{r}", n)


def crow(ws, r, text, formula, fmt=None, n=None, bold=False, ncol="C"):
    """Label in A, grey calc in B, note in C (or ncol)."""
    label(ws, f"A{r}", text, bold)
    calc_cell(ws, f"B{r}", formula, fmt, bold)
    if n:
        note(ws, f"{ncol}{r}", n)


def merge_note(ws, r, c1, c2):
    ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)


def text_calc(ws, ref, formula, bold=False):
    c = calc_cell(ws, ref, formula, None, bold)
    c.alignment = LEFT
    return c


def range_dropdown(ws, cell_range, ref):
    """Dropdown fed by a cell range. OOXML stores the reference without a leading '='."""
    dv = DataValidation(type="list", formula1=ref.lstrip("="), allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(cell_range)
    return dv


NOWRAP = Alignment(horizontal="left", vertical="center", wrap_text=False)


def fix_start_here(ws):
    """The shared helper leaves column A too narrow for the legend; widen it and tidy alignment."""
    set_widths(ws, {"A": 26, "B": 78})
    for r in range(5, ws.max_row + 1):
        a, b = ws[f"A{r}"], ws[f"B{r}"]
        if isinstance(a.value, str) and a.value.endswith(".") and a.value[:-1].isdigit():
            a.alignment = Alignment(horizontal="right", vertical="top")
        if b.value is not None and b.font.italic is not True:
            b.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)


# ================================================================ workbook ==
wb = Workbook()

# ------------------------------------------------------------- Start Here --
start_here_sheet(
    wb,
    "Pool Service Pricing Calculator",
    [
        "Business Costs: enter what you pay your tech, payroll burden, vehicle cost per mile, route times, "
        "your monthly overhead line items, capacity and the net margin you want. The sheet turns that into a "
        "fully-loaded cost per stop.",
        "Chemical Costs: enter what you actually pay per case, bucket or bag, and your typical dose per visit on a "
        "15,000-gallon pool. Set Include? to No for anything not in your standard program (salt, tabs, etc.). "
        "Costs scale automatically to 10k / 15k / 20k / 30k-gallon pools.",
        "Price Builder: read your cost, recommended per-visit and monthly price, profit and margin for every "
        "service level and pool size. Change visits per month, rounding and the on-site minutes per service level "
        "to match how you run your route.",
        "What-if (bottom of Price Builder): pick the service and pool size, type the monthly price a customer is "
        "pushing for, and see the real margin, the profit given up per year and the lowest price you should accept.",
        "Route Density: see monthly profit for 8 to 16 stops per day at 5 to 20 drive minutes between stops. "
        "Your current setting is highlighted. Use it to decide whether to take that account across town.",
        "Add-On Price List: labor hours, materials and margin for filter cleans, salt cells, green-to-clean "
        "by stage, acid wash, installs and drain-and-refill produce a ready-to-print price sheet.",
    ],
    [
        "Chemical doses should be a year-round average per visit (summer is higher, winter lower).",
        "Target net margin is profit after labor, vehicle, chemicals AND overhead. 25–35% is typical for a "
        "well-run route; if you are owner-operating, pay yourself a wage in overhead so the margin is real.",
        "Round monthly prices to the nearest $5 so quotes sound like list prices, not math.",
        "Re-check the Chemical Costs sheet whenever chlorine or acid prices move; everything else updates itself.",
        "Every sheet is set up to print on letter paper (File → Print). The Add-On Price List and the monthly "
        "price card on Price Builder are meant to live in the truck.",
    ],
)
fix_start_here(wb["Start Here"])
printable(wb["Start Here"], landscape=False)

# --------------------------------------------------------- Business Costs --
ws = wb.create_sheet("Business Costs")
title_block(ws, "Business Costs", "What one route stop costs you before chemicals", 3)
legend(ws, 4)

header_row(ws, 6, ["Labor", "Value", "Notes"])
irow(ws, 7, "Tech hourly wage", 22, MONEY, "What you pay per hour on the route. Owner-operator: use the wage you would pay a replacement.")
irow(ws, 8, "Payroll burden %", 0.22, PCT, "Payroll taxes, workers comp, benefits, PTO. 18–30% is typical.")
crow(ws, 9, "Fully-loaded hourly labor cost", "=B7*(1+B8)", MONEY)
crow(ws, 10, "Fully-loaded labor cost per minute", "=B9/60", '"$"#,##0.000', "Every minute on a stop or behind the wheel costs this much.")

header_row(ws, 12, ["Vehicle & route", "Value", "Notes"])
irow(ws, 13, "Vehicle cost per mile", 0.68, MONEY, "Fuel, tires, maintenance, insurance deductible, depreciation. IRS 2026 rate is about $0.70/mile.")
irow(ws, 14, "Avg miles between stops", 3.5, NUM1, "Total route miles ÷ stops.")
irow(ws, 15, "Avg drive minutes between stops", 10, MIN, "Door to door, including parking and unloading.")
irow(ws, 16, "Avg minutes on-site per stop", 22, MIN, "Typical standard weekly stop. Service levels on Price Builder override this.")
crow(ws, 17, "Total minutes per stop (on-site + drive)", "=B15+B16", MIN)
crow(ws, 18, "Labor cost per stop", "=B17*B10", MONEY)
crow(ws, 19, "Vehicle cost per stop", "=B13*B14", MONEY)

header_row(ws, 21, ["Monthly overhead", "Monthly $", "Notes"])
overhead = [
    ("General liability insurance", 185, "$1M/$2M policy, annual premium ÷ 12"),
    ("Commercial auto insurance", 220, "Per truck"),
    ("Route / CRM software", 99, "Skimmer, Pool Brain, Jobber, etc."),
    ("Phone & internet", 120, ""),
    ("Marketing & website", 250, "Google Business ads, yard signs, door hangers"),
    ("Bookkeeping & accounting", 150, ""),
    ("Truck payment or replacement fund", 550, "Even if the truck is paid off, set money aside for the next one"),
    ("Tools & equipment replacement", 125, "Poles, vac heads, test kits, pumps"),
    ("Licenses, permits, CPO certification", 45, ""),
    ("Uniforms & shop supplies", 60, ""),
    ("Owner admin / office time (off-route)", 800, "Pay yourself for quoting, billing and scheduling"),
    ("Other", 100, "Bank fees, merchant processing, misc."),
]
for i, (item, amt, n) in enumerate(overhead):
    irow(ws, 22 + i, item, amt, MONEY, n)
crow(ws, 34, "Total monthly overhead", "=SUM(B22:B33)", MONEY, bold=True)

header_row(ws, 36, ["Capacity & targets", "Value", "Notes"])
irow(ws, 37, "Working days per month", 21, INT, "Route days only; 21 = 5 days/week")
irow(ws, 38, "Stops per day (per truck)", 14, INT, "Realistic average, not your best day")
irow(ws, 39, "Route trucks on the road", 1, INT)
crow(ws, 40, "Monthly stop capacity", "=B37*B38*B39", INT)
crow(ws, 41, "Overhead per stop", "=IF(B40=0,0,B34/B40)", MONEY, "Overhead spread across every stop you can run")
crow(ws, 42, "Route hours per day (per truck)", "=B17*B38/60", NUM1, "Sanity check: over 9 hours is not sustainable")
crow(ws, 43, "Overhead per labor hour", "=IF(B37*B42*B39=0,0,B34/(B37*B42*B39))", MONEY, "Used to price add-on jobs")
irow(ws, 44, "Target net margin %", 0.30, PCT, "Profit after ALL costs including overhead. 25–35% is healthy.")

header_row(ws, 46, ["Cost per stop (before chemicals)", "Per stop", "Notes"])
crow(ws, 47, "Labor", "=B18", MONEY)
crow(ws, 48, "Vehicle", "=B19", MONEY)
crow(ws, 49, "Overhead", "=B41", MONEY)
crow(ws, 50, "Cost per stop before chemicals", "=SUM(B47:B49)", MONEY, "Chemicals are added per pool size on the Chemical Costs sheet", bold=True)
crow(ws, 51, "Monthly cost per weekly account (before chemicals)", f"=B50*{PB}B7", MONEY, "At the visits-per-month set on Price Builder")

set_widths(ws, {"A": 46, "B": 14, "C": 70})
printable(ws, landscape=False)

# --------------------------------------------------------- Chemical Costs --
ws = wb.create_sheet("Chemical Costs")
title_block(ws, "Chemical Costs", "Cost per visit from what you actually pay, scaled by pool size", 9)
legend(ws, 4)
irow(ws, 6, "Reference pool size for the doses below (gallons)", 15000, INT, "Doses are entered for this pool; other sizes scale in proportion")

header_row(ws, 8, ["Chemical", "Include?", "Unit cost ($)", "Units per package", "Unit", "Cost per unit",
                   "Dose per visit (ref. pool)", "Cost per visit (ref. pool)", "Notes"])
chems = [
    ("Liquid chlorine 12.5%", "Yes", 11.50, 2.5, "gal", 0.6, "2.5-gal carboy. Year-round average ~0.5–1 gal/visit on 15k gal"),
    ("Muriatic acid 31.45%", "Yes", 13.00, 2, "gal", 0.2, "2 x 1-gal case. About 1 quart per visit"),
    ("3\" trichlor tabs", "Yes", 145.00, 50, "lb", 0.5, "50-lb bucket. One 8-oz tab in the floater per week"),
    ("Cal-hypo shock", "Yes", 5.50, 1, "lb", 0.15, "1-lb bags. Roughly one bag every 6–7 visits"),
    ("Algaecide (polyquat 60)", "Yes", 28.00, 32, "fl oz", 1, "Quart. Maintenance dose"),
    ("Phosphate remover", "Yes", 45.00, 32, "fl oz", 0.5, "Quart. Small weekly dose keeps phosphates down"),
    ("Stabilizer (CYA)", "Yes", 70.00, 25, "lb", 0.1, "25-lb pail. Annual top-off spread across visits"),
    ("Salt (salt pools only)", "No", 8.50, 40, "lb", 2, "40-lb bag. Set Include? to Yes for salt-cell programs"),
]
for i, (nm, inc, cost, size, unit, dose, n) in enumerate(chems):
    r = 9 + i
    label(ws, f"A{r}", nm)
    input_cell(ws, f"B{r}", inc)
    input_cell(ws, f"C{r}", cost, MONEY)
    input_cell(ws, f"D{r}", size, '0.##')
    input_cell(ws, f"E{r}", unit)
    calc_cell(ws, f"F{r}", f"=IF(D{r}=0,0,C{r}/D{r})", '"$"#,##0.000')
    input_cell(ws, f"G{r}", dose, '0.00')
    calc_cell(ws, f"H{r}", f'=IF(B{r}="Yes",F{r}*G{r},0)', MONEY)
    note(ws, f"I{r}", n)
dropdown(ws, "B9:B16", ["Yes", "No"])
label(ws, "A17", "Chemical cost per visit (reference pool)", True)
calc_cell(ws, "H17", "=SUM(H9:H16)", MONEY, True)

header_row(ws, 19, ["Pool size", "Gallons", "Scale factor", "Chem cost per visit", "Chem cost per month"])
sizes = [("Small", 10000), ("Medium", 15000), ("Large", 20000), ("Extra large", 30000)]
for i, (nm, gal) in enumerate(sizes):
    r = 20 + i
    input_cell(ws, f"A{r}", nm)
    input_cell(ws, f"B{r}", gal, INT)
    calc_cell(ws, f"C{r}", f"=IF($B$6=0,0,B{r}/$B$6)", '0.00')
    calc_cell(ws, f"D{r}", f"=$H$17*C{r}", MONEY)
    calc_cell(ws, f"E{r}", f"=D{r}*{PB}$B$7", MONEY)
note(ws, "F20", "Rename the sizes or change the gallons here; Price Builder follows.")
note(ws, "F21", "Scale factor = gallons ÷ reference pool. Dosing is roughly proportional to volume.")
ws.merge_cells("C6:I6"); ws.merge_cells("F20:I20"); ws.merge_cells("F21:I21")

header_row(ws, 26, ["Cost per visit by chemical and pool size", "", "", "", ""])
for j, col in enumerate("BCDE"):
    c = ws[f"{col}26"]; c.value = f"=A{20 + j}"
for i in range(8):
    r = 27 + i
    text_calc(ws, f"A{r}", f"=A{9 + i}")
    for j, col in enumerate("BCDE"):
        calc_cell(ws, f"{col}{r}", f"=$H{9 + i}*$C${20 + j}", MONEY)
label(ws, "A35", "Total per visit", True)
for col in "BCDE":
    calc_cell(ws, f"{col}35", f"=SUM({col}27:{col}34)", MONEY, True)

set_widths(ws, {"A": 34, "B": 11, "C": 13, "D": 12, "E": 10, "F": 13, "G": 14, "H": 15, "I": 60})
ws.freeze_panes = "A9"
printable(ws, landscape=True)

# ---------------------------------------------------------- Price Builder --
ws = wb.create_sheet("Price Builder")
title_block(ws, "Price Builder — weekly service", "Cost, recommended price, profit and margin by service level and pool size", 15)
legend(ws, 4)

header_row(ws, 6, ["Pricing inputs", "Value", "Notes"])
irow(ws, 7, "Visits per month", 4.33, '0.00', "52 weeks ÷ 12 = 4.33. Use 4 if you bill flat for 4 visits.")
crow(ws, 8, "Target net margin %", f"={BC}B44", PCT, "Set on Business Costs")
irow(ws, 9, "Round monthly price to nearest ($)", 5, MONEY0, "5 makes prices sound like list prices")
irow(ws, 10, "Minutes per filter clean", 45, MIN, "Only used for service levels that include filter cleans")
irow(ws, 11, "Supplies per filter clean ($)", 8, MONEY, "DE powder, o-ring lube, filter cleaner")

header_row(ws, 13, ["Service level", "On-site minutes", "Supplies per visit ($)", "Filter cleans per year", "What's included"])
levels = [
    ("Chem-only", 12, 0, 0, "Test and balance water, empty skimmer basket, quick visual check"),
    ("Standard", 22, 0.50, 0, "Chem-only + skim surface, brush walls and steps, empty pump basket, backwash as needed"),
    ("Full service", 30, 1.00, 4, "Standard + vacuum, tile line brush, quarterly filter clean included"),
]
for i, (nm, mins, sup, fc, inc) in enumerate(levels):
    r = 14 + i
    input_cell(ws, f"A{r}", nm)
    input_cell(ws, f"B{r}", mins, MIN)
    input_cell(ws, f"C{r}", sup, MONEY)
    input_cell(ws, f"D{r}", fc, INT)
    note(ws, f"E{r}", inc)

header_row(ws, 18, ["Pool size", "Gallons", "Extra on-site minutes", "Chem cost per visit", "Notes"])
extra_min = [-3, 0, 4, 10]
for i in range(4):
    r = 19 + i
    text_calc(ws, f"A{r}", f"={CC}A{20 + i}")
    calc_cell(ws, f"B{r}", f"={CC}B{20 + i}", INT)
    input_cell(ws, f"C{r}", extra_min[i], '0;-0;0')
    calc_cell(ws, f"D{r}", f"={CC}D{20 + i}", MONEY)
note(ws, "E19", "Bigger pools take longer to brush and skim. Minus for small pools, plus for large.")
note(ws, "E20", "Sizes and chemical costs come from the Chemical Costs sheet.")

for r in range(7, 12):
    merge_note(ws, r, 3, 8)
for r in (14, 15, 16, 19, 20):
    merge_note(ws, r, 5, 15)

GRID_HEAD = ["Service level", "Pool size", "Gallons", "Minutes per visit", "Labor", "Vehicle", "Overhead",
             "Chemicals", "Supplies", "Cost per visit", "Recommended per visit", "Monthly (exact)",
             "Monthly price (rounded)", "Gross profit per visit", "Margin %"]
header_row(ws, 24, GRID_HEAD)
r = 25
for li in range(3):
    for si in range(4):
        text_calc(ws, f"A{r}", f"=$A${14 + li}")
        text_calc(ws, f"B{r}", f"=$A${19 + si}")
        calc_cell(ws, f"C{r}", f"=INDEX($B$19:$B$22,MATCH($B{r},$A$19:$A$22,0))", INT)
        calc_cell(ws, f"D{r}",
                  f"={BC}$B$15+INDEX($B$14:$B$16,MATCH($A{r},$A$14:$A$16,0))"
                  f"+INDEX($C$19:$C$22,MATCH($B{r},$A$19:$A$22,0))"
                  f"+INDEX($D$14:$D$16,MATCH($A{r},$A$14:$A$16,0))*$B$10/($B$7*12)", MIN)
        calc_cell(ws, f"E{r}", f"=D{r}*{BC}$B$10", MONEY)
        calc_cell(ws, f"F{r}", f"={BC}$B$19", MONEY)
        calc_cell(ws, f"G{r}", f"={BC}$B$41", MONEY)
        calc_cell(ws, f"H{r}", f"=INDEX($D$19:$D$22,MATCH($B{r},$A$19:$A$22,0))", MONEY)
        calc_cell(ws, f"I{r}",
                  f"=INDEX($C$14:$C$16,MATCH($A{r},$A$14:$A$16,0))"
                  f"+INDEX($D$14:$D$16,MATCH($A{r},$A$14:$A$16,0))*$B$11/($B$7*12)", MONEY)
        calc_cell(ws, f"J{r}", f"=SUM(E{r}:I{r})", MONEY, True)
        calc_cell(ws, f"K{r}", f"=IF($B$8>=1,0,J{r}/(1-$B$8))", MONEY)
        calc_cell(ws, f"L{r}", f"=K{r}*$B$7", MONEY)
        calc_cell(ws, f"M{r}", f"=IF($B$9=0,L{r},ROUND(L{r}/$B$9,0)*$B$9)", MONEY0, True)
        calc_cell(ws, f"N{r}", f"=IF($B$7=0,0,M{r}/$B$7-J{r})", MONEY)
        calc_cell(ws, f"O{r}", f"=IF(M{r}=0,0,N{r}/(M{r}/$B$7))", PCT)
        r += 1
GRID_LAST = r - 1  # 36
note(ws, "A37", "Minutes per visit = drive + on-site for the service level + size adjustment + filter-clean minutes spread across the year.")

# What-if
WI = 39
header_row(ws, WI, ["What-if: the customer pushes back on price", "Value", "Notes"])
label(ws, f"A{WI+1}", "Service level"); input_cell(ws, f"B{WI+1}", "Standard")
label(ws, f"A{WI+2}", "Pool size"); input_cell(ws, f"B{WI+2}", "Medium")
range_dropdown(ws, f"B{WI+1}", "=$A$14:$A$16")
range_dropdown(ws, f"B{WI+2}", "=$A$19:$A$22")
crow(ws, WI+3, "Our recommended monthly price", f"=SUMIFS($M$25:$M${GRID_LAST},$A$25:$A${GRID_LAST},B{WI+1},$B$25:$B${GRID_LAST},B{WI+2})", MONEY0)
crow(ws, WI+4, "Our cost per visit", f"=SUMIFS($J$25:$J${GRID_LAST},$A$25:$A${GRID_LAST},B{WI+1},$B$25:$B${GRID_LAST},B{WI+2})", MONEY)
crow(ws, WI+5, "Break-even monthly price (0% margin)", f"=B{WI+4}*$B$7", MONEY)
irow(ws, WI+6, "Customer wants to pay (per month)", 175, MONEY0, "Type the number they said")
crow(ws, WI+7, "That is per visit", f"=IF($B$7=0,0,B{WI+6}/$B$7)", MONEY)
crow(ws, WI+8, "Gross profit per visit at that price", f"=B{WI+7}-B{WI+4}", MONEY)
crow(ws, WI+9, "Margin % at that price", f"=IF(B{WI+7}=0,0,B{WI+8}/B{WI+7})", PCT, bold=True)
crow(ws, WI+10, "Monthly profit at that price", f"=B{WI+8}*$B$7", MONEY)
crow(ws, WI+11, "Profit given up per month vs. recommended", f"=B{WI+3}-B{WI+6}", MONEY)
crow(ws, WI+12, "Profit given up per year", f"=B{WI+11}*12", MONEY, "Over a 3-year customer that is 3x this")
irow(ws, WI+13, "Floor margin % (walk-away point)", 0.15, PCT, "Below this the stop is not worth the route slot")
crow(ws, WI+14, "Lowest monthly price you should accept", f"=IF(OR(B{WI+13}>=1,$B$9=0),B{WI+4}*$B$7,CEILING(B{WI+4}/(1-B{WI+13})*$B$7,$B$9))", MONEY0, bold=True)
crow(ws, WI+15, "Verdict",
     f'=IF(B{WI+9}>=$B$8,"Take it — meets your target margin",IF(B{WI+9}>=B{WI+13},"Thin — counter, or trade for terms (annual agreement, autopay, fewer extras)","Walk away — below your floor margin"))',
     bold=True)
ws[f"B{WI+15}"].alignment = LEFT
ws.merge_cells(start_row=WI+15, start_column=2, end_row=WI+15, end_column=5)

for r in range(WI, WI + 16):
    if ws[f"C{r}"].value and r != WI + 15:
        merge_note(ws, r, 3, 8)

# Monthly price card
PC = WI + 18  # 57
header_row(ws, PC, ["Monthly price card (print for the truck)", "", "", "", ""])
for j, col in enumerate("BCDE"):
    ws[f"{col}{PC}"].value = f"=$A${19 + j}"
for i in range(3):
    r = PC + 1 + i
    text_calc(ws, f"A{r}", f"=$A${14 + i}", True)
    for j, col in enumerate("BCDE"):
        calc_cell(ws, f"{col}{r}", f"=SUMIFS($M$25:$M${GRID_LAST},$A$25:$A${GRID_LAST},$A{r},$B$25:$B${GRID_LAST},{col}${PC})", MONEY0, True)
note(ws, f"A{PC+4}", "Per-visit price = monthly ÷ visits per month. Prices assume the target margin on Business Costs.")

set_widths(ws, {"A": 34, "B": 14, "C": 14, "D": 14, "E": 12, "F": 11, "G": 11, "H": 12, "I": 11,
                "J": 13, "K": 15, "L": 13, "M": 15, "N": 14, "O": 11})
ws.column_dimensions["E"].width = 14
printable(ws, landscape=True)

# ---------------------------------------------------------- Route Density --
ws = wb.create_sheet("Route Density")
title_block(ws, "Route Density", "What tight routes are worth: monthly profit by stops per day and drive time", 7)
legend(ws, 4)

header_row(ws, 6, ["Assumptions (linked from the other sheets)", "Value"])
header_row(ws, 6, ["Notes"], start_col=8)
irow(ws, 7, "Avg revenue per visit", f"={PB}M30/{PB}$B$7", MONEY,
     "Prefilled from Price Builder (Standard, Medium). Type over it with your real route average.", ncol="H")
crow(ws, 8, "Chemicals + supplies per visit", f"={CC}D21+{PB}C15", MONEY, "Medium pool, Standard service", ncol="H")
crow(ws, 9, "On-site minutes per stop", f"={BC}B16", MIN, ncol="H")
crow(ws, 10, "Labor cost per minute", f"={BC}B10", '"$"#,##0.000', ncol="H")
crow(ws, 11, "Vehicle cost per mile", f"={BC}B13", MONEY, ncol="H")
crow(ws, 12, "Miles per drive minute", f"=IF({BC}B15=0,0,{BC}B14/{BC}B15)", '0.00', "Converts drive minutes into vehicle cost", ncol="H")
crow(ws, 13, "Working days per month", f"={BC}B37", INT, ncol="H")
crow(ws, 14, "Route trucks", f"={BC}B39", INT, ncol="H")
crow(ws, 15, "Monthly overhead", f"={BC}B34", MONEY, ncol="H")
crow(ws, 16, "Your current stops per day", f"={BC}B38", INT, "Highlighted in the grid below", ncol="H")
crow(ws, 17, "Your current drive minutes between stops", f"={BC}B15", MIN, ncol="H")
irow(ws, 18, "Max route hours per day", 9, NUM1, "Cells over this turn red in the hours grid", ncol="H")
crow(ws, 19, "Your current monthly profit", "=($B$16*$B$13*$B$14)*($B$7-$B$8-($B$9+$B$17)*$B$10-$B$17*$B$12*$B$11)-$B$15", MONEY, bold=True, ncol="H")
crow(ws, 20, "Each extra stop per day is worth (per month)", "=$B$13*$B$14*($B$7-$B$8-($B$9+$B$17)*$B$10-$B$17*$B$12*$B$11)", MONEY, "At your current drive time", ncol="H")
crow(ws, 21, "Cutting 5 drive minutes per stop is worth (per month)", "=$B$16*$B$13*$B$14*5*($B$10+$B$12*$B$11)", MONEY, "Labor + vehicle saved on every stop", ncol="H")

GR = 23
header_row(ws, GR, ["Monthly profit: stops per day (down) x drive minutes between stops (across)", "", "", "", "", "", ""])
ws.merge_cells(start_row=GR, start_column=1, end_row=GR, end_column=7)
c = ws[f"A{GR+1}"]; c.value = "Stops/day ↓   Drive min →"; c.font = F_BOLD; c.alignment = CENTER; c.border = BORDER; c.fill = FILL_CALC
drive = [5, 8, 10, 12, 15, 20]
for j, d in enumerate(drive):
    input_cell(ws, f"{get_column_letter(2 + j)}{GR+1}", d, MIN)
stops = list(range(8, 17))
for i, s in enumerate(stops):
    r = GR + 2 + i
    input_cell(ws, f"A{r}", s, INT)
    for j in range(len(drive)):
        col = get_column_letter(2 + j)
        calc_cell(ws, f"{col}{r}", f"=($A{r}*$B$13*$B$14)*($B$7-$B$8-($B$9+{col}${GR+1})*$B$10-{col}${GR+1}*$B$12*$B$11)-$B$15", MONEY0)
g_first, g_last = GR + 2, GR + 1 + len(stops)
ws.conditional_formatting.add(f"B{g_first}:G{g_last}",
                              FormulaRule(formula=[f"AND($A{g_first}=$B$16,B${GR+1}=$B$17)"], fill=FILL_MARK, font=F_MARK))
ws.conditional_formatting.add(f"B{g_first}:G{g_last}",
                              CellIsRule(operator="lessThan", formula=["0"], fill=FILL_BAD))
note(ws, f"A{g_last+1}", "Teal = your current setting. Red = losing money. Change the blue row/column values to test other ranges.")

HR = g_last + 3
header_row(ws, HR, ["Route hours per day (on-site + drive): red = over your max", "", "", "", "", "", ""])
ws.merge_cells(start_row=HR, start_column=1, end_row=HR, end_column=7)
c = ws[f"A{HR+1}"]; c.value = "Stops/day ↓   Drive min →"; c.font = F_BOLD; c.alignment = CENTER; c.border = BORDER; c.fill = FILL_CALC
for j in range(len(drive)):
    col = get_column_letter(2 + j)
    calc_cell(ws, f"{col}{HR+1}", f"={col}${GR+1}", MIN)
for i in range(len(stops)):
    r = HR + 2 + i
    calc_cell(ws, f"A{r}", f"=A{GR+2+i}", INT)
    for j in range(len(drive)):
        col = get_column_letter(2 + j)
        calc_cell(ws, f"{col}{r}", f"=$A{r}*($B$9+{col}${HR+1})/60", NUM1)
h_first, h_last = HR + 2, HR + 1 + len(stops)
ws.conditional_formatting.add(f"B{h_first}:G{h_last}",
                              CellIsRule(operator="greaterThan", formula=["$B$18"], fill=FILL_BAD))
ws.conditional_formatting.add(f"B{h_first}:G{h_last}",
                              FormulaRule(formula=[f"AND($A{h_first}=$B$16,B${HR+1}=$B$17)"], fill=FILL_MARK, font=F_MARK))

set_widths(ws, {"A": 44, "B": 13, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 58})
printable(ws, landscape=True)

# ------------------------------------------------------- Add-On Price List --
ws = wb.create_sheet("Add-On Price List")
title_block(ws, "Add-On Price List", "One-off jobs priced from labor, overhead, materials and the margin you want", 12)
legend(ws, 4)
irow(ws, 6, "Round prices up to nearest ($)", 5, MONEY0)
crow(ws, 7, "Loaded labor cost per hour (Business Costs)", f"={BC}B9", MONEY)
crow(ws, 8, "Overhead per labor hour (Business Costs)", f"={BC}B43", MONEY)

header_row(ws, 10, ["Service", "Labor hours", "Labor $", "Overhead $", "Materials / chemicals $", "Other (water, disposal) $",
                    "Total cost", "Target margin %", "Price (exact)", "Suggested price", "Profit", "Notes"])
addons = [
    ("Cartridge filter clean", 1.0, 6, 0, 0.40, "Remove, hose, soak if needed, lube o-ring, reassemble, reset pressure"),
    ("DE filter clean (full teardown)", 1.5, 12, 0, 0.40, "Includes DE recharge and grid inspection"),
    ("Salt cell clean", 0.5, 3, 0, 0.40, "Acid soak, rinse, reinstall, check cell reading"),
    ("Green-to-clean — Stage 1 (light green, 2–3 visits)", 3.0, 70, 0, 0.40, "Total labor across visits; chlorine, shock, algaecide, phosphate remover"),
    ("Green-to-clean — Stage 2 (green, can't see bottom, 4–5 visits)", 5.0, 130, 0, 0.40, "Add flocculant and extra filter cleans"),
    ("Green-to-clean — Stage 3 (black swamp, 7+ visits)", 8.0, 220, 40, 0.40, "Consider drain & refill instead. Other = debris haul-off"),
    ("Acid wash (pool already drained)", 4.0, 67, 10, 0.40, "2 techs x 2 hrs. Other = PPE, neutralizer. Add Drain & refill"),
    ("Chlorine wash (pool already drained)", 3.0, 45, 10, 0.40, "Lighter alternative to acid wash"),
    ("Drain & refill", 2.0, 45, 90, 0.40, "Other = water at $6/1,000 gal x 15k. Set to 0 if on the customer's meter. Materials = startup chemicals"),
    ("Equipment install labor — hourly rate", 1.0, 0, 0, 0.45, "Use for anything not listed"),
    ("Variable-speed pump install (labor + fittings)", 2.0, 25, 0, 0.45, "Equipment billed separately"),
    ("Cartridge filter install (labor + plumbing)", 2.5, 35, 0, 0.45, "Equipment billed separately"),
    ("Gas heater install (labor + fittings)", 4.0, 60, 0, 0.45, "Gas line and electrical by licensed trades"),
    ("Salt cell replacement (labor)", 1.0, 5, 0, 0.45, "Cell billed separately"),
    ("One-time cleanup / stand-alone service visit", 1.0, 10, 0, 0.40, "Vacation rental turnovers, pre-party cleanups"),
]
for i, (nm, hrs, mat, oth, mg, n) in enumerate(addons):
    r = 11 + i
    input_cell(ws, f"A{r}", nm)
    input_cell(ws, f"B{r}", hrs, '0.00')
    calc_cell(ws, f"C{r}", f"=B{r}*$B$7", MONEY)
    calc_cell(ws, f"D{r}", f"=B{r}*$B$8", MONEY)
    input_cell(ws, f"E{r}", mat, MONEY)
    input_cell(ws, f"F{r}", oth, MONEY)
    calc_cell(ws, f"G{r}", f"=SUM(C{r}:F{r})", MONEY)
    input_cell(ws, f"H{r}", mg, PCT)
    calc_cell(ws, f"I{r}", f"=IF(H{r}>=1,0,G{r}/(1-H{r}))", MONEY)
    calc_cell(ws, f"J{r}", f"=IF($B$6=0,I{r},CEILING(I{r},$B$6))", MONEY0, True)
    calc_cell(ws, f"K{r}", f"=J{r}-G{r}", MONEY)
    note(ws, f"L{r}", n)
    ws[f"A{r}"].alignment = LEFT
last = 10 + len(addons)
note(ws, f"A{last+2}", "Margin here is on the whole job (labor + overhead + materials). Equipment you resell should be marked up separately.")
note(ws, f"A{last+3}", "Green-to-clean: quote the stage after you see the pool, and put in writing that extra visits are billed at the stand-alone visit rate.")

set_widths(ws, {"A": 52, "B": 11, "C": 11, "D": 12, "E": 14, "F": 14, "G": 12, "H": 12, "I": 12, "J": 13, "K": 11, "L": 60})
ws.freeze_panes = "B11"
printable(ws, landscape=True, title_rows="10:10")

wb.save(OUT / FNAME)
print("wrote", OUT / FNAME)
