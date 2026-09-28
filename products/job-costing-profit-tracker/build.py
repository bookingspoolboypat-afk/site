"""Builds the Job Costing & Profit Tracker workbook into files/.
Run:  python3 products/job-costing-profit-tracker/build.py
"""
import sys, pathlib, datetime
HERE = pathlib.Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parents[0] / "_build"))
from helpers import *  # noqa: F401,F403
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.page import PageMargins

OUT = HERE / "files"
OUT.mkdir(exist_ok=True)
FNAME = "Job-Costing-Profit-Tracker.xlsx"

JL = "'Jobs Log'!"
ST = "Settings!"
MD = "'Monthly Dashboard'!"
JT = "'Job Type Analysis'!"

FIRST, LAST = 6, 305           # Jobs Log data rows (300 rows)
TECH_FIRST, TECH_LAST = 20, 29  # Settings tech list
TYPE_FIRST, TYPE_LAST = 20, 49  # Settings job-type list
STAT_FIRST, STAT_LAST = 20, 25  # Settings status list

FILL_BAD = PatternFill("solid", fgColor="FEE2E2")
FILL_GOOD = PatternFill("solid", fgColor="D1FAE5")
F_BAD = Font(name="Calibri", size=11, color="991B1B", bold=True)
F_GOOD = Font(name="Calibri", size=11, color="065F46", bold=True)
INT = '#,##0'
HRS = '0.00'
DATE = 'm/d/yyyy'
MONTH = 'mmm yyyy'


def col_ref(col, first=FIRST, last=LAST):
    return f"{JL}${col}${first}:${col}${last}"


STATUS_CRIT = f'{col_ref("P")},"<>Cancelled",{col_ref("P")},"<>Quoted"'


def year_crit(year_cell):
    return f'{col_ref("R")},">="&DATE({year_cell},1,1),{col_ref("R")},"<="&DATE({year_cell},12,31)'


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
    label(ws, f"A{r}", text)
    input_cell(ws, f"B{r}", value, fmt)
    if n:
        note(ws, f"{ncol}{r}", n)


def crow(ws, r, text, formula, fmt=None, n=None, bold=False, ncol="C"):
    label(ws, f"A{r}", text, bold)
    calc_cell(ws, f"B{r}", formula, fmt, bold)
    if n:
        note(ws, f"{ncol}{r}", n)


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


def margin_colors(ws, rng, first_row, col):
    """Red < 30%, green > 50%; blank/text cells untouched."""
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(ISNUMBER(${col}{first_row}),${col}{first_row}<0.3)"], fill=FILL_BAD, font=F_BAD))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(ISNUMBER(${col}{first_row}),${col}{first_row}>0.5)"], fill=FILL_GOOD, font=F_GOOD))


# ================================================================ workbook ==
wb = Workbook()

start_here_sheet(
    wb,
    "Job Costing & Profit Tracker",
    [
        "Settings: type your company name, payroll burden, monthly overhead and billable hours (the sheet turns "
        "that into overhead per labor hour), materials markup, the gross margin you want, and sales tax. List "
        "your techs with their hourly wage. Trim the job-type list to your industry or add your own.",
        "Jobs Log: one row per job. Enter date, customer, job type, tech, the price you quoted, hours, materials, "
        "subcontract and other costs, and the status. Labor, overhead, total cost, profit, margin and the "
        "suggested price calculate for you. Type over the 12 example rows; 300 rows are pre-formatted.",
        "Monthly Dashboard: set the year and read jobs, revenue, cost, profit, margin, average ticket and profit "
        "per labor hour by month, plus a year-to-date block with your best month, best and worst margin job "
        "types, open quotes and completed-but-unpaid work.",
        "Job Type Analysis: count, revenue, profit and margin for every job type, so you can see which work "
        "to sell more of and which to re-price or drop.",
        "Techs: hours, revenue produced, gross profit and profit per hour for each tech.",
        "Color code: any margin under 30% turns red, over 50% turns green. Quoted and Cancelled jobs are left "
        "out of the dashboards; everything else counts.",
    ],
    [
        "Margin here is gross margin after labor, overhead per hour, materials, subs and other job costs.",
        "Log hours honestly, including drive time and callbacks. The tracker is only as good as the hours.",
        "Suggested price = (labor + overhead + subs + other) ÷ (1 − target margin) + materials × (1 + markup). "
        "Compare it with what you quoted in the Over/(under) column before you quote the next similar job.",
        "Recurring work (weekly pool service, monthly mowing, monthly cleaning contracts): log one row per "
        "customer per month with the total hours for that month.",
        "If you quote tax-inclusive prices, set Settings → Quoted prices include sales tax? to Yes and the "
        "tracker strips the tax before calculating profit.",
    ],
)
fix_start_here(wb["Start Here"])
printable(wb["Start Here"], landscape=False)

# --------------------------------------------------------------- Settings --
ws = wb.create_sheet("Settings")
title_block(ws, "Settings", "Company numbers, tech list and job types used by every other sheet", 9)
legend(ws, 4)

header_row(ws, 6, ["Company settings", "Value", "Notes"])
irow(ws, 7, "Company name", "Sun Coast Pool & Yard Services")
irow(ws, 8, "Industry", "Pool service", None, "Used for your own reference and the marketplace listings")
dropdown(ws, "B8", ["Pool service", "Landscaping", "Cleaning", "Pressure washing", "Pest control", "Multi-service"])
irow(ws, 9, "Payroll burden %", 0.22, PCT, "Payroll taxes, workers comp, benefits, PTO. 18–30% is typical.")
irow(ws, 10, "Monthly overhead ($)", 2850, MONEY, "Insurance, software, phone, marketing, truck, tools, admin time")
irow(ws, 11, "Billable labor hours per month", 190, INT, "All techs combined, hours you can actually bill for")
crow(ws, 12, "Overhead per labor hour", "=IF(B11=0,0,B10/B11)", MONEY, "Charged to every job hour")
irow(ws, 13, "Materials markup %", 0.25, PCT, "Applied to materials in the suggested price")
irow(ws, 14, "Target gross margin %", 0.45, PCT, "On labor, overhead, subs and other; used for the suggested price")
irow(ws, 15, "Sales tax rate", 0.0725, '0.00%', "Only used if the next line is Yes")
irow(ws, 16, "Quoted prices include sales tax?", "No", None, "Yes = tax is stripped out of the quoted price before profit is calculated")
dropdown(ws, "B16", ["Yes", "No"])
irow(ws, 17, "Default loaded hourly cost (tech not in list)", 28, MONEY, "Used when the Tech cell is blank or not in the list below")

header_row(ws, 19, ["Tech", "Hourly wage", "Loaded hourly cost", "Role / notes"])
techs = [("Marcus", 22, "Lead route tech"), ("Danny", 20, "Route tech / pressure washing"),
         ("Alicia", 24, "Cleaning crew lead"), ("Owner", 35, "What you would pay to replace yourself")]
for i in range(TECH_FIRST, TECH_LAST + 1):
    t = techs[i - TECH_FIRST] if i - TECH_FIRST < len(techs) else ("", None, "")
    input_cell(ws, f"A{i}", t[0])
    input_cell(ws, f"B{i}", t[1], MONEY)
    calc_cell(ws, f"C{i}", f'=IF(A{i}="","",B{i}*(1+$B$9))', MONEY)
    input_cell(ws, f"D{i}", t[2])
note(ws, f"A{TECH_LAST+1}", "Up to 10 techs. Names here feed the Tech dropdown on the Jobs Log and the Techs sheet.")

header_row(ws, 19, ["Job type", "Industry"], start_col=6)
job_types = [
    ("Weekly service (monthly)", "Pool service"), ("Filter clean", "Pool service"), ("Green-to-clean", "Pool service"),
    ("Equipment repair", "Pool service"), ("Equipment install", "Pool service"), ("Acid wash", "Pool service"),
    ("Drain & refill", "Pool service"), ("Salt cell clean", "Pool service"),
    ("Mowing (monthly)", "Landscaping"), ("Yard cleanup", "Landscaping"), ("Mulch install", "Landscaping"),
    ("Irrigation repair", "Landscaping"), ("Tree trimming", "Landscaping"), ("Sod install", "Landscaping"),
    ("Recurring house clean", "Cleaning"), ("Deep clean", "Cleaning"), ("Move-out clean", "Cleaning"),
    ("Commercial clean (monthly)", "Cleaning"),
    ("Driveway & walkway wash", "Pressure washing"), ("House / building wash", "Pressure washing"),
    ("Roof wash", "Pressure washing"), ("Commercial flatwork", "Pressure washing"),
    ("Quarterly pest treatment", "Pest control"), ("One-time pest treatment", "Pest control"),
    ("Termite treatment", "Pest control"), ("Rodent exclusion", "Pest control"), ("Mosquito service", "Pest control"),
]
for i in range(TYPE_FIRST, TYPE_LAST + 1):
    jt = job_types[i - TYPE_FIRST] if i - TYPE_FIRST < len(job_types) else ("", "")
    input_cell(ws, f"F{i}", jt[0])
    input_cell(ws, f"G{i}", jt[1])
note(ws, f"F{TYPE_LAST+1}", "Up to 30 job types. Delete the ones you don't do; add your own. Feeds the Job type dropdown and Job Type Analysis.")

header_row(ws, 19, ["Status"], start_col=9)
statuses = ["Quoted", "Scheduled", "In progress", "Complete", "Paid", "Cancelled"]
for i, s_ in enumerate(statuses):
    c = ws.cell(row=STAT_FIRST + i, column=9, value=s_); c.font = F_BODY; c.border = BORDER; c.fill = FILL_CALC
note(ws, f"I{STAT_LAST+1}", "Quoted and Cancelled are excluded from reports.")

for r in range(7, 18):
    if ws[f"C{r}"].value:
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
ws[f"I{STAT_LAST+1}"].alignment = NOWRAP
ws[f"A{TECH_LAST+1}"].alignment = NOWRAP
ws[f"F{TYPE_LAST+1}"].alignment = NOWRAP
set_widths(ws, {"A": 40, "B": 16, "C": 18, "D": 34, "E": 3, "F": 30, "G": 18, "H": 3, "I": 14})
printable(ws, landscape=True)
ws.page_setup.fitToHeight = 1

# --------------------------------------------------------------- Jobs Log --
ws = wb.create_sheet("Jobs Log")
title_block(ws, "Jobs Log", "One row per job. Blue = type, grey = calculated. Rows 6–305 are ready to use.", 20)
legend(ws, 3, 2)
note(ws, "A4", "Quoted price is the row key: a row with no price is ignored by the reports. Quoted and Cancelled jobs are left out of the dashboards.")
ws["A4"].alignment = NOWRAP
HEAD = ["Date", "Customer", "Job type", "Tech", "Quoted price", "Net revenue", "Hours", "Labor cost", "Overhead",
        "Materials", "Subcontract", "Other", "Total cost", "Gross profit", "Margin %", "Status", "Notes",
        "Month", "Suggested price", "Over / (under) suggested"]
header_row(ws, 5, HEAD)

examples = [
    (datetime.date(2026, 1, 12), "Hernandez residence", "Filter clean", "Marcus", 95, 1.0, 8, 0, 0, "Paid", "Cartridge, 4 elements"),
    (datetime.date(2026, 1, 26), "Oak Park HOA - community pool", "Weekly service (monthly)", "Danny", 320, 3.5, 48, 0, 0, "Paid", "Jan billing, 4 visits, 35k gal"),
    (datetime.date(2026, 2, 3), "Patel residence", "Green-to-clean", "Marcus", 450, 4.0, 95, 0, 0, "Paid", "Stage 2, three visits"),
    (datetime.date(2026, 2, 17), "Rivera residence", "Mowing (monthly)", "Alicia", 180, 2.5, 6, 0, 0, "Paid", "Feb, 4 cuts, front and back"),
    (datetime.date(2026, 3, 5), "Lakeview Dental", "Commercial clean (monthly)", "Alicia", 650, 9.0, 40, 0, 0, "Paid", "2x weekly, after hours"),
    (datetime.date(2026, 3, 22), "Nguyen residence", "Driveway & walkway wash", "Danny", 275, 2.0, 12, 0, 0, "Paid", "1,100 sq ft, surfactant pre-treat"),
    (datetime.date(2026, 4, 8), "Sandoval residence", "Quarterly pest treatment", "Owner", 135, 0.75, 14, 0, 0, "Paid", "Perimeter + garage"),
    (datetime.date(2026, 5, 14), "Whitfield residence", "Equipment install", "Marcus", 1450, 3.5, 1050, 0, 25, "Paid", "VS pump. Quoted under suggested - see last column"),
    (datetime.date(2026, 6, 2), "Brookside Apartments", "House / building wash", "Danny", 900, 6.0, 45, 0, 0, "Paid", "2 buildings, soft wash"),
    (datetime.date(2026, 7, 15), "Kim residence", "Acid wash", "Marcus", 550, 4.0, 70, 0, 20, "Paid", "Customer paid water"),
    (datetime.date(2026, 8, 20), "Delgado residence", "Deep clean", "Alicia", 320, 5.0, 18, 0, 0, "Complete", "Invoice sent 8/21"),
    (datetime.date(2026, 9, 10), "Mesa Verde HOA", "Tree trimming", "Owner", 1800, 6.0, 40, 650, 60, "In progress", "Sub: crane + haul-off"),
]
for r in range(FIRST, LAST + 1):
    ex = examples[r - FIRST] if r - FIRST < len(examples) else None
    d, cust, jt, tech, price, hrs, mat, sub, oth, status, notes_ = ex if ex else (None, None, None, None, None, None, None, None, None, None, None)
    input_cell(ws, f"A{r}", d, DATE)
    input_cell(ws, f"B{r}", cust)
    input_cell(ws, f"C{r}", jt)
    input_cell(ws, f"D{r}", tech)
    input_cell(ws, f"E{r}", price, MONEY)
    calc_cell(ws, f"F{r}", f'=IF(E{r}="","",IF({ST}$B$16="Yes",E{r}/(1+{ST}$B$15),E{r}))', MONEY)
    input_cell(ws, f"G{r}", hrs, HRS)
    calc_cell(ws, f"H{r}", f'=IF(G{r}="","",G{r}*IF(D{r}="",{ST}$B$17,IFERROR(INDEX({ST}$C${TECH_FIRST}:$C${TECH_LAST},MATCH(D{r},{ST}$A${TECH_FIRST}:$A${TECH_LAST},0)),{ST}$B$17)))', MONEY)
    calc_cell(ws, f"I{r}", f'=IF(G{r}="","",G{r}*{ST}$B$12)', MONEY)
    input_cell(ws, f"J{r}", mat, MONEY)
    input_cell(ws, f"K{r}", sub, MONEY)
    input_cell(ws, f"L{r}", oth, MONEY)
    calc_cell(ws, f"M{r}", f'=IF(E{r}="","",SUM(H{r}:L{r}))', MONEY)
    calc_cell(ws, f"N{r}", f'=IF(E{r}="","",F{r}-M{r})', MONEY)
    calc_cell(ws, f"O{r}", f'=IF(E{r}="","",IF(F{r}=0,0,N{r}/F{r}))', PCT, True)
    input_cell(ws, f"P{r}", status)
    input_cell(ws, f"Q{r}", notes_)
    calc_cell(ws, f"R{r}", f'=IF(A{r}="","",DATE(YEAR(A{r}),MONTH(A{r}),1))', MONTH)
    calc_cell(ws, f"S{r}", f'=IF(E{r}="","",IF({ST}$B$14>=1,0,SUM(H{r}:I{r},K{r}:L{r})/(1-{ST}$B$14))+SUM(J{r})*(1+{ST}$B$13))', MONEY)
    calc_cell(ws, f"T{r}", f'=IF(E{r}="","",E{r}-S{r})', '"$"#,##0.00;[Red]-"$"#,##0.00')
    for col in "BCDQ":
        ws[f"{col}{r}"].alignment = LEFT
range_dropdown(ws, f"C{FIRST}:C{LAST}", f"={ST}$F${TYPE_FIRST}:$F${TYPE_LAST}")
range_dropdown(ws, f"D{FIRST}:D{LAST}", f"={ST}$A${TECH_FIRST}:$A${TECH_LAST}")
range_dropdown(ws, f"P{FIRST}:P{LAST}", f"={ST}$I${STAT_FIRST}:$I${STAT_LAST}")
margin_colors(ws, f"O{FIRST}:O{LAST}", FIRST, "O")

set_widths(ws, {"A": 11, "B": 28, "C": 26, "D": 11, "E": 12, "F": 12, "G": 8, "H": 11, "I": 11, "J": 11,
                "K": 12, "L": 10, "M": 12, "N": 12, "O": 10, "P": 12, "Q": 38, "R": 10, "S": 14, "T": 14})
ws.freeze_panes = "C6"
ws.auto_filter.ref = f"A5:T{LAST}"
printable(ws, landscape=True, title_rows="5:5")

# ------------------------------------------------------ Monthly Dashboard --
ws = wb.create_sheet("Monthly Dashboard")
title_block(ws, "Monthly Dashboard", "Revenue, cost, profit and margin by month for the year you choose", 9)
label(ws, "A4", "Dashboard year", True)
input_cell(ws, "B4", 2026, '0')
note(ws, "C4", "Quoted and Cancelled jobs are excluded. Change the year to look back.")
legend(ws, 3)

header_row(ws, 6, ["Month", "Jobs", "Revenue", "Total cost", "Gross profit", "Margin %", "Avg ticket", "Labor hours", "Profit per labor hour"])
for m in range(1, 13):
    r = 6 + m
    calc_cell(ws, f"A{r}", f"=DATE($B$4,{m},1)", MONTH, True)
    calc_cell(ws, f"B{r}", f'=COUNTIFS({col_ref("R")},$A{r},{STATUS_CRIT})', INT)
    calc_cell(ws, f"C{r}", f'=SUMIFS({col_ref("F")},{col_ref("R")},$A{r},{STATUS_CRIT})', MONEY)
    calc_cell(ws, f"D{r}", f'=SUMIFS({col_ref("M")},{col_ref("R")},$A{r},{STATUS_CRIT})', MONEY)
    calc_cell(ws, f"E{r}", f'=SUMIFS({col_ref("N")},{col_ref("R")},$A{r},{STATUS_CRIT})', MONEY)
    calc_cell(ws, f"F{r}", f'=IF(C{r}=0,"",E{r}/C{r})', PCT)
    calc_cell(ws, f"G{r}", f'=IF(B{r}=0,"",C{r}/B{r})', MONEY)
    calc_cell(ws, f"H{r}", f'=SUMIFS({col_ref("G")},{col_ref("R")},$A{r},{STATUS_CRIT})', HRS)
    calc_cell(ws, f"I{r}", f'=IF(H{r}=0,"",E{r}/H{r})', MONEY)
label(ws, "A19", "Year total", True)
for col, fmt in (("B", INT), ("C", MONEY), ("D", MONEY), ("E", MONEY), ("H", HRS)):
    calc_cell(ws, f"{col}19", f"=SUM({col}7:{col}18)", fmt, True)
calc_cell(ws, "F19", '=IF(C19=0,"",E19/C19)', PCT, True)
calc_cell(ws, "G19", '=IF(B19=0,"",C19/B19)', MONEY, True)
calc_cell(ws, "I19", '=IF(H19=0,"",E19/H19)', MONEY, True)
margin_colors(ws, "F7:F19", 7, "F")

Y = "$B$4"
header_row(ws, 21, ["Year-to-date snapshot", "Value", "Notes"])
crow(ws, 22, "Jobs counted", "=B19", INT)
crow(ws, 23, "Revenue", "=C19", MONEY)
crow(ws, 24, "Gross profit", "=E19", MONEY)
crow(ws, 25, "Overall margin", "=F19", PCT, bold=True)
crow(ws, 26, "Average ticket", "=G19", MONEY)
crow(ws, 27, "Profit per labor hour", "=I19", MONEY, "Your true hourly rate after all job costs")
crow(ws, 28, "Best month (gross profit)", '=IF(E19=0,"—",INDEX(A7:A18,MATCH(MAX(E7:E18),E7:E18,0)))', MONTH)
crow(ws, 29, "Best margin job type", f'=IFERROR(INDEX({JT}$A$7:$A$36,MATCH(MAX({JT}$K$7:$K$36),{JT}$K$7:$K$36,0)),"—")', None, "Sell more of this")
crow(ws, 30, "Worst margin job type", f'=IFERROR(INDEX({JT}$A$7:$A$36,MATCH(MIN({JT}$K$7:$K$36),{JT}$K$7:$K$36,0)),"—")', None, "Re-price it, tighten hours, or stop doing it")
crow(ws, 31, "Jobs under 30% margin", f'=COUNTIFS({col_ref("O")},"<0.3",{STATUS_CRIT},{year_crit(Y)})', INT, "Open the Jobs Log and sort by Margin % to find them")
crow(ws, 32, "Jobs over 50% margin", f'=COUNTIFS({col_ref("O")},">0.5",{STATUS_CRIT},{year_crit(Y)})', INT)
crow(ws, 33, "Open quotes (value)", f'=SUMIFS({col_ref("E")},{col_ref("P")},"Quoted",{year_crit(Y)})', MONEY, "Follow these up")
crow(ws, 34, "Completed but not yet paid", f'=SUMIFS({col_ref("F")},{col_ref("P")},"Complete",{year_crit(Y)})', MONEY, "Money you have earned but not collected")
crow(ws, 35, "Scheduled / in progress (value)", f'=SUMIFS({col_ref("F")},{col_ref("P")},"Scheduled",{year_crit(Y)})+SUMIFS({col_ref("F")},{col_ref("P")},"In progress",{year_crit(Y)})', MONEY)
for r in (28, 29, 30):
    ws[f"B{r}"].alignment = LEFT
margin_colors(ws, "B25", 25, "B")

header_row(ws, 37, ["Status", "Jobs", "Value"])
for i in range(STAT_FIRST, STAT_LAST + 1):
    r = 38 + i - STAT_FIRST
    text_calc(ws, f"A{r}", f"={ST}I{i}")
    calc_cell(ws, f"B{r}", f'=COUNTIFS({col_ref("P")},$A{r},{year_crit(Y)})', INT)
    calc_cell(ws, f"C{r}", f'=SUMIFS({col_ref("E")},{col_ref("P")},$A{r},{year_crit(Y)})', MONEY)

set_widths(ws, {"A": 34, "B": 20, "C": 14, "D": 14, "E": 14, "F": 11, "G": 12, "H": 12, "I": 18})
for r in range(22, 36):
    if ws[f"C{r}"].value:
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=9)
ws.merge_cells("C4:I4")
printable(ws, landscape=False)

# ------------------------------------------------------ Job Type Analysis --
ws = wb.create_sheet("Job Type Analysis")
title_block(ws, "Job Type Analysis", "Which work makes money and which does not", 11)
label(ws, "A4", "Year (set on Monthly Dashboard)", True)
calc_cell(ws, "B4", f"={MD}B4", '0')
legend(ws, 3)

header_row(ws, 6, ["Job type", "Industry", "Jobs", "Revenue", "Total cost", "Total profit", "Avg margin",
                   "Avg ticket", "Labor hours", "Profit per hour", "Ranking helper"])
Y = "$B$4"
for i in range(TYPE_FIRST, TYPE_LAST + 1):
    r = 7 + i - TYPE_FIRST
    text_calc(ws, f"A{r}", f'=IF({ST}F{i}="","",{ST}F{i})')
    text_calc(ws, f"B{r}", f'=IF({ST}G{i}="","",{ST}G{i})')
    calc_cell(ws, f"C{r}", f'=IF($A{r}="","",COUNTIFS({col_ref("C")},$A{r},{STATUS_CRIT},{year_crit(Y)}))', INT)
    calc_cell(ws, f"D{r}", f'=IF($A{r}="","",SUMIFS({col_ref("F")},{col_ref("C")},$A{r},{STATUS_CRIT},{year_crit(Y)}))', MONEY)
    calc_cell(ws, f"E{r}", f'=IF($A{r}="","",SUMIFS({col_ref("M")},{col_ref("C")},$A{r},{STATUS_CRIT},{year_crit(Y)}))', MONEY)
    calc_cell(ws, f"F{r}", f'=IF($A{r}="","",SUMIFS({col_ref("N")},{col_ref("C")},$A{r},{STATUS_CRIT},{year_crit(Y)}))', MONEY)
    calc_cell(ws, f"G{r}", f'=IF(OR($A{r}="",C{r}=0),"",IF(D{r}=0,0,F{r}/D{r}))', PCT, True)
    calc_cell(ws, f"H{r}", f'=IF(OR($A{r}="",C{r}=0),"",D{r}/C{r})', MONEY)
    calc_cell(ws, f"I{r}", f'=IF($A{r}="","",SUMIFS({col_ref("G")},{col_ref("C")},$A{r},{STATUS_CRIT},{year_crit(Y)}))', HRS)
    calc_cell(ws, f"J{r}", f'=IF(OR($A{r}="",C{r}=0),"",IF(I{r}=0,0,F{r}/I{r}))', MONEY)
    calc_cell(ws, f"K{r}", f'=IF(OR($A{r}="",C{r}=0),"",G{r})', PCT)
JT_LAST = 7 + TYPE_LAST - TYPE_FIRST  # 36
T = JT_LAST + 1
label(ws, f"A{T}", "All job types", True)
for col, fmt in (("C", INT), ("D", MONEY), ("E", MONEY), ("F", MONEY), ("I", HRS)):
    calc_cell(ws, f"{col}{T}", f"=SUM({col}7:{col}{JT_LAST})", fmt, True)
calc_cell(ws, f"G{T}", f"=IF(D{T}=0,0,F{T}/D{T})", PCT, True)
calc_cell(ws, f"H{T}", f"=IF(C{T}=0,0,D{T}/C{T})", MONEY, True)
calc_cell(ws, f"J{T}", f"=IF(I{T}=0,0,F{T}/I{T})", MONEY, True)
margin_colors(ws, f"G7:G{T}", 7, "G")
note(ws, f"A{T+2}", "Avg margin is profit ÷ revenue for the type (weighted, not a simple average of job margins). The ranking helper feeds best/worst on the dashboard.")

set_widths(ws, {"A": 30, "B": 16, "C": 8, "D": 13, "E": 13, "F": 13, "G": 11, "H": 12, "I": 11, "J": 13, "K": 16})
ws.freeze_panes = "B7"
printable(ws, landscape=True, title_rows="6:6")

# ------------------------------------------------------------------ Techs --
ws = wb.create_sheet("Techs")
title_block(ws, "Techs", "Hours, revenue produced and profit per hour by tech", 10)
label(ws, "A4", "Year (set on Monthly Dashboard)", True)
calc_cell(ws, "B4", f"={MD}B4", '0')
legend(ws, 3)

ws["A4"].alignment = NOWRAP
header_row(ws, 6, ["Tech", "Jobs", "Hours", "Revenue produced", "Labor cost", "Total job cost", "Gross profit",
                   "Profit per hour", "Revenue per hour", "Avg margin"])
for i in range(TECH_FIRST, TECH_LAST + 1):
    r = 7 + i - TECH_FIRST
    text_calc(ws, f"A{r}", f'=IF({ST}A{i}="","",{ST}A{i})')
    calc_cell(ws, f"B{r}", f'=IF($A{r}="","",COUNTIFS({col_ref("D")},$A{r},{STATUS_CRIT},{year_crit(Y)}))', INT)
    calc_cell(ws, f"C{r}", f'=IF($A{r}="","",SUMIFS({col_ref("G")},{col_ref("D")},$A{r},{STATUS_CRIT},{year_crit(Y)}))', HRS)
    calc_cell(ws, f"D{r}", f'=IF($A{r}="","",SUMIFS({col_ref("F")},{col_ref("D")},$A{r},{STATUS_CRIT},{year_crit(Y)}))', MONEY)
    calc_cell(ws, f"E{r}", f'=IF($A{r}="","",SUMIFS({col_ref("H")},{col_ref("D")},$A{r},{STATUS_CRIT},{year_crit(Y)}))', MONEY)
    calc_cell(ws, f"F{r}", f'=IF($A{r}="","",SUMIFS({col_ref("M")},{col_ref("D")},$A{r},{STATUS_CRIT},{year_crit(Y)}))', MONEY)
    calc_cell(ws, f"G{r}", f'=IF($A{r}="","",SUMIFS({col_ref("N")},{col_ref("D")},$A{r},{STATUS_CRIT},{year_crit(Y)}))', MONEY)
    calc_cell(ws, f"H{r}", f'=IF(OR($A{r}="",C{r}=0),"",G{r}/C{r})', MONEY, True)
    calc_cell(ws, f"I{r}", f'=IF(OR($A{r}="",C{r}=0),"",D{r}/C{r})', MONEY)
    calc_cell(ws, f"J{r}", f'=IF(OR($A{r}="",D{r}=0),"",G{r}/D{r})', PCT)
TL = 7 + TECH_LAST - TECH_FIRST  # 16
T = TL + 1
label(ws, f"A{T}", "All techs", True)
for col, fmt in (("B", INT), ("C", HRS), ("D", MONEY), ("E", MONEY), ("F", MONEY), ("G", MONEY)):
    calc_cell(ws, f"{col}{T}", f"=SUM({col}7:{col}{TL})", fmt, True)
calc_cell(ws, f"H{T}", f"=IF(C{T}=0,0,G{T}/C{T})", MONEY, True)
calc_cell(ws, f"I{T}", f"=IF(C{T}=0,0,D{T}/C{T})", MONEY, True)
calc_cell(ws, f"J{T}", f"=IF(D{T}=0,0,G{T}/D{T})", PCT, True)
margin_colors(ws, f"J7:J{T}", 7, "J")
note(ws, f"A{T+2}", "Profit per hour is the number to manage: it combines how fast a tech works with what the jobs they are sent to are worth.")

set_widths(ws, {"A": 22, "B": 8, "C": 10, "D": 16, "E": 13, "F": 14, "G": 13, "H": 14, "I": 15, "J": 12})
printable(ws, landscape=True)

wb.save(OUT / FNAME)
print("wrote", OUT / FNAME)
