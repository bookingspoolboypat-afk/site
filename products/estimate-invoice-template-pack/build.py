"""Builds the Estimate & Invoice Template Pack deliverables into files/."""
import sys, pathlib, datetime, re, subprocess, shutil
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1] / "_build"))
from helpers import *  # noqa

HERE = pathlib.Path(__file__).resolve().parent
OUT = HERE / "files"
OUT.mkdir(exist_ok=True)

DATE = "mmm d, yyyy"
INT = "0"
RED_FILL = PatternFill("solid", fgColor="FEE2E2"); RED_FONT = Font(name="Calibri", size=11, color="991B1B", bold=True)
AMBER_FILL = PatternFill("solid", fgColor="FEF3C7"); AMBER_FONT = Font(name="Calibri", size=11, color="92400E", bold=True)
GREEN_FILL = PatternFill("solid", fgColor="D1FAE5"); GREEN_FONT = Font(name="Calibri", size=11, color="065F46", bold=True)
CO = "Company"
PL = "'Price List'"
TERMS = ["Due on receipt", "Net 7", "Net 15", "Net 30"]
INDUSTRIES = ["Pool", "Landscaping", "Cleaning", "Pressure Washing", "Pest Control"]
UNITS = ["each", "hour", "visit", "month", "job", "sq ft", "linear ft", "cu yd", "room", "zone"]


def text_cell(ws, ref, value, fmt=None, bold=False, align=LEFT):
    c = ws[ref]; c.value = value; c.font = F_BOLD if bold else F_BODY; c.border = BORDER; c.alignment = align
    if fmt: c.number_format = fmt
    return c


def section(ws, ref, text):
    c = ws[ref]; c.value = text; c.font = Font(name="Calibri", size=12, bold=True, color=TEAL)
    return c


def print_setup(ws, landscape=False, area=None, one_page=False, title_rows=None):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1 if one_page else 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.5
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    if area: ws.print_area = area
    if title_rows: ws.print_title_rows = title_rows


# =============================================================== WORKBOOK ==
wb = Workbook()
start_here_sheet(wb, "Estimate & Invoice Generator", [
    "Company: type your business details once — name, address, license number, tax rate, deposit percentage, payment "
    "terms and late fee. Every estimate and invoice pulls from here.",
    "Price List: 30 example services are loaded across pool, landscaping, cleaning, pressure washing and pest control. "
    "Replace them with your own (60 rows). Filter the Industry column to see one trade at a time.",
    "Estimate: fill the blue cells. Pick a service from the dropdown in the Description column and the unit, rate and "
    "tax setting fill in from the Price List — or type your own description and rate for a custom item.",
    "Print or save as PDF (File → Print / Save As → PDF). The page is set up to fit on one letter sheet.",
    "Invoice: same layout. Pick the terms and the due date calculates; enter the amount paid and the balance updates. "
    "A green PAID stamp appears when the balance reaches zero.",
    "Invoice Log: add a row for every invoice you send. Days outstanding and the aging bucket update from today's date, "
    "and the summary at the top shows what is collected, what is owed and how old it is.",
], tips=[
    "Keep this file as your master. For each customer, fill in the Estimate or Invoice, save as PDF, then log it. "
    "If you want to keep every estimate as a spreadsheet, File → Save As with the customer's name.",
    "Unit, Rate and Tax on the line items are blue formula cells: they auto-fill, and you can type over them. "
    "Delete the row's Description to clear it.",
    "Add your logo on the Estimate and Invoice sheets with Insert → Picture, about 1.5 inches wide in the top-right corner.",
    "Whether services are taxable depends on your state. Mark each Price List item Y or N, and use the 'Charge sales tax' "
    "switch on the estimate to turn tax off for a tax-exempt customer.",
    "The Word versions in this pack (Estimate-Template.docx, Invoice-Template.docx) are for when you prefer to type in Word; "
    "the Service Terms insert goes on the back of either.",
])

# ----------------------------------------------------------------- Company --
ws = wb.create_sheet("Company")
title_block(ws, "Company", "Your details — every estimate and invoice pulls from this sheet", 4)
set_widths(ws, {"A": 40, "B": 60, "C": 4, "D": 40})
legend(ws, 3)
section(ws, "A4", "Business details")
rows = [
    (5, "Company name", "Blue Ridge Pool & Lawn Care"),
    (6, "Address line 1", "2210 Industrial Pkwy, Suite B"),
    (7, "City, State ZIP", "Chandler, AZ 85226"),
    (8, "Phone", "(480) 555-0147"),
    (9, "Email", "office@blueridgepools.example"),
    (10, "Website", "www.blueridgepools.example"),
    (11, "License / registration #", "ROC 123456"),
]
for r, k, v in rows:
    label(ws, f"A{r}", k); input_cell(ws, f"B{r}", v)
label(ws, "A12", "Logo"); note(ws, "B12", "Add it on the Estimate and Invoice sheets: Insert → Picture, place it top-right, about 1.5 in wide.")

section(ws, "A14", "Defaults")
label(ws, "A15", "Default payment terms"); input_cell(ws, "B15", "Net 15"); dropdown(ws, "B15", TERMS)
label(ws, "A16", "Sales tax rate"); input_cell(ws, "B16", 0.083, PCT, note="Enter 0 if you do not charge tax. Whether labor is taxable depends on your state.")
label(ws, "A17", "Deposit required to schedule (% of estimate total)"); input_cell(ws, "B17", 0.3, "0%")
label(ws, "A18", "Accepted payment methods"); input_cell(ws, "B18", "Check, Zelle, Venmo, credit card (3% fee), cash")
label(ws, "A19", "Late fee (% per month on overdue balances)"); input_cell(ws, "B19", 0.015, PCT)
label(ws, "A20", "Estimates valid for (days)"); input_cell(ws, "B20", 30, INT)
label(ws, "A21", "Default estimate notes / terms"); input_cell(ws, "B21",
    "Price includes labor and materials listed above. Work not listed is billed at $95/hr plus materials with your approval. "
    "Deposit due to schedule; balance due on completion. Full terms on the back.")
label(ws, "A22", "Default invoice notes"); input_cell(ws, "B22",
    "Thank you for your business. Please include the invoice number with your payment. Questions? Call or text the office.")
for r in (21, 22):
    ws.row_dimensions[r].height = 48; ws[f"B{r}"].alignment = LEFT

section(ws, "A24", "Payment terms lookup  (used to calculate invoice due dates)")
header_row(ws, 25, ["Terms", "Days until due"])
for i, (t, d) in enumerate(zip(TERMS, [0, 7, 15, 30])):
    text_cell(ws, f"A{26 + i}", t); input_cell(ws, f"B{26 + i}", d, INT)
ws.freeze_panes = "A4"
print_setup(ws, area="A1:B29")

# --------------------------------------------------------------- Price List --
ws = wb.create_sheet("Price List")
title_block(ws, "Price List", "Your services and rates — the Estimate and Invoice dropdowns read the Description column", 6)
set_widths(ws, {"A": 18, "B": 46, "C": 11, "D": 12, "E": 13, "F": 44})
legend(ws, 3)
PL0, PL1 = 5, 64
header_row(ws, 4, ["Industry", "Service description", "Unit", "Rate", "Taxable (Y/N)", "Notes"])
services = [
    ("Pool", "Weekly pool service (chemicals included)", "month", 165, "N", "Up to 20,000 gal; larger pools quoted"),
    ("Pool", "Green-to-clean algae treatment", "job", 350, "N", "Includes shock, brushing, 2 follow-up visits"),
    ("Pool", "Filter clean (cartridge or DE)", "each", 95, "N", ""),
    ("Pool", "Salt cell clean & inspect", "each", 75, "N", ""),
    ("Pool", "Pool drain & refill", "job", 450, "N", "Water not included"),
    ("Pool", "Equipment repair labor", "hour", 95, "N", "Parts billed separately at cost + 20%"),
    ("Landscaping", "Weekly lawn mowing (up to 1/4 acre)", "visit", 55, "N", "Mow, edge, blow"),
    ("Landscaping", "Shrub & hedge trimming", "hour", 65, "N", "Debris haul-off included"),
    ("Landscaping", "Mulch installed", "cu yd", 85, "Y", "Material + labor"),
    ("Landscaping", "Sod installation", "sq ft", 2.25, "Y", "Includes grading and starter fertilizer"),
    ("Landscaping", "Irrigation repair labor", "hour", 85, "N", "Parts extra"),
    ("Landscaping", "Seasonal cleanup", "job", 275, "N", "Leaves, beds, gutters at grade"),
    ("Cleaning", "Standard house cleaning (up to 2,000 sq ft)", "visit", 160, "N", "Recurring rate; first clean at deep-clean rate"),
    ("Cleaning", "Deep clean", "visit", 320, "N", "Baseboards, inside cabinets, appliances"),
    ("Cleaning", "Move-in / move-out clean", "job", 425, "N", "Empty home"),
    ("Cleaning", "Window cleaning — interior", "each", 8, "N", "Per pane, ground floor"),
    ("Cleaning", "Carpet cleaning", "room", 60, "N", "Up to 250 sq ft per room"),
    ("Cleaning", "Office cleaning (up to 3,000 sq ft)", "visit", 120, "N", "After hours"),
    ("Pressure Washing", "Driveway / concrete wash", "sq ft", 0.25, "N", "Minimum $150"),
    ("Pressure Washing", "House soft wash — 1 story", "job", 325, "N", "Up to 2,500 sq ft"),
    ("Pressure Washing", "House soft wash — 2 story", "job", 475, "N", ""),
    ("Pressure Washing", "Deck / fence wash", "sq ft", 0.75, "N", "Sealing quoted separately"),
    ("Pressure Washing", "Roof soft wash", "sq ft", 0.5, "N", "Shingle or tile"),
    ("Pressure Washing", "Gutter cleaning", "linear ft", 1.5, "N", "Minimum $125"),
    ("Pest Control", "Initial pest service", "job", 175, "N", "Interior + exterior"),
    ("Pest Control", "Quarterly pest control", "visit", 125, "N", "Exterior; interior on request"),
    ("Pest Control", "Termite inspection", "each", 95, "N", "Written report"),
    ("Pest Control", "Rodent exclusion", "job", 450, "N", "Seal entry points + 2 follow-ups"),
    ("Pest Control", "Mosquito treatment", "visit", 85, "N", "Monthly, April–October"),
    ("Pest Control", "Bed bug heat treatment", "room", 550, "N", ""),
]
for i in range(PL1 - PL0 + 1):
    r = PL0 + i
    ind, desc, unit, rate, tax, nt = services[i] if i < len(services) else (None,) * 6
    input_cell(ws, f"A{r}", ind); input_cell(ws, f"B{r}", desc); input_cell(ws, f"C{r}", unit)
    input_cell(ws, f"D{r}", rate, MONEY); input_cell(ws, f"E{r}", tax).alignment = CENTER; input_cell(ws, f"F{r}", nt)
dropdown(ws, f"A{PL0}:A{PL1}", INDUSTRIES); dropdown(ws, f"C{PL0}:C{PL1}", UNITS); dropdown(ws, f"E{PL0}:E{PL1}", ["Y", "N"])
ws.auto_filter.ref = f"A4:F{PL1}"
note(ws, "A66", "Descriptions must be unique — the estimate looks up the rate by description. Rates are examples; replace them with yours.")
ws.freeze_panes = "A5"
print_setup(ws, area=f"A1:F{PL1}", title_rows="4:4")


# ------------------------------------------------------ Estimate / Invoice --
def doc_sheet(ws, kind):
    inv = kind == "Invoice"
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 4.5, "B": 44, "C": 7, "D": 9, "E": 13, "F": 6, "G": 14})
    ws.row_dimensions[1].height = 32
    big = Font(name="Calibri", size=18, bold=True, color=NAVY)
    c = ws["A1"]; c.value = f"={CO}!$B$5"; c.font = big; ws.merge_cells("A1:D1")
    c = ws["E1"]; c.value = kind.upper(); c.font = Font(name="Calibri", size=22, bold=True, color=TEAL)
    c.alignment = Alignment(horizontal="right", vertical="center"); ws.merge_cells("E1:G1")
    for r, f in ((2, f"={CO}!$B$6"), (3, f"={CO}!$B$7"), (4, f'={CO}!$B$8&"   ·   "&{CO}!$B$9'),
                 (5, f'=IF({CO}!$B$11="","","License # "&{CO}!$B$11)'), (6, f"={CO}!$B$10")):
        c = ws[f"A{r}"]; c.value = f; c.font = F_BODY; ws.merge_cells(f"A{r}:D{r}")
    right = ([("Invoice #", "INV-2026-0187", None), ("Invoice date", datetime.date(2026, 9, 28), DATE),
              ("Terms", f"={CO}!$B$15", None), ("Due date", f'=IF(ISNUMBER(F3),F3+IFERROR(VLOOKUP(F4,{CO}!$A$26:$B$29,2,FALSE),0),"")', DATE),
              ("Estimate ref", "EST-1042", None)] if inv else
             [("Estimate #", "EST-1042", None), ("Date", datetime.date(2026, 9, 28), DATE),
              ("Valid until", f'=IF(ISNUMBER(F3),F3+{CO}!$B$20,"")', DATE), ("Prepared by", "Mike R.", None), ("Job / PO ref", "Season start-up", None)])
    for i, (lab, val, fmt) in enumerate(right):
        r = 2 + i
        c = ws[f"E{r}"]; c.value = lab; c.font = F_BOLD; c.alignment = Alignment(horizontal="right", vertical="center")
        if isinstance(val, str) and val.startswith("=IF("):
            calc_cell(ws, f"F{r}", val, fmt)
        else:
            input_cell(ws, f"F{r}", val, fmt)
        ws.merge_cells(f"F{r}:G{r}")
    if inv: dropdown(ws, "F4", TERMS)

    for ref, txt in (("A8", "BILL TO"), ("D8", "JOB SITE & DESCRIPTION")):
        c = ws[ref]; c.value = txt; c.font = F_HEAD; c.fill = FILL_ACCENT; c.alignment = LEFT
    ws.merge_cells("A8:C8"); ws.merge_cells("D8:G8")
    cust = ["Sarah Johnson", "1420 Palm Ave", "Mesa, AZ 85201", "(480) 555-0199", "sarah.j@example.com"]
    for i, v in enumerate(cust):
        input_cell(ws, f"A{9 + i}", v); ws.merge_cells(f"A{9 + i}:C{9 + i}")
    input_cell(ws, "D9", "Same as billing address"); ws.merge_cells("D9:G9")
    input_cell(ws, "D10", "Season start-up: clear algae bloom, clean cartridge filter and salt cell, replace pump lid o-ring, "
               "then begin weekly service." if not inv else
               "Season start-up completed Sep 26: algae cleared, filter and cell cleaned, pump lid o-ring replaced. "
               "Weekly service begins Oct 1.")
    ws.merge_cells("D10:G13"); ws["D10"].alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    for r in range(9, 14): ws.row_dimensions[r].height = 17

    header_row(ws, 15, ["Line", "Description", "Qty", "Unit", "Rate", "Tax", "Amount"])
    ws.row_dimensions[15].height = 20
    L0, L1 = 16, 30
    lines = [("Green-to-clean algae treatment", 1), ("Filter clean (cartridge or DE)", 1), ("Salt cell clean & inspect", 1),
             ("Weekly pool service (chemicals included)", 1)]
    custom = ("Pump lid o-ring (part)", 1, "each", 24, "Y")
    for i in range(L1 - L0 + 1):
        r = L0 + i
        text_cell(ws, f"A{r}", i + 1, INT, align=CENTER)
        desc, qty = lines[i] if i < len(lines) else (None, None)
        if i == len(lines):
            desc, qty, unit, rate, tax = custom
            input_cell(ws, f"B{r}", desc); input_cell(ws, f"C{r}", qty, "0.##"); input_cell(ws, f"D{r}", unit)
            input_cell(ws, f"E{r}", rate, MONEY); input_cell(ws, f"F{r}", tax)
        else:
            input_cell(ws, f"B{r}", desc); input_cell(ws, f"C{r}", qty, "0.##")
            input_cell(ws, f"D{r}", f'=IFERROR(VLOOKUP(B{r},{PL}!$B${PL0}:$E${PL1},2,FALSE),"")')
            input_cell(ws, f"E{r}", f'=IFERROR(VLOOKUP(B{r},{PL}!$B${PL0}:$E${PL1},3,FALSE),"")', MONEY)
            input_cell(ws, f"F{r}", f'=IF(B{r}="","",IFERROR(VLOOKUP(B{r},{PL}!$B${PL0}:$E${PL1},4,FALSE),"N"))')
        ws[f"F{r}"].alignment = CENTER; ws[f"D{r}"].alignment = CENTER
        calc_cell(ws, f"G{r}", f'=IF(AND(ISNUMBER(C{r}),ISNUMBER(E{r})),ROUND(C{r}*E{r},2),"")', MONEY)
    dv = DataValidation(type="list", formula1=f"{PL}!$B${PL0}:$B${PL1}", allow_blank=True, showErrorMessage=False,
                        showInputMessage=True, promptTitle="Service", prompt="Pick from the Price List or type a custom description.")
    ws.add_data_validation(dv); dv.add(f"B{L0}:B{L1}")
    dropdown(ws, f"F{L0}:F{L1}", ["Y", "N"])

    # totals
    T = 32
    tax_sum = f"SUMIF(F{L0}:F{L1},\"Y\",G{L0}:G{L1})"
    tot = [("Subtotal", f"=SUM(G{L0}:G{L1})", False, "calc"),
           ("Discount", 0, False, "input"),
           (f'="Sales tax ("&TEXT({CO}!$B$16,"0.0%")&")"', f'=IF(F{T + 2}="Y",ROUND(({tax_sum}-IF(G{T}>0,G{T + 1}*{tax_sum}/G{T},0))*{CO}!$B$16,2),0)', False, "calc"),
           ("TOTAL", f"=G{T}-G{T + 1}+G{T + 2}", True, "calc")]
    if inv:
        tot += [("Amount paid", 0, False, "input"), ("BALANCE DUE", f"=G{T + 3}-N(G{T + 4})", True, "calc")]
    else:
        tot += [(f'="Deposit due ("&TEXT({CO}!$B$17,"0%")&")"', f"=ROUND(G{T + 3}*{CO}!$B$17,2)", True, "calc")]
    for i, (lab, val, bold, kind_) in enumerate(tot):
        r = T + i
        c = ws[f"E{r}"]; c.value = lab; c.font = F_BOLD if bold else F_BODY
        c.alignment = Alignment(horizontal="right", vertical="center"); ws.merge_cells(f"E{r}:F{r}") if i != 2 else None
        (input_cell if kind_ == "input" else calc_cell)(ws, f"G{r}", val, MONEY, **({} if kind_ == "input" else {"bold": bold}))
    c = input_cell(ws, f"F{T + 2}", "Y"); c.alignment = CENTER; dropdown(ws, f"F{T + 2}", ["Y", "N"])
    ws[f"F{T + 2}"].comment = Comment("Y = charge sales tax on taxable lines. N = tax-exempt customer.", BRAND)
    c = ws[f"A{T}"]; c.value = "NOTES & TERMS"; c.font = F_BOLD
    input_cell(ws, f"A{T + 1}", f"={CO}!$B$22" if inv else f"={CO}!$B$21")
    ws.merge_cells(f"A{T + 1}:D{T + 4}"); ws[f"A{T + 1}"].alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    last = T + len(tot)
    if inv:
        c = ws[f"A{T + 6}"]; c.value = f'=IF(AND(G{T + 3}>0,G{T + 5}<=0),"PAID — THANK YOU","")'
        c.font = Font(name="Calibri", size=24, bold=True, color="047857"); c.alignment = CENTER
        ws.merge_cells(f"A{T + 6}:D{T + 7}"); ws.row_dimensions[T + 6].height = 22; ws.row_dimensions[T + 7].height = 22
        r = T + 8
        c = ws[f"A{r}"]; c.font = F_NOTE; ws.merge_cells(f"A{r}:G{r}")
        c.value = f'="Balances unpaid after "&TEXT(F5,"mmm d, yyyy")&" accrue a late fee of "&TEXT({CO}!$B$19,"0.0%")&" per month. Make checks payable to "&{CO}!$B$5&"."'
        c = ws[f"A{r + 1}"]; c.value = f'="Payment methods: "&{CO}!$B$18'; c.font = F_NOTE; ws.merge_cells(f"A{r + 1}:G{r + 1}")
        end = r + 1
    else:
        r = last + 2
        c = ws[f"A{r}"]; c.value = "Accepted by (customer signature):  ______________________________________"; c.font = F_BODY; ws.merge_cells(f"A{r}:D{r}")
        c = ws[f"E{r}"]; c.value = "Date:  __________________"; c.font = F_BODY; ws.merge_cells(f"E{r}:G{r}")
        ws.row_dimensions[r].height = 26; ws[f"A{r}"].alignment = Alignment(vertical="bottom"); ws[f"E{r}"].alignment = Alignment(vertical="bottom")
        c = ws[f"A{r + 1}"]; c.value = "Signing accepts this estimate and the notes & terms above. Prices are valid until the date shown; the deposit reserves your spot on the schedule."
        c.font = F_NOTE; ws.merge_cells(f"A{r + 1}:G{r + 1}")
        c = ws[f"A{r + 2}"]; c.value = f'="Payment methods: "&{CO}!$B$18'; c.font = F_NOTE; ws.merge_cells(f"A{r + 2}:G{r + 2}")
        end = r + 2
    ws.freeze_panes = None
    print_setup(ws, area=f"A1:G{end}", one_page=True)
    ws.page_setup.fitToHeight = 1


doc_sheet(wb.create_sheet("Estimate"), "Estimate")
doc_sheet(wb.create_sheet("Invoice"), "Invoice")

# -------------------------------------------------------------- Invoice Log --
ws = wb.create_sheet("Invoice Log")
title_block(ws, "Invoice Log", "Every invoice you send — days outstanding and aging update from today's date", 11)
set_widths(ws, {"A": 15, "B": 26, "C": 13, "D": 13, "E": 12, "F": 12, "G": 12, "H": 11, "I": 12, "J": 10, "K": 34})
legend(ws, 3)
H, L0, L1 = 17, 18, 77
section(ws, "A4", "Summary")
header_row(ws, 5, ["Totals", "", "Amount", "Invoices"]); ws.merge_cells("A5:B5")
header_row(ws, 5, ["Aging (open balances)", "", "Amount", "Invoices"], start_col=6); ws.merge_cells("F5:G5")
st, bal, amt, paid, days, bucket = (f"$H${L0}:$H${L1}", f"$G${L0}:$G${L1}", f"$E${L0}:$E${L1}", f"$F${L0}:$F${L1}", f"$I${L0}:$I${L1}", f"$J${L0}:$J${L1}")
text_cell(ws, "A6", "Total invoiced (excl. void)"); ws.merge_cells("A6:B6")
calc_cell(ws, "C6", f'=SUMIF({st},"<>Void",{amt})', MONEY); calc_cell(ws, "D6", f'=COUNTIFS($A${L0}:$A${L1},"<>",{st},"<>Void")', INT)
text_cell(ws, "A7", "Total collected"); ws.merge_cells("A7:B7")
calc_cell(ws, "C7", f'=SUMIF({st},"<>Void",{paid})', MONEY); calc_cell(ws, "D7", f'=COUNTIF({st},"Paid")', INT)
text_cell(ws, "A8", "Total outstanding", bold=True); ws.merge_cells("A8:B8")
calc_cell(ws, "C8", f'=SUMIFS({bal},{bal},">0",{st},"<>Void",{st},"<>Paid")', MONEY, bold=True)
calc_cell(ws, "D8", f'=COUNTIFS({bal},">0",{st},"<>Void",{st},"<>Paid")', INT, bold=True)
text_cell(ws, "A9", "Average days outstanding (open invoices)"); ws.merge_cells("A9:B9")
calc_cell(ws, "C9", f'=IFERROR(ROUND(AVERAGE({days}),0),0)', INT); calc_cell(ws, "D9", None)
for i, b in enumerate(["0–30", "31–60", "61–90", "90+"]):
    r = 6 + i
    text_cell(ws, f"F{r}", f"{b} days", bold=(b == "90+")); ws.merge_cells(f"F{r}:G{r}")
    calc_cell(ws, f"H{r}", f'=SUMIF({bucket},"{b}",{bal})', MONEY, bold=(b == "90+"))
    calc_cell(ws, f"I{r}", f'=COUNTIF({bucket},"{b}")', INT, bold=(b == "90+"))
ws.conditional_formatting.add("H9:I9", CellIsRule(operator="greaterThan", formula=["0"], fill=RED_FILL, font=RED_FONT))
note(ws, "A11", "Days outstanding = today − due date for invoices not marked Paid or Void (0 if not yet due). Aging buckets: 0–30 (includes not-yet-due), 31–60, 61–90, 90+.")
note(ws, "A12", "Status: Unpaid = nothing received · Partial = some received · Paid = balance zero · Void = cancelled (excluded from totals).")

header_row(ws, H, ["Invoice #", "Customer", "Invoice date", "Due date", "Amount", "Paid", "Balance", "Status", "Days outstanding", "Aging", "Notes"])
D = datetime.date
log = [
    ("INV-2026-0170", "Lee, Amy", D(2026, 6, 10), D(2026, 6, 25), 165, 0, "Void", "Cancelled — moved out"),
    ("INV-2026-0176", "Johnson, Sarah", D(2026, 7, 6), D(2026, 7, 21), 435, 435, "Paid", "Zelle 7/18"),
    ("INV-2026-0177", "Alvarez, Marco", D(2026, 7, 13), D(2026, 7, 28), 165, 165, "Paid", "Card"),
    ("INV-2026-0178", "Desert Ridge HOA", D(2026, 6, 1), D(2026, 7, 1), 1250, 0, "Unpaid", "Net 30 — sent to property manager, second notice 8/15"),
    ("INV-2026-0179", "Patel, Nina", D(2026, 5, 15), D(2026, 5, 30), 320, 100, "Partial", "$100 check 6/20; promised balance by 10/1"),
    ("INV-2026-0180", "Kim, Daniel", D(2026, 8, 3), D(2026, 8, 18), 165, 165, "Paid", ""),
    ("INV-2026-0181", "Brooks, Terry", D(2026, 8, 10), D(2026, 8, 10), 850, 0, "Unpaid", "Due on receipt — pump repair"),
    ("INV-2026-0182", "Sunrise Apartments", D(2026, 8, 17), D(2026, 9, 16), 2400, 1200, "Partial", "50% deposit received"),
    ("INV-2026-0183", "Nguyen, Linh", D(2026, 8, 24), D(2026, 9, 8), 475, 0, "Unpaid", "Reminder sent 9/15"),
    ("INV-2026-0184", "Ortiz, Ramon", D(2026, 9, 1), D(2026, 9, 16), 165, 165, "Paid", "Venmo"),
    ("INV-2026-0185", "Whitfield, Dana", D(2026, 9, 8), D(2026, 9, 23), 275, 0, "Unpaid", ""),
    ("INV-2026-0186", "Carter, James", D(2026, 9, 15), D(2026, 9, 30), 350, 0, "Unpaid", ""),
    ("INV-2026-0187", "Johnson, Sarah", D(2026, 9, 28), D(2026, 10, 13), 710.99, 0, "Unpaid", "Season start-up"),
]
for i in range(L1 - L0 + 1):
    r = L0 + i
    n, cu, d1, d2, a, p, s, nt = log[i] if i < len(log) else (None,) * 8
    input_cell(ws, f"A{r}", n); input_cell(ws, f"B{r}", cu); input_cell(ws, f"C{r}", d1, DATE); input_cell(ws, f"D{r}", d2, DATE)
    input_cell(ws, f"E{r}", a, MONEY); input_cell(ws, f"F{r}", p, MONEY)
    calc_cell(ws, f"G{r}", f'=IF(E{r}="","",E{r}-N(F{r}))', MONEY)
    input_cell(ws, f"H{r}", s).alignment = CENTER
    calc_cell(ws, f"I{r}", f'=IF(OR(D{r}="",H{r}="Paid",H{r}="Void"),"",MAX(0,TODAY()-D{r}))', INT).alignment = CENTER
    calc_cell(ws, f"J{r}", f'=IF(I{r}="","",IF(I{r}<=30,"0–30",IF(I{r}<=60,"31–60",IF(I{r}<=90,"61–90","90+"))))').alignment = CENTER
    input_cell(ws, f"K{r}", nt)
dropdown(ws, f"H{L0}:H{L1}", ["Unpaid", "Partial", "Paid", "Void"])
ws.conditional_formatting.add(f"J{L0}:J{L1}", CellIsRule(operator="equal", formula=['"90+"'], fill=RED_FILL, font=RED_FONT))
ws.conditional_formatting.add(f"J{L0}:J{L1}", CellIsRule(operator="equal", formula=['"61–90"'], fill=AMBER_FILL, font=AMBER_FONT))
ws.conditional_formatting.add(f"H{L0}:H{L1}", CellIsRule(operator="equal", formula=['"Paid"'], fill=GREEN_FILL, font=GREEN_FONT))
ws.conditional_formatting.add(f"H{L0}:H{L1}", CellIsRule(operator="equal", formula=['"Void"'], fill=FILL_CALC, font=F_NOTE))
ws.auto_filter.ref = f"A{H}:K{L1}"
ws.freeze_panes = f"C{L0}"
print_setup(ws, landscape=True, area=f"A1:K{L1}", title_rows=f"{H}:{H}")

xlsx_path = OUT / "Estimate-and-Invoice-Generator.xlsx"
wb.save(xlsx_path)
print("wrote", xlsx_path)


# ==================================================================== DOCX ==
from docx.enum.text import WD_COLOR_INDEX  # noqa
from docx.enum.table import WD_TABLE_ALIGNMENT as _WTA  # noqa

BR = re.compile(r"(\[[^\]]+\])")


def seg(par, text, size=None, bold=False, color=None):
    """Adds text to a paragraph, highlighting every [BRACKETED] token."""
    for part in BR.split(text):
        if not part: continue
        r = par.add_run(part); r.bold = bold
        if size: r.font.size = Pt(size)
        if color: r.font.color.rgb = RGBColor.from_string(color)
        if BR.fullmatch(part): r.font.highlight_color = WD_COLOR_INDEX.YELLOW
    return par


def cell_text(cell, lines, size=10, align=None):
    cell.text = ""
    for i, (txt, bold) in enumerate(lines):
        p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
        p.paragraph_format.space_after = Pt(1)
        if align is not None: p.alignment = align
        seg(p, txt, size=size, bold=bold)


def set_widths_docx(t, widths):
    t.autofit = False
    for j, w in enumerate(widths):
        t.columns[j].width = Inches(w)
        for row in t.rows: row.cells[j].width = Inches(w)


def plain_table(d, rows, widths):
    t = d.add_table(rows=len(rows), cols=len(rows[0])); t.alignment = _WTA.CENTER
    for i, row in enumerate(rows):
        for j, lines in enumerate(row):
            cell_text(t.rows[i].cells[j], lines, align=(WD_ALIGN_PARAGRAPH.RIGHT if j == len(row) - 1 and len(row) == 2 else None))
    set_widths_docx(t, widths)
    return t


def money_doc(kind):
    inv = kind == "Invoice"
    d = new_doc(kind)
    for s_ in d.sections:
        s_.top_margin = s_.bottom_margin = Inches(0.7); s_.left_margin = s_.right_margin = Inches(0.9)
    d.paragraphs[0].paragraph_format.space_after = Pt(4)
    right = ([("Invoice #: [1001]", True), ("Invoice date: [Date]", False), ("Terms: [Net 15]", False),
              ("Due date: [Date]", True), ("Estimate ref: [EST-####]", False)] if inv else
             [("Estimate #: [1001]", True), ("Date: [Date]", False), ("Valid until: [Date + 30 days]", True),
              ("Prepared by: [Name]", False), ("Job / PO ref: [optional]", False)])
    plain_table(d, [[[("[YOUR COMPANY NAME]", True), ("[Street address]", False), ("[City, State ZIP]", False),
                      ("[Phone]  ·  [Email]  ·  [Website]", False), ("License # [XXXXXX]", False)], right]], [4.1, 2.6])
    d.add_paragraph().paragraph_format.space_after = Pt(0)
    plain_table(d, [[[("BILL TO", True), ("[Customer name]", False), ("[Street address]", False), ("[City, State ZIP]", False), ("[Phone]  ·  [Email]", False)],
                     [("JOB SITE & DESCRIPTION", True), ("[Job site address or 'same as billing']", False),
                      ("[One or two lines describing the work" + (" performed and the date completed]" if inv else " to be done]"), False)]]], [3.35, 3.35])
    for row in d.tables[-1].rows:
        for c in row.cells: shade(c, GREY)
    d.add_paragraph().paragraph_format.space_after = Pt(0)
    t = table(d, ["#", "Description", "Qty", "Unit", "Rate", "Amount"],
              [[str(i), "", "", "", "", ""] for i in range(1, 11)], [0.4, 3.3, 0.6, 0.75, 0.8, 0.85])
    set_widths_docx(t, [0.4, 3.3, 0.6, 0.75, 0.8, 0.85])
    for row in t.rows[1:]:
        row.height = Inches(0.26)
        for c in row.cells: c.paragraphs[0].paragraph_format.space_after = Pt(0)
    totals = [("Subtotal", False), ("Discount", False), ("Sales tax ([RATE]%) on taxable lines", False), ("TOTAL", True)]
    totals += [("Amount paid", False), ("BALANCE DUE", True)] if inv else [("Deposit due to schedule ([DEPOSIT]%)", True)]
    for lab, bold in totals:
        row = t.add_row(); m = row.cells[1].merge(row.cells[4])
        cell_text(m, [(lab, bold)], align=WD_ALIGN_PARAGRAPH.RIGHT)
        row.cells[0].text = ""; cell_text(row.cells[5], [("$", bold)])
        for c in (m, row.cells[5]): shade(c, GREY)
    h = d.add_paragraph(); seg(h, "Notes & terms", bold=True, color=NAVY)
    if inv:
        seg(d.add_paragraph(), "Thank you for your business. Please include the invoice number with your payment. Balances unpaid after the due date accrue a late fee of [1.5]% per month. Make checks payable to [YOUR COMPANY NAME].", size=10)
        seg(d.add_paragraph(), "Payment methods: [check, Zelle, Venmo, credit card (3% fee)]", size=10)
        p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        seg(p, "[Delete this line, or replace with 'PAID — THANK YOU' once the balance is zero]", size=12, bold=True, color="047857")
    else:
        seg(d.add_paragraph(), "Price includes labor and materials listed above. Work not listed is billed at [$95]/hr plus materials with your approval. A deposit of [30]% is due to schedule; balance due on completion. Full terms on the back.", size=10)
        seg(d.add_paragraph(), "Payment methods: [check, Zelle, Venmo, credit card (3% fee)]", size=10)
        d.add_paragraph()
        p = fill_line(d, "Accepted by (customer signature)", 26); p.add_run("     "); r = p.add_run("Date: "); r.bold = True; p.add_run("_" * 12)
        for r_ in p.runs: r_.font.size = Pt(10)
        seg(d.add_paragraph(), "Signing accepts this estimate and the terms above. Prices are valid until the date shown; the deposit reserves your spot on the schedule.", size=9, color="6B7280")
    return d


money_doc("Estimate").save(OUT / "Estimate-Template.docx")
money_doc("Invoice").save(OUT / "Invoice-Template.docx")

# ----------------------------------------------------------- Terms insert --
d = new_doc("Service Terms & Conditions", "Attach to the back of estimates and invoices. Replace the [BRACKETED] items.")
for s in d.sections:
    s.top_margin = s.bottom_margin = Inches(0.7); s.left_margin = s.right_margin = Inches(0.85)
seg(d.add_paragraph(), 'These terms are part of every estimate, work order and invoice from [COMPANY NAME] ("we", "us"). By accepting an estimate, scheduling service or paying an invoice, you ("the customer") agree to them.', size=9.5)
terms = [
    ("1. Scope of work", "We will do only the work described in the estimate. Anything not listed — extra visits, additional areas, repairs found on site, hauling, permits — is outside the scope and is quoted separately."),
    ("2. Changes and extras", "If you ask for changes, or we find conditions that need extra work (for example [failed equipment, hidden damage, heavier growth than quoted]), we will tell you before proceeding whenever practical. Approved extras are billed at [$95]/hour plus materials, or as quoted in writing. Approval by text or email counts."),
    ("3. Payment", "Estimates are valid for [30] days. A deposit of [30]% is due to schedule any job over [$500]. Balances are due [on completion / within 15 days of the invoice date]. Recurring service is billed [monthly in advance]. Late balances accrue [1.5]% per month, and we may pause service until the account is current. We accept [check, Zelle, Venmo and cards]; card payments carry a [3]% processing fee. Returned checks are charged [$35]."),
    ("4. Cancellation and rescheduling", "Please give us [24 hours'] notice to cancel or move a visit. Visits cancelled with less notice, or where we cannot get in, are billed at [50% of the visit rate]. Either of us can end recurring service with [14 days'] written notice; prepaid amounts for service not performed are refunded."),
    ("5. Weather, access and site conditions", "We work in most weather but will reschedule for lightning, high wind, extreme heat or anything that makes the job unsafe or the result poor. You agree to provide safe access: gates unlocked, [water and power available], pets secured, and vehicles and belongings moved from the work area. Time lost to access problems is billed at our hourly rate."),
    ("6. Limitation of liability", "We carry general liability insurance of [$1,000,000] and will provide a certificate on request. We are responsible for damage caused by our negligence. Our total liability for any job is limited to the amount you paid for that job. We are not responsible for pre-existing damage, wear on aging equipment or surfaces, [staining or etching from existing water conditions], or damage from conditions we told you about in writing before starting."),
    ("7. Warranty", "Our workmanship is warranted for [30 days] from completion. Materials and equipment carry the manufacturer's warranty only. This warranty does not cover damage from weather, misuse, [water chemistry not maintained by us], or work by others. Your only remedy under it is repair or redo of the work, at our option."),
    ("8. General", "These terms are governed by the laws of [STATE]. If any part is found unenforceable, the rest still applies. The estimate and these terms are the whole agreement; changes must be in writing."),
]
for h, body in terms:
    p = d.add_paragraph(); p.paragraph_format.space_before = Pt(5); p.paragraph_format.space_after = Pt(1)
    seg(p, h, size=10, bold=True, color=NAVY)
    p = d.add_paragraph(); p.paragraph_format.space_after = Pt(2); seg(p, body, size=9.5)
t = d.add_table(rows=1, cols=1); t.style = "Table Grid"; c = t.rows[0].cells[0]; shade(c, "FEF3C7")
cell_text(c, [("Template, not legal advice. ", True)], size=9)
seg(c.paragraphs[0], "Rules on service contracts, late fees, cancellation notice, warranties and liability limits differ by state and trade. Have a local attorney review this page before you rely on it, then delete this box.", size=9)
d.save(OUT / "Service-Terms-and-Conditions-Insert.docx")
print("wrote docx files")

# ----------------------------------------------------------- PDF copies --
docx_files = ["Estimate-Template.docx", "Invoice-Template.docx", "Service-Terms-and-Conditions-Insert.docx"]
if shutil.which("soffice"):
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(OUT)] + [str(OUT / f) for f in docx_files],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
    print("converted docx → pdf with LibreOffice")
else:
    raise SystemExit("soffice not found — PDF copies not produced")
