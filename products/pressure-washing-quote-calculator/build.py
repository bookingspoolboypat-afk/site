"""Builds Pressure-Washing-Quote-Calculator.xlsx into files/."""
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
start_here_sheet(wb, "Pressure Washing Quote Calculator", steps=[
    "Rate Settings: put in your company name, your price per square foot for each surface, chemical cost, how many square feet you clean per hour, your minimum job, travel bands and target margin. Do this once.",
    "Quote Builder: fill in the customer block, then one line per surface. Pick the surface from the dropdown, type length × width (or a direct square footage), pick the story/pitch and difficulty modifiers. Each line prices itself.",
    "Check 'Your numbers' (rows 25–37): estimated hours, chemical cost, labor and equipment cost, expected margin and the price you would need to hit your target. The customer never sees this block.",
    "Print: File → Print prints only the customer-facing Quote Summary at the bottom of the Quote Builder (rows 40–71). Save as PDF to email it.",
    "Quick Reference: a one-page card of your rates, typical job prices and which surfaces earn the most per hour. Keep it in the truck for on-the-spot ballparks.",
    "Job Log: log every quote with Won / Lost / No response. Close rate, revenue won and close rate by job type update automatically.",
], tips=[
    "House wash square footage = the home's living area (what the listing says), not the wall area. Roof square footage = the roof area; if you only know the footprint, multiply by 1.15 for a medium pitch.",
    "Fence square footage = length × height. A 150 ft fence, 6 ft tall = 900 sq ft.",
    "Use the difficulty modifier honestly. Oil-stained concrete or a never-washed house takes 20–35% longer and eats more chemical; the modifier covers both price and time.",
    "If 'Your numbers' shows LOW, either raise the price, drop the discount, or tighten the hours — do not send the quote as-is.",
    "Only blue cells are meant to be edited. Grey cells are formulas.",
])

# ------------------------------------------------------------ Rate Settings
ws = wb.create_sheet("Rate Settings")
title_block(ws, "Rate Settings", "Your prices, costs and production rates. Every quote reads from this sheet.", 6)
section(ws, "A4", "1. Your company (prints on the quote)")
for r, (lab, val) in enumerate([("Company name", "Sunshine Pressure Washing LLC"), ("Phone", "(941) 555-0142"),
                                 ("Email", "quotes@sunshinepw.com"), ("Quote valid for (days)", 30),
                                 ("Footer line", "Licensed & insured · Satisfaction guaranteed")], start=5):
    label(ws, f"A{r}", lab); input_cell(ws, f"B{r}", val, "0" if isinstance(val, int) else None)
    ws.merge_cells(f"B{r}:D{r}")

section(ws, "A11", "2. Surface rates")
header_row(ws, 12, ["Surface", "Price per sq ft", "Chemical cost per 1,000 sq ft", "Production rate (sq ft / hour)", "How to measure / notes"])
surfaces = [
    ("Concrete driveway", 0.22, 4.00, 1200, "Length × width. Surface cleaner; pre-treat oil spots."),
    ("Sidewalk / walkway", 0.24, 4.00, 900, "Length × width. Slower — lots of edges."),
    ("Pool deck (concrete / cool deck)", 0.26, 5.00, 1000, "Deck area only, not the water."),
    ("Paver patio / driveway", 0.32, 5.00, 800, "Add sand & seal as a separate line if offered."),
    ("Wood deck (clean + brighten)", 0.55, 12.00, 400, "Deck floor sq ft. Low pressure + brightener."),
    ("House wash – vinyl / Hardie (soft wash)", 0.18, 10.00, 1500, "Sq ft = home living area. Pick the story modifier."),
    ("House wash – brick / stucco (soft wash)", 0.22, 10.00, 1200, "Sq ft = home living area. Pick the story modifier."),
    ("Roof soft wash (asphalt shingle)", 0.45, 25.00, 600, "Sq ft = roof area. Pick the pitch modifier."),
    ("Fence (wood / vinyl)", 0.40, 8.00, 500, "Sq ft = length × height, one side."),
    ("Commercial flatwork", 0.12, 3.00, 2000, "Parking lots, drive-thrus, sidewalks over 3,000 sq ft."),
]
for i, s in enumerate(surfaces):
    r = 13 + i
    input_cell(ws, f"A{r}", s[0]); input_cell(ws, f"B{r}", s[1], '"$"0.000'); input_cell(ws, f"C{r}", s[2], MONEY)
    input_cell(ws, f"D{r}", s[3], "#,##0"); input_cell(ws, f"E{r}", s[4])
note(ws, "A23", "Rates are typical 2026 US residential numbers — set them to your market. Production rate is how many sq ft one tech cleans in an hour including setup.")

section(ws, "A24", "3. Modifiers (the dropdowns on the Quote Builder)")
header_row(ws, 25, ["Story / pitch", "Multiplier"]); header_row(ws, 25, ["Difficulty", "Multiplier"], start_col=4)
story = [("Standard (1 story / low pitch)", 1.00), ("2 story", 1.25), ("3 story", 1.50), ("Medium pitch (5–8/12)", 1.15), ("Steep pitch (9/12+)", 1.35), ("", None)]
diff = [("Normal", 1.00), ("Heavy grime / mildew", 1.20), ("Oil / rust stains", 1.35), ("Tight access / hand wand", 1.15), ("First-time clean (never washed)", 1.25), ("", None)]
for i in range(6):
    r = 26 + i
    input_cell(ws, f"A{r}", story[i][0] or None); input_cell(ws, f"B{r}", story[i][1], "0.00")
    input_cell(ws, f"D{r}", diff[i][0] or None); input_cell(ws, f"E{r}", diff[i][1], "0.00")
note(ws, "A32", "Multipliers apply to both the price and the estimated hours. The blank row is for one of your own.")

section(ws, "A33", "4. Minimums, labor, margin, tax")
rows = [("Minimum job charge", 175, MONEY), ("Labor cost per crew-hour (wages + taxes)", 32, MONEY),
        ("Equipment, fuel & water cost per hour", 12, MONEY), ("Target gross margin", 0.55, PCT),
        ("Charge sales tax? (Y/N)", "N", None), ("Sales tax rate", 0.07, PCT)]
for i, (lab, val, fmt) in enumerate(rows):
    r = 34 + i; label(ws, f"A{r}", lab); input_cell(ws, f"B{r}", val, fmt)
dropdown(ws, "B38", ["Y", "N"])
section(ws, "D33", "Travel fee by distance (one way)")
header_row(ws, 34, ["Distance band", "Travel fee", "Round-trip minutes"], start_col=4)
for i, (band, fee, mins) in enumerate([("0–10 mi", 0, 20), ("11–20 mi", 25, 45), ("21–35 mi", 50, 75), ("36+ mi", 90, 110)]):
    r = 35 + i; input_cell(ws, f"D{r}", band); input_cell(ws, f"E{r}", fee, MONEY); input_cell(ws, f"F{r}", mins, "0")
note(ws, "D39", "Round-trip minutes are charged as labor in 'Your numbers' so long drives show up in the margin.")
legend(ws, 41)
set_widths(ws, {"A": 40, "B": 16, "C": 22, "D": 26, "E": 44, "F": 18})
print_setup(ws, landscape=False)

# ------------------------------------------------------------ Quote Builder
ws = wb.create_sheet("Quote Builder")
title_block(ws, "Quote Builder", "Fill the blue cells. Lines price themselves. Rows 25–37 are for you only; rows 40+ are what prints for the customer.", 12)
label(ws, "A4", "Quote #", bold=True); input_cell(ws, "B4", "Q-1042")
label(ws, "A5", "Date", bold=True); input_cell(ws, "B5", datetime.date(2026, 9, 28), "mmm d, yyyy")
label(ws, "A6", "Customer", bold=True); input_cell(ws, "B6", "Jennifer Alvarez")
label(ws, "A7", "Phone", bold=True); input_cell(ws, "B7", "(941) 555-0187")
label(ws, "A8", "Email", bold=True); input_cell(ws, "B8", "jalvarez@example.com")
label(ws, "D4", "Service address", bold=True); input_cell(ws, "E4", "1427 Palmetto Ct, Bradenton, FL 34209"); ws.merge_cells("E4:H4")
label(ws, "D5", "Prepared by", bold=True); input_cell(ws, "E5", "Tyler")
label(ws, "D6", "Travel band", bold=True); input_cell(ws, "E6", "11–20 mi"); range_dv(ws, "E6", f"{RS}$D$35:$D$38")
label(ws, "D7", "Discount %", bold=True); input_cell(ws, "E7", 0.05, PCT, "Bundle discount, referral, etc. 0 for none.")
label(ws, "D8", "Note to customer", bold=True); input_cell(ws, "E8", "Includes pre-treatment of oil spots on the driveway. Please close windows and move vehicles before we arrive."); ws.merge_cells("E8:L8")
ws.row_dimensions[8].height = 30
legend(ws, 9, col=10)

header_row(ws, 11, ["Line", "Surface", "Length (ft)", "Width (ft)", "Direct sq ft (optional)", "Sq ft used", "Story / pitch",
                    "Difficulty", "Rate / sq ft", "Line price", "Est. hours", "Chem cost"])
lines = [("Concrete driveway", 24, 28, None, "Standard (1 story / low pitch)", "Oil / rust stains"),
         ("Sidewalk / walkway", 4, 38, None, "Standard (1 story / low pitch)", "Normal"),
         ("House wash – vinyl / Hardie (soft wash)", None, None, 2150, "2 story", "Normal"),
         ("Pool deck (concrete / cool deck)", 30, 20, None, "Standard (1 story / low pitch)", "Heavy grime / mildew")]
SURF = f"{RS}$A$13:$D$22"; STORY = f"{RS}$A$26:$B$31"; DIFF = f"{RS}$D$26:$E$31"
for n in range(12):
    r = 12 + n
    ln = lines[n] if n < len(lines) else (None, None, None, None, None, None)
    a = ws.cell(row=r, column=1, value=n + 1); a.font = F_BOLD; a.border = BORDER; a.alignment = CENTER
    input_cell(ws, f"B{r}", ln[0]); input_cell(ws, f"C{r}", ln[1], "0"); input_cell(ws, f"D{r}", ln[2], "0")
    input_cell(ws, f"E{r}", ln[3], "#,##0"); input_cell(ws, f"G{r}", ln[4]); input_cell(ws, f"H{r}", ln[5])
    smult = f"IFERROR(VLOOKUP(G{r},{STORY},2,FALSE),1)"; dmult = f"IFERROR(VLOOKUP(H{r},{DIFF},2,FALSE),1)"
    calc_cell(ws, f"F{r}", f'=IF(B{r}="","",IF(N(E{r})>0,E{r},N(C{r})*N(D{r})))', "#,##0")
    calc_cell(ws, f"I{r}", f'=IF(B{r}="","",IFERROR(VLOOKUP(B{r},{SURF},2,FALSE),0))', '"$"0.000')
    calc_cell(ws, f"J{r}", f'=IF(B{r}="","",ROUND(F{r}*I{r}*{smult}*{dmult},0))', MONEY, bold=True)
    calc_cell(ws, f"K{r}", f'=IF(B{r}="","",IFERROR(F{r}/VLOOKUP(B{r},{SURF},4,FALSE),0)*{smult}*{dmult})', NUM1)
    calc_cell(ws, f"L{r}", f'=IF(B{r}="","",F{r}/1000*IFERROR(VLOOKUP(B{r},{SURF},3,FALSE),0))', MONEY)
range_dv(ws, "B12:B23", f"{RS}$A$13:$A$22"); range_dv(ws, "G12:G23", f"{RS}$A$26:$A$31"); range_dv(ws, "H12:H23", f"{RS}$D$26:$D$31")

# totals (customer side)
tot = [("Line subtotal", "=SUM(J12:J23)", MONEY, False),
       ("Minimum job charge adjustment", f"=IF(J25=0,0,MAX(0,{RS}$B$34-J25))", MONEY, False),
       ("Discount", "=-ROUND((J25+J26)*N($E$7),2)", MONEY, False),
       ("Travel fee", f"=IFERROR(VLOOKUP($E$6,{RS}$D$35:$F$38,2,FALSE),0)", MONEY, False),
       ("Subtotal", "=SUM(J25:J28)", MONEY, True),
       ("Sales tax", f'=IF({RS}$B$38="Y",ROUND(J29*{RS}$B$39,2),0)', MONEY, False),
       ("QUOTE TOTAL", "=J29+J30", MONEY, True)]
for i, (lab, f, fmt, b) in enumerate(tot):
    r = 25 + i; c = label(ws, f"I{r}", lab, bold=b); c.alignment = Alignment(horizontal="right", vertical="center")
    calc_cell(ws, f"J{r}", f, fmt, bold=b)
ws["J31"].fill = FILL_ACCENT; ws["J31"].font = Font(name="Calibri", size=12, bold=True, color=WHITE)

# operator block
c = ws["A25"]; c.value = "YOUR NUMBERS — don't show the customer"; c.font = Font(name="Calibri", size=12, bold=True, color=WHITE); c.fill = FILL_ACCENT
ws.merge_cells("A25:F25")
ops = [("Estimated hours on site", "=SUM(K12:K23)", NUM1),
       ("Drive time, round trip (hours)", f"=IFERROR(VLOOKUP($E$6,{RS}$D$35:$F$38,3,FALSE),0)/60", NUM1),
       ("Labor cost (on site + drive)", f"=(B26+B27)*{RS}$B$35", MONEY),
       ("Equipment, fuel & water", f"=B26*{RS}$B$36", MONEY),
       ("Chemical cost", "=SUM(L12:L23)", MONEY),
       ("Total job cost", "=SUM(B28:B30)", MONEY),
       ("Expected gross profit (before tax)", "=J29-B31", MONEY),
       ("Expected margin", '=IF(J29>0,B32/J29,"")', PCT),
       ("Target margin", f"={RS}$B$37", PCT),
       ("Price needed to hit target", '=IF(B31=0,"",ROUND(B31/(1-B34),0))', MONEY),
       ("Effective $ per hour (incl. drive)", '=IF((B26+B27)>0,J29/(B26+B27),"")', MONEY),
       ("Check", '=IF(J29=0,"",IF(B33>=B34,"OK — above target margin","LOW — raise price, cut discount or fix hours"))', None)]
for i, (lab, f, fmt) in enumerate(ops):
    r = 26 + i; label(ws, f"A{r}", lab, bold=(lab in ("Total job cost", "Expected margin", "Check")))
    calc_cell(ws, f"B{r}", f, fmt, bold=(lab in ("Total job cost", "Expected margin", "Check")))
    ws.merge_cells(f"B{r}:C{r}") if lab == "Check" else None
cf(ws, "B33", "AND(ISNUMBER(B33),B33<B34)", RED, F_RED)
cf(ws, "B33", "AND(ISNUMBER(B33),B33>=B34)", GREEN, F_GREEN)
cf(ws, "B37", 'LEFT(B37,3)="LOW"', RED, F_RED)
cf(ws, "B37", 'LEFT(B37,2)="OK"', GREEN, F_GREEN)

# customer-facing summary (print area)
c = ws["A40"]; c.value = f"={RS}$B$5"; c.font = Font(name="Calibri", size=20, bold=True, color=NAVY); ws.merge_cells("A40:D40")
c = ws["A41"]; c.value = f'={RS}$B$6&"  ·  "&{RS}$B$7'; c.font = F_SUB; ws.merge_cells("A41:D41")
c = ws["E40"]; c.value = "QUOTE"; c.font = Font(name="Calibri", size=20, bold=True, color=TEAL); c.alignment = Alignment(horizontal="right")
ws.merge_cells("E40:F40")
c = ws["E41"]; c.value = '="Quote "&B4&"  ·  "&TEXT(B5,"mmm d, yyyy")'; c.font = F_SUB; c.alignment = Alignment(horizontal="right"); ws.merge_cells("E41:F41")
label(ws, "A43", "Prepared for", bold=True); calc_cell(ws, "B43", "=B6"); ws.merge_cells("B43:C43")
label(ws, "D43", "Prepared by", bold=True); calc_cell(ws, "E43", "=E5"); ws.merge_cells("E43:F43")
label(ws, "A44", "Service address", bold=True); calc_cell(ws, "B44", "=E4"); ws.merge_cells("B44:C44")
label(ws, "D44", "Phone / email", bold=True); calc_cell(ws, "E44", '=B7&IF(B8="",""," · "&B8)'); ws.merge_cells("E44:F44")
header_row(ws, 46, ["No.", "Service", "", "", "Sq ft", "Price"])
ws.merge_cells("B46:D46")
for n in range(12):
    r = 47 + n; src = 12 + n
    calc_cell(ws, f"A{r}", f'=IF(B{src}="","",A{src})', "0").alignment = CENTER
    calc_cell(ws, f"B{r}", f'=IF(B{src}="","",B{src}&IF(OR(G{src}="",LEFT(G{src},8)="Standard"),""," — "&G{src})&IF(OR(H{src}="",H{src}="Normal"),""," — "&H{src}))')
    ws.merge_cells(f"B{r}:D{r}")
    calc_cell(ws, f"E{r}", f'=IF(B{src}="","",F{src})', "#,##0"); calc_cell(ws, f"F{r}", f'=IF(B{src}="","",J{src})', MONEY)
    for col in "CD": ws[f"{col}{r}"].border = BORDER
for i, (lab, f, b) in enumerate([("Subtotal", "=J25+J26", False), ("Discount", "=J27", False), ("Travel", "=J28", False),
                                 ("Sales tax", "=J30", False), ("TOTAL", "=J31", True)]):
    r = 59 + i; c = label(ws, f"E{r}", lab, bold=b); c.alignment = Alignment(horizontal="right"); calc_cell(ws, f"F{r}", f, MONEY, bold=b)
ws["F63"].fill = FILL_ACCENT; ws["F63"].font = Font(name="Calibri", size=12, bold=True, color=WHITE)
label(ws, "A65", "Notes", bold=True); calc_cell(ws, "B65", "=E8"); ws.merge_cells("B65:F66"); ws["B65"].alignment = LEFT
c = ws["A68"]; c.value = f'="This quote is valid for "&{RS}$B$8&" days. Price includes labor, equipment and cleaning solutions. Payment is due on completion unless arranged otherwise."'; c.font = F_NOTE; ws.merge_cells("A68:F68"); c.alignment = LEFT
ws.row_dimensions[68].height = 30
c = ws["A69"]; c.value = f"={RS}$B$9"; c.font = F_NOTE; ws.merge_cells("A69:F69")
label(ws, "A71", "Accepted by: ______________________________      Date: ______________", bold=True); ws.merge_cells("A71:F71")
set_widths(ws, {"A": 30, "B": 30, "C": 11, "D": 11, "E": 16, "F": 12, "G": 26, "H": 24, "I": 22, "J": 13, "K": 10, "L": 11})
ws.freeze_panes = "A12"
print_setup(ws, landscape=False, area="A40:F71")

# ---------------------------------------------------------- Quick Reference
ws = wb.create_sheet("Quick Reference")
title_block(ws, "Quick Reference", "Your rates and typical job prices on one page. Print it and keep it in the truck.", 10)
header_row(ws, 5, ["Surface", "Rate / sq ft", "Production (sq ft / hr)", "Gross $ / hour at rate", "Chem cost / 1,000 sq ft",
                   "Typical job", "Typical sq ft", "Typical price (normal)", "Low (−10%)", "High (heavy / stained +35%)"])
typical = [("2-car driveway", 600), ("Front walk + side path", 180), ("Pool deck, average", 800), ("Paver patio", 400),
           ("Wood deck", 300), ("2,000 sq ft 1-story home", 2000), ("2,400 sq ft home, brick", 2400), ("2,200 sq ft roof, medium pitch", 2200),
           ("150 ft × 6 ft fence", 900), ("Small parking lot", 6000)]
for i in range(10):
    r = 6 + i; sr = 13 + i
    calc_cell(ws, f"A{r}", f"={RS}$A${sr}", bold=True); calc_cell(ws, f"B{r}", f"={RS}$B${sr}", '"$"0.000')
    calc_cell(ws, f"C{r}", f"={RS}$D${sr}", "#,##0"); calc_cell(ws, f"D{r}", f"=B{r}*C{r}", MONEY0)
    calc_cell(ws, f"E{r}", f"={RS}$C${sr}", MONEY)
    input_cell(ws, f"F{r}", typical[i][0]); input_cell(ws, f"G{r}", typical[i][1], "#,##0")
    calc_cell(ws, f"H{r}", f"=MAX({RS}$B$34,ROUND(G{r}*B{r},0))", MONEY0, bold=True)
    calc_cell(ws, f"I{r}", f"=MAX({RS}$B$34,ROUND(G{r}*B{r}*0.9,0))", MONEY0)
    calc_cell(ws, f"J{r}", f"=MAX({RS}$B$34,ROUND(G{r}*B{r}*1.35,0))", MONEY0)
cf(ws, "D6:D15", "D6=MAX($D$6:$D$15)", GREEN, F_GREEN)
cf(ws, "D6:D15", "D6=MIN($D$6:$D$15)", AMBER)
note(ws, "A16", "Gross $ / hour = rate × production rate: what a surface earns you per hour before chemicals and labor. Green = best earner, yellow = worst. Typical prices are before story/pitch modifiers, travel and tax.")
section(ws, "A18", "Modifiers"); header_row(ws, 19, ["Story / pitch", "×", "Difficulty", "×"])
for i in range(6):
    r = 20 + i
    calc_cell(ws, f"A{r}", f'=IF({RS}$A${26 + i}="","",{RS}$A${26 + i})'); calc_cell(ws, f"B{r}", f'=IF({RS}$A${26 + i}="","",{RS}$B${26 + i})', "0.00")
    calc_cell(ws, f"C{r}", f'=IF({RS}$D${26 + i}="","",{RS}$D${26 + i})'); calc_cell(ws, f"D{r}", f'=IF({RS}$D${26 + i}="","",{RS}$E${26 + i})', "0.00")
section(ws, "F18", "Minimum & travel"); header_row(ws, 19, ["Item", "Amount"], start_col=6)
label(ws, "F20", "Minimum job charge"); calc_cell(ws, "G20", f"={RS}$B$34", MONEY)
for i in range(4):
    calc_cell(ws, f"F{21 + i}", f"={RS}$D${35 + i}"); calc_cell(ws, f"G{21 + i}", f"={RS}$E${35 + i}", MONEY)
section(ws, "A27", "Rules of thumb")
for i, t in enumerate(["Measure twice: walk it off or use the county property appraiser's site for living area and lot dimensions.",
                       "Always quote the minimum job charge for anything small — the drive and setup cost the same.",
                       "Bundle: driveway + house wash together usually closes at a 5% discount and doubles the ticket.",
                       "Roofs and wood decks are soft-wash / low-pressure jobs. Never quote them at flatwork rates."]):
    note(ws, f"A{28 + i}", "• " + t)
set_widths(ws, {"A": 38, "B": 12, "C": 14, "D": 16, "E": 14, "F": 28, "G": 12, "H": 16, "I": 12, "J": 20})
print_setup(ws, landscape=True)

# ------------------------------------------------------------------ Job Log
ws = wb.create_sheet("Job Log")
title_block(ws, "Job Log", "Log every quote. Mark it Won or Lost and your close rate updates.", 10)
L1, L2 = 13, 112
label(ws, "A4", "Quotes logged", bold=True); calc_cell(ws, "B4", f"=COUNTA(C{L1}:C{L2})", "0", bold=True)
label(ws, "A5", "Won", bold=True); calc_cell(ws, "B5", f'=COUNTIF(G{L1}:G{L2},"Won")', "0", bold=True)
label(ws, "A6", "Lost", bold=True); calc_cell(ws, "B6", f'=COUNTIF(G{L1}:G{L2},"Lost")', "0", bold=True)
label(ws, "A7", "Open (quoted / no response)", bold=True); calc_cell(ws, "B7", f"=B4-B5-B6", "0", bold=True)
label(ws, "A8", "Close rate (won ÷ won + lost)", bold=True); calc_cell(ws, "B8", '=IF(B5+B6=0,"",B5/(B5+B6))', PCT, bold=True)
label(ws, "D4", "Revenue won", bold=True); calc_cell(ws, "E4", f'=SUMIF(G{L1}:G{L2},"Won",E{L1}:E{L2})', MONEY0, bold=True)
label(ws, "D5", "Revenue open", bold=True); calc_cell(ws, "E5", f'=SUMIF(G{L1}:G{L2},"Quoted",E{L1}:E{L2})', MONEY0, bold=True)
label(ws, "D6", "Average quote", bold=True); calc_cell(ws, "E6", f'=IF(B4=0,"",AVERAGE(E{L1}:E{L2}))', MONEY0, bold=True)
label(ws, "D7", "Average won job", bold=True); calc_cell(ws, "E7", '=IF(B5=0,"",E4/B5)', MONEY0, bold=True)
label(ws, "D8", "Won $ per est. hour", bold=True); calc_cell(ws, "E8", f'=IF(SUMIF(G{L1}:G{L2},"Won",F{L1}:F{L2})=0,"",E4/SUMIF(G{L1}:G{L2},"Won",F{L1}:F{L2}))', MONEY0, bold=True)
header_row(ws, 4, ["Job type", "Quotes", "Won", "Close rate", "Revenue won"], start_col=7)
types = ["Driveway / flatwork", "House wash", "Roof wash", "Deck / fence", "Pool deck / patio", "Commercial"]
for i, t in enumerate(types):
    r = 5 + i; input_cell(ws, f"G{r}", t)
    calc_cell(ws, f"H{r}", f'=COUNTIF($D${L1}:$D${L2},G{r})', "0")
    calc_cell(ws, f"I{r}", f'=COUNTIFS($D${L1}:$D${L2},G{r},$G${L1}:$G${L2},"Won")', "0")
    calc_cell(ws, f"J{r}", f'=IF(I{r}+COUNTIFS($D${L1}:$D${L2},G{r},$G${L1}:$G${L2},"Lost")=0,"",I{r}/(I{r}+COUNTIFS($D${L1}:$D${L2},G{r},$G${L1}:$G${L2},"Lost")))', PCT)
    calc_cell(ws, f"K{r}", f'=SUMIFS($E${L1}:$E${L2},$D${L1}:$D${L2},G{r},$G${L1}:$G${L2},"Won")', MONEY0)
header_row(ws, 12, ["Date", "Quote #", "Customer", "Job type", "Quote total", "Est. hours", "Status", "Lost reason", "Follow-up date", "Notes"])
d = datetime.date
log = [(d(2026, 9, 2), "Q-1031", "Robert Kim", "Driveway / flatwork", 245, 1.4, "Won", "", None, "Referral from Alvarez"),
       (d(2026, 9, 3), "Q-1032", "Denise Marsh", "House wash", 385, 2.1, "Won", "", None, ""),
       (d(2026, 9, 5), "Q-1033", "Palm Court HOA", "Commercial", 1450, 7.5, "Lost", "Price", None, "Went with a lowball bid"),
       (d(2026, 9, 8), "Q-1034", "Greg Olsen", "Roof wash", 990, 4.2, "Won", "", None, "Add house wash next year"),
       (d(2026, 9, 9), "Q-1035", "Maria Lopez", "Pool deck / patio", 260, 1.3, "Lost", "DIY", None, ""),
       (d(2026, 9, 11), "Q-1036", "Chris Ford", "Deck / fence", 520, 3.0, "Won", "", None, "Brightener add-on"),
       (d(2026, 9, 15), "Q-1037", "Sunrise Dental", "Commercial", 780, 3.8, "Quoted", "", d(2026, 10, 1), "Manager reviewing"),
       (d(2026, 9, 17), "Q-1038", "Tina Walsh", "House wash", 410, 2.0, "No response", "", d(2026, 9, 30), "Text follow-up"),
       (d(2026, 9, 19), "Q-1039", "Sam Okoro", "Driveway / flatwork", 175, 0.8, "Won", "", None, "Minimum job"),
       (d(2026, 9, 22), "Q-1040", "Linda Baird", "Roof wash", 1150, 5.0, "Lost", "Went with competitor", None, ""),
       (d(2026, 9, 25), "Q-1041", "Hector Ruiz", "Pool deck / patio", 320, 1.6, "Won", "", None, ""),
       (d(2026, 9, 28), "Q-1042", "Jennifer Alvarez", "House wash", 887, 3.4, "Quoted", "", d(2026, 10, 5), "Driveway + walk + house + pool deck bundle")]
for n in range(L1, L2 + 1):
    i = n - L1; row = log[i] if i < len(log) else (None,) * 10
    input_cell(ws, f"A{n}", row[0], "mmm d, yyyy"); input_cell(ws, f"B{n}", row[1]); input_cell(ws, f"C{n}", row[2])
    input_cell(ws, f"D{n}", row[3]); input_cell(ws, f"E{n}", row[4], MONEY0); input_cell(ws, f"F{n}", row[5], NUM1)
    input_cell(ws, f"G{n}", row[6]); input_cell(ws, f"H{n}", row[7] or None); input_cell(ws, f"I{n}", row[8], "mmm d, yyyy"); input_cell(ws, f"J{n}", row[9] or None)
range_dv(ws, f"D{L1}:D{L2}", "'Job Log'!$G$5:$G$10")
dropdown(ws, f"G{L1}:G{L2}", ["Quoted", "Won", "Lost", "No response"])
dropdown(ws, f"H{L1}:H{L2}", ["Price", "Went with competitor", "Timing", "DIY", "Other"])
cf(ws, f"G{L1}:G{L2}", f'$G{L1}="Won"', GREEN, F_GREEN)
cf(ws, f"G{L1}:G{L2}", f'$G{L1}="Lost"', RED, F_RED)
cf(ws, f"I{L1}:I{L2}", f'AND(ISNUMBER($I{L1}),$I{L1}<=TODAY(),OR($G{L1}="Quoted",$G{L1}="No response"))', AMBER)
ws.freeze_panes = "A13"; ws.auto_filter.ref = f"A12:J{L2}"
set_widths(ws, {"A": 13, "B": 10, "C": 22, "D": 20, "E": 12, "F": 10, "G": 13, "H": 20, "I": 14, "J": 32, "K": 13})
print_setup(ws, landscape=True, titles="12:12")

wb.save(OUT / "Pressure-Washing-Quote-Calculator.xlsx")
print("built", OUT / "Pressure-Washing-Quote-Calculator.xlsx")
