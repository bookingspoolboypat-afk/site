"""Builds the Pool Maintenance Log & Chemical Dosing Sheet deliverables into files/."""
import sys, pathlib, datetime
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1] / "_build"))
from helpers import *  # noqa

HERE = pathlib.Path(__file__).resolve().parent
OUT = HERE / "files"
OUT.mkdir(exist_ok=True)

RED_FILL = PatternFill("solid", fgColor="FEE2E2")
RED_FONT = Font(name="Calibri", size=11, color="991B1B", bold=True)
AMBER_FILL = PatternFill("solid", fgColor="FEF3C7")
GREEN_FILL = PatternFill("solid", fgColor="D1FAE5")
GREEN_FONT = Font(name="Calibri", size=11, color="065F46", bold=True)
AMBER_FONT = Font(name="Calibri", size=11, color="92400E", bold=True)
DATE = "mmm d, yyyy"
INT = "0"
PPM1 = "0.0"

PP = "'Pool Profile'"
FE = "'Filter & Equipment'"


def text_cell(ws, ref, value, fmt=None):
    """Plain body text inside a table (not an input, not calculated)."""
    c = ws[ref]; c.value = value; c.font = F_BODY; c.border = BORDER; c.alignment = LEFT
    if fmt: c.number_format = fmt
    return c


def section(ws, ref, text):
    c = ws[ref]; c.value = text; c.font = Font(name="Calibri", size=12, bold=True, color=TEAL)
    return c


def print_setup(ws, landscape=False, area=None, title_rows=None):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.5
    ws.page_margins.top = ws.page_margins.bottom = 0.6
    if area: ws.print_area = area
    if title_rows: ws.print_title_rows = title_rows


# =============================================================== WORKBOOK ==
wb = Workbook()
start_here_sheet(wb, "Pool Maintenance Log & Chemical Dosing Sheet", [
    "Pool Profile: type the pool's dimensions (or a known volume), pick the surface type and sanitizer. "
    "The volume and the target ranges on every other sheet update from here.",
    "Dosing Calculator: enter today's reading and the target for each parameter. It tells you how much "
    "liquid chlorine, acid, baking soda, calcium, stabilizer or salt to add for this pool's volume.",
    "LSI Calculator: enter pH, temperature, calcium, alkalinity, CYA and TDS to see whether the water is "
    "balanced, corrosive or scaling, and which way each pH move would push it.",
    "Weekly Log: record each visit. Readings outside the target range turn red automatically and the "
    "season summary at the top keeps running averages, out-of-range counts and chemical cost.",
    "Filter & Equipment: log filter cleans and equipment service with the interval in days; the sheet "
    "calculates the next due date and flags anything overdue.",
    "Make a copy of this workbook for each pool you service (File → Save As), or keep one master and "
    "change the Pool Profile per customer.",
], tips=[
    "Dosing factors are on the Dosing Calculator sheet in blue cells. If your chlorine is 10% instead of 12.5%, "
    "or you buy 94% calcium flake, change the factor once and every dose updates.",
    "Add chemicals one at a time, with the pump running, and retest before adding more. Never add acid and "
    "chlorine together. Under-dose and retest rather than over-shoot.",
    "The acid dose is an approximation that scales with total alkalinity. Acid demand varies pool to pool, so "
    "after a few visits you will know whether this pool runs above or below the estimate.",
    "The printable PDF in this download has a 12-week handwritten log, a dosing cheat sheet and a route-stop "
    "checklist for both chlorine and salt pools.",
])

# ------------------------------------------------------------ Pool Profile --
ws = wb.create_sheet("Pool Profile")
title_block(ws, "Pool Profile", "Volume, surface, sanitizer and the target ranges used by every other sheet", 6)
set_widths(ws, {"A": 36, "B": 24, "C": 12, "D": 12, "E": 12, "F": 46})
legend(ws, 3)

section(ws, "A4", "Pool & customer")
label(ws, "A5", "Customer / pool name"); input_cell(ws, "B5", "Johnson residence — backyard pool")
label(ws, "A6", "Service address"); input_cell(ws, "B6", "1420 Palm Ave, Mesa, AZ 85201")
label(ws, "A7", "Surface type"); input_cell(ws, "B7", "Plaster", note="Plaster and pebble need CH 200–400. Vinyl and fiberglass need CH 175–225.")
dropdown(ws, "B7", ["Plaster", "Pebble", "Vinyl", "Fiberglass"])
label(ws, "A8", "Sanitizer"); input_cell(ws, "B8", "Salt", note="Salt pools run higher FC (3–5) and CYA (60–80) than chlorine pools.")
dropdown(ws, "B8", ["Chlorine", "Salt"])
note(ws, "C7", "← changes the CH range below")
note(ws, "C8", "← changes the FC and CYA ranges below")

section(ws, "A11", "Volume calculator")
label(ws, "A12", "Shape"); input_cell(ws, "B12", "Rectangle")
dropdown(ws, "B12", ["Rectangle", "Oval", "Round", "Kidney"])
label(ws, "A13", "Length (ft)  — diameter for a round pool"); input_cell(ws, "B13", 32, NUM1)
label(ws, "A14", "Width (ft)  — diameter for round, average of the two lobes for kidney"); input_cell(ws, "B14", 16, NUM1)
label(ws, "A15", "Shallow end depth (ft)"); input_cell(ws, "B15", 3.5, NUM1)
label(ws, "A16", "Deep end depth (ft)"); input_cell(ws, "B16", 8, NUM1)
label(ws, "A17", "Average depth (ft)"); calc_cell(ws, "B17", "=(B15+B16)/2", NUM1)
label(ws, "A18", "Shape factor (gallons per cubic ft)"); calc_cell(ws, "B18", "=VLOOKUP(B12,$D$13:$E$16,2,FALSE)", "0.00")
label(ws, "A19", "Calculated volume (gallons)"); calc_cell(ws, "B19", "=ROUND(B13*B14*B17*B18,0)", "#,##0")
label(ws, "A20", "Known volume override (gallons) — optional"); input_cell(ws, "B20", None, "#,##0", note="If you know the pool's volume from the builder or a past salt test, type it here and it wins over the calculation.")
label(ws, "A21", "POOL VOLUME USED BY THIS WORKBOOK (gallons)", bold=True)
calc_cell(ws, "B21", "=IF(AND(ISNUMBER(B20),B20>0),B20,B19)", "#,##0", bold=True)

header_row(ws, 12, ["Shape", "Factor"], start_col=4)
for i, (shape, f) in enumerate([("Rectangle", 7.5), ("Oval", 5.9), ("Round", 5.9), ("Kidney", 6.75)]):
    text_cell(ws, f"D{13 + i}", shape); input_cell(ws, f"E{13 + i}", f, "0.00")
note(ws, "F12", "Volume = L × W × average depth × factor.")
note(ws, "F13", "Rectangle: 7.5 gal per cubic foot.")
note(ws, "F14", "Oval and round: 5.9 (use the diameter for both L and W on a round pool).")
note(ws, "F15", "Kidney: 6.75 with W = average of the two lobe widths, which equals the (A+B) × L × 0.45 × depth × 7.5 formula.")
note(ws, "F16", "Free-form pools: measure as the closest shape, then confirm with a salt test (add a known weight, read the change).")

section(ws, "A23", "Active target ranges  (calculated from surface + sanitizer — used by the Weekly Log and Dosing Calculator)")
header_row(ws, 24, ["Parameter", "Unit", "Min", "Max", "Target", "Notes"])
targets = [
    (25, "Free chlorine (FC)", "ppm", "=IF($B$8=\"Salt\",C37,C36)", "=IF($B$8=\"Salt\",D37,D36)", "=ROUND((C25+D25)/2,1)", "Salt pools run higher because the cell produces chlorine slowly."),
    (26, "Combined chlorine (CC)", "ppm", "=C38", "=D38", "=\"< \"&D26", "Above 0.5 ppm = chloramines. Shock (raise FC to 10× CC) and check circulation."),
    (27, "pH", "", "=C39", "=D39", "=ROUND((C27+D27)/2,2)", "Most-watched number. Salt cells and aeration push pH up."),
    (28, "Total alkalinity (TA)", "ppm", "=C40", "=D40", "=ROUND((C28+D28)/2,0)", "Buffers pH. Salt pools often sit better at 70–90."),
    (29, "Calcium hardness (CH)", "ppm", "=IF(OR($B$7=\"Vinyl\",$B$7=\"Fiberglass\"),C42,C41)", "=IF(OR($B$7=\"Vinyl\",$B$7=\"Fiberglass\"),D42,D41)", "=ROUND((C29+D29)/2,0)", "Plaster and pebble need calcium or the water pulls it from the surface."),
    (30, "Cyanuric acid (CYA)", "ppm", "=IF($B$8=\"Salt\",C44,C43)", "=IF($B$8=\"Salt\",D44,D43)", "=ROUND((C30+D30)/2,0)", "Sunscreen for chlorine. Only dilution lowers it."),
    (31, "Salt", "ppm", "=C45", "=D45", "=ROUND((C31+D31)/2,-2)", "Salt pools only. Check your cell's spec — some want 3,000–3,500."),
    (32, "Phosphates", "ppb", "=C46", "=D46", "=\"< \"&D32", "Algae food. Treat with a phosphate remover when high."),
]
for r, p, u, mn, mx, tg, nt in targets:
    text_cell(ws, f"A{r}", p); text_cell(ws, f"B{r}", u)
    calc_cell(ws, f"C{r}", mn, "0.0##"); calc_cell(ws, f"D{r}", mx, "0.0##"); calc_cell(ws, f"E{r}", tg, "0.0##", bold=True)
    note(ws, f"F{r}", nt)

section(ws, "A34", "Range settings  (blue — edit if your local standard differs)")
header_row(ws, 35, ["Setting", "", "Min", "Max"])
ws.merge_cells("A35:B35")
settings = [
    (36, "FC — chlorine pool", 2, 4), (37, "FC — salt pool", 3, 5), (38, "Combined chlorine", 0, 0.5),
    (39, "pH", 7.4, 7.6), (40, "Total alkalinity", 80, 120), (41, "CH — plaster / pebble", 200, 400),
    (42, "CH — vinyl / fiberglass", 175, 225), (43, "CYA — chlorine pool", 30, 50), (44, "CYA — salt pool", 60, 80),
    (45, "Salt", 2700, 3400), (46, "Phosphates (ppb)", 0, 500),
]
for r, name, mn, mx in settings:
    text_cell(ws, f"A{r}", name); ws.merge_cells(f"A{r}:B{r}")
    input_cell(ws, f"C{r}", mn, "0.0##"); input_cell(ws, f"D{r}", mx, "0.0##")
ws.freeze_panes = "A4"
print_setup(ws, area="A1:F46")

# ------------------------------------------------------- Dosing Calculator --
ws = wb.create_sheet("Dosing Calculator")
title_block(ws, "Dosing Calculator", "How much to add for this pool — every dose is scaled from the factor table below", 10)
set_widths(ws, {"A": 34, "B": 11, "C": 11, "D": 13, "E": 13, "F": 28, "G": 11, "H": 13, "I": 26, "J": 60})
legend(ws, 3)
label(ws, "A4", "Pool volume (gallons) — from Pool Profile", bold=True); calc_cell(ws, "B4", f"={PP}!$B$21", "#,##0", bold=True)
label(ws, "A5", "Volume multiplier (volume ÷ 10,000)"); calc_cell(ws, "B5", "=B4/10000", "0.000")
note(ws, "C4", "Change the volume on the Pool Profile sheet.")

section(ws, "A7", "Dosing factors  (blue — standard industry values; change them if your products differ)")
header_row(ws, 8, ["Product", "Dose", "Dose unit", "Effect", "Amount", "Effect unit", "Per gallons", "Notes"])
ws.merge_cells("H8:J8")
factors = [
    (9, "Liquid chlorine 12.5%", 10, "fl oz", "Raises FC", 1, "ppm", 10000, "If you use 10% chlorine, change the dose to 12.5 fl oz."),
    (10, "Cal-hypo 73%", 2, "oz (weight)", "Raises FC", 1, "ppm", 10000, "Alternative to liquid. Adds ~0.7 ppm CH per ppm FC — avoid on high-CH pools."),
    (11, "Muriatic acid 31.45%", 8, "fl oz", "Lowers pH", 0.1, "pH at TA 100", 10000, "APPROXIMATION: acid demand rises with alkalinity, so the dose below is multiplied by (current TA ÷ 100). Dose, wait 4+ hours, retest."),
    (12, "Muriatic acid 31.45%", 25.6, "fl oz", "Lowers TA", 10, "ppm", 10000, "Side effect of every acid dose — shown for information only."),
    (13, "Soda ash (sodium carbonate)", 6, "oz (weight)", "Raises pH", 0.2, "pH at TA 100", 10000, "Also raises TA a little. Aeration raises pH with no chemicals."),
    (14, "Sodium bicarbonate (baking soda)", 1.5, "lb", "Raises TA", 10, "ppm", 10000, "Broadcast, retest after 6 hours."),
    (15, "Calcium chloride 77%", 1.25, "lb", "Raises CH", 10, "ppm", 10000, "For 94–97% flake use 1.0 lb. Pre-dissolve in a bucket."),
    (16, "Stabilizer (cyanuric acid)", 13, "oz (weight)", "Raises CYA", 10, "ppm", 10000, "Dissolves slowly — add through a skimmer sock, retest after a week."),
    (17, "Pool salt", 8.34, "lb", "Raises salt", 100, "ppm", 10000, "A 40 lb bag raises 10,000 gal by ~480 ppm. Wait 24 hours before trusting the cell's reading."),
]
for r, prod, dose, du, eff, amt, eu, per, nt in factors:
    text_cell(ws, f"A{r}", prod); input_cell(ws, f"B{r}", dose, "0.0#"); text_cell(ws, f"C{r}", du)
    text_cell(ws, f"D{r}", eff); input_cell(ws, f"E{r}", amt, "0.0#"); text_cell(ws, f"F{r}", eu)
    input_cell(ws, f"G{r}", per, "#,##0"); note(ws, f"H{r}", nt); ws.merge_cells(f"H{r}:J{r}")

section(ws, "A20", "Today's readings and doses  (type the current reading and your target — the Profile target is shown for reference)")
header_row(ws, 21, ["Parameter", "Current", "Target", "Profile target", "Change needed", "Product", "Dose", "Unit", "Also equals", "How to add / notes"])
mult = "$B$4/$G${r}"


def dose_row(r, param, cur, tgt, prof_ref, change, product, dose_f, unit, also_f, note_f, curfmt="0.0", indent=False):
    text_cell(ws, f"A{r}", ("      " if indent else "") + param)
    if cur is not None or tgt is not None or not indent:
        input_cell(ws, f"B{r}", cur, curfmt); input_cell(ws, f"C{r}", tgt, curfmt)
    else:
        calc_cell(ws, f"B{r}", None); calc_cell(ws, f"C{r}", None)
    calc_cell(ws, f"D{r}", prof_ref, curfmt); calc_cell(ws, f"E{r}", change, curfmt)
    text_cell(ws, f"F{r}", product); calc_cell(ws, f"G{r}", dose_f, "0.0", bold=True); text_cell(ws, f"H{r}", unit)
    calc_cell(ws, f"I{r}", also_f); calc_cell(ws, f"J{r}", note_f)


TA_MULT = "IF(N($B$26)>0,$B$26/100,1)"
dose_row(22, "Free chlorine (FC)", 2, 4, f"={PP}!$E$25", "=N(C22)-N(B22)", "Liquid chlorine 12.5%",
         "=IF(E22>0,E22/$E$9*$B$9*$B$4/$G$9,0)", "fl oz",
         '=IF(G22>0,TEXT(G22/128,"0.00")&" gal  ("&TEXT(G22/8,"0.0")&" cups)","")',
         '=IF(E22>0,"Pour slowly in front of a return with the pump running. Never mix with acid.","FC at or above target — no chlorine needed.")')
dose_row(23, "…or cal-hypo alternative", None, None, "=D22", "=E22", "Cal-hypo 73%",
         "=IF(E23>0,E23/$E$10*$B$10*$B$4/$G$10,0)", "oz (weight)",
         '=IF(G23>0,TEXT(G23/16,"0.00")&" lb","")',
         '=IF(E23>0,"Pre-dissolve in a bucket of pool water; do not use on high-CH or plaster-stained pools.","")', indent=True)
dose_row(24, "pH", 7.8, 7.5, f"={PP}!$E$27", "=ROUND(N(C24)-N(B24),2)", "Muriatic acid 31.45%",
         f"=IF(E24<0,-E24/$E$11*$B$11*$B$4/$G$11*{TA_MULT},0)", "fl oz",
         '=IF(G24>0,TEXT(G24/8,"0.0")&" cups  ("&TEXT(G24/32,"0.00")&" qt)","")',
         '=IF(E24<0,"Add to the deep end with the pump running, away from metal fittings. Expected TA drop ≈ "&TEXT(IF($B$5>0,G24/($B$12*$B$5)*$E$12,0),"0")&" ppm. Retest in 4+ hours.",IF(E24>0,"pH below target — see the soda ash row, or aerate (fountain, jets pointed up).","pH on target."))', "0.00")
dose_row(25, "…pH raise (soda ash)", None, None, "=D24", "=E24", "Soda ash",
         f"=IF(E25>0,E25/$E$13*$B$13*$B$4/$G$13*{TA_MULT},0)", "oz (weight)",
         '=IF(G25>0,TEXT(G25/16,"0.00")&" lb","")',
         '=IF(E25>0,"Broadcast slowly; soda ash clouds water if dumped in one spot. Also nudges TA up.","")', "0.00", indent=True)
dose_row(26, "Total alkalinity (TA)", 70, 100, f"={PP}!$E$28", "=N(C26)-N(B26)", "Sodium bicarbonate",
         "=IF(E26>0,E26/$E$14*$B$14*$B$4/$G$14,0)", "lb",
         '=IF(G26>0,TEXT(G26*16,"0")&" oz","")',
         '=IF(E26>0,"Broadcast over the pool with the pump running; retest after 6 hours. Raises pH slightly.",IF(E26<0,"TA above target — lower it with acid, then aerate to bring pH back up. No product lowers TA alone.","TA on target."))', "0")
dose_row(27, "Calcium hardness (CH)", 220, 300, f"={PP}!$E$29", "=N(C27)-N(B27)", "Calcium chloride 77%",
         "=IF(E27>0,E27/$E$15*$B$15*$B$4/$G$15,0)", "lb",
         '=IF(G27>0,TEXT(G27*16,"0")&" oz","")',
         '=IF(E27>0,"Pre-dissolve in a bucket (it gets hot); pour slowly around the pool. Not on the same day as baking soda.",IF(E27<0,"CH above target — only dilution (partial drain and refill) lowers CH.","CH on target."))', "0")
dose_row(28, "Cyanuric acid (CYA)", 50, 70, f"={PP}!$E$30", "=N(C28)-N(B28)", "Stabilizer (CYA)",
         "=IF(E28>0,E28/$E$16*$B$16*$B$4/$G$16,0)", "oz (weight)",
         '=IF(G28>0,TEXT(G28/16,"0.00")&" lb","")',
         '=IF(E28>0,"Add through a skimmer sock or pre-dissolved; do not backwash for 48 hours. Retest in a week.",IF(E28<0,"CYA above target — only dilution lowers CYA. Drain the fraction (current − target) ÷ current.","CYA on target."))', "0")
dose_row(29, "Salt", 2600, 3200, f"={PP}!$E$31", "=N(C29)-N(B29)", "Pool salt",
         "=IF(E29>0,E29/$E$17*$B$17*$B$4/$G$17,0)", "lb",
         '=IF(G29>0,TEXT(G29/40,"0.0")&" bags (40 lb)","")',
         '=IF(E29>0,"Pour around the perimeter in the shallow end, brush until dissolved, run the pump 24 hours before reading the cell.",IF(E29<0,"Salt above target — dilute with fresh water. Verify with an independent test before draining; cells read low when scaled.","Salt on target (leave blank on a chlorine pool)."))', "#,##0")

section(ws, "A32", "Before you dose")
for i, t in enumerate([
    "Add one product at a time with the pump running, then retest. Wait 4+ hours between acid and chlorine, and never mix any two products.",
    "Big corrections: split doses over two visits. Aim for the low side of the range with acid — pH climbs back on its own.",
    "The FC dose here is to reach the target, not to shock. To break chloramines (CC over 0.5), raise FC to 10× CC or use the FC dose ×3.",
    "Doses assume 12.5% liquid chlorine, 31.45% muriatic acid and 77% calcium chloride. Change the blue factors if your products differ.",
    "All numbers are estimates from standard industry factors. Real acid demand varies with TA, CYA, borates and aeration — read the pool, not the sheet.",
]):
    note(ws, f"A{33 + i}", f"• {t}"); ws.merge_cells(f"A{33 + i}:J{33 + i}")
ws.freeze_panes = "A4"
print_setup(ws, landscape=True, area="A1:J37")

# ---------------------------------------------------------- LSI Calculator --
ws = wb.create_sheet("LSI Calculator")
title_block(ws, "LSI Calculator", "Langelier Saturation Index — is the water balanced, corrosive or scaling?", 8)
set_widths(ws, {"A": 34, "B": 14, "C": 4, "D": 12, "E": 10, "F": 4, "G": 12, "H": 10, "I": 4, "J": 12, "K": 10, "L": 4, "M": 12, "N": 10, "O": 4, "P": 12, "Q": 10})
legend(ws, 3)
section(ws, "A4", "Water readings")
label(ws, "A5", "pH"); input_cell(ws, "B5", 7.6, "0.00")
label(ws, "A6", "Water temperature (°F)"); input_cell(ws, "B6", 84, INT)
label(ws, "A7", "Calcium hardness (ppm)"); input_cell(ws, "B7", 300, INT)
label(ws, "A8", "Total alkalinity (ppm)"); input_cell(ws, "B8", 90, INT)
label(ws, "A9", "Cyanuric acid (ppm)"); input_cell(ws, "B9", 70, INT, note="Part of the TA reading is cyanurate, not carbonate. The calculator subtracts it using the pH-based factor table.")
label(ws, "A10", "TDS (ppm)"); input_cell(ws, "B10", 4200, "#,##0", note="No TDS meter? Chlorine pools: use 1,000. Salt pools: salt ppm + 1,000.")

section(ws, "A12", "Calculation")
label(ws, "A13", "CYA correction factor (from pH)"); calc_cell(ws, "B13", "=VLOOKUP(B5,$P$5:$Q$11,2,TRUE)", "0.00")
label(ws, "A14", "Carbonate alkalinity = TA − CYA × factor"); calc_cell(ws, "B14", "=MAX(1,B8-B13*B9)", "0")
label(ws, "A15", "Temperature factor"); calc_cell(ws, "B15", "=VLOOKUP(B6,$D$5:$E$16,2,TRUE)", "0.0")
label(ws, "A16", "Calcium factor"); calc_cell(ws, "B16", "=VLOOKUP(B7,$G$5:$H$16,2,TRUE)", "0.0")
label(ws, "A17", "Alkalinity factor (carbonate)"); calc_cell(ws, "B17", "=VLOOKUP(B14,$J$5:$K$16,2,TRUE)", "0.0")
label(ws, "A18", "TDS factor"); calc_cell(ws, "B18", "=VLOOKUP(B10,$M$5:$N$11,2,TRUE)", "0.00")
label(ws, "A19", "LSI = pH + temp + calcium + alkalinity − TDS", bold=True); calc_cell(ws, "B19", "=ROUND(B5+B15+B16+B17-B18,2)", "+0.00;-0.00;0.00", bold=True)
label(ws, "A20", "Result", bold=True)
c = calc_cell(ws, "B20", '=IF(B19<-0.3,"CORROSIVE",IF(B19>0.3,"SCALING","BALANCED"))', bold=True); c.alignment = CENTER
label(ws, "A21", "What to do")
calc_cell(ws, "B21", '=IF(B19<-0.3,"Water is aggressive: it etches plaster, pits grout and corrodes heaters. Raise CH first (cheapest, most stable), then TA, then pH.",IF(B19>0.3,"Water wants to drop scale on tile, salt cell and heater. Lower pH first (fastest lever), then TA. Check CH before adding any cal-hypo.","Balanced (−0.3 to +0.3). pH moves the LSI fastest — keep it in range and the rest holds."))')
ws.merge_cells("B21:K21"); ws["B21"].alignment = LEFT; ws.row_dimensions[21].height = 45
for state, fill, font in (("BALANCED", GREEN_FILL, GREEN_FONT), ("CORROSIVE", RED_FILL, RED_FONT), ("SCALING", AMBER_FILL, AMBER_FONT)):
    ws.conditional_formatting.add("B20", CellIsRule(operator="equal", formula=[f'"{state}"'], fill=fill, font=font))

section(ws, "A23", "Where each pH lands (all other readings held constant)")
header_row(ws, 24, ["pH", "LSI", "Result"], start_col=1)
for i, ph in enumerate([7.2, 7.4, 7.5, 7.6, 7.8, 8.0]):
    r = 25 + i
    text_cell(ws, f"A{r}", ph, "0.0")
    calc_cell(ws, f"B{r}", f"=ROUND(A{r}+$B$15+$B$16+VLOOKUP(MAX(1,$B$8-VLOOKUP(A{r},$P$5:$Q$11,2,TRUE)*$B$9),$J$5:$K$16,2,TRUE)-$B$18,2)", "+0.00;-0.00;0.00")
    calc_cell(ws, f"C{r}", f'=IF(B{r}<-0.3,"Corrosive",IF(B{r}>0.3,"Scaling","Balanced"))')
    ws.merge_cells(f"C{r}:E{r}")
ws.conditional_formatting.add("C25:C30", CellIsRule(operator="equal", formula=['"Balanced"'], fill=GREEN_FILL))
ws.conditional_formatting.add("C25:C30", CellIsRule(operator="equal", formula=['"Corrosive"'], fill=RED_FILL))
ws.conditional_formatting.add("C25:C30", CellIsRule(operator="equal", formula=['"Scaling"'], fill=AMBER_FILL))
note(ws, "A32", "Interpretation: below −0.3 corrosive, −0.3 to +0.3 balanced, above +0.3 scaling. Some salt-cell makers want −0.2 to +0.2.")
note(ws, "A33", "Lookup tables to the right are the standard LSI step tables (blue — editable). VLOOKUP uses the nearest value at or below the reading.")


def lookup_table(col_letter, next_col, title, rows, fmt_key="0", fmt_val="0.0"):
    header_row(ws, 4, [title, "Factor"], start_col=ws[f"{col_letter}1"].column)
    for i, (k, v) in enumerate(rows):
        input_cell(ws, f"{col_letter}{5 + i}", k, fmt_key); input_cell(ws, f"{next_col}{5 + i}", v, fmt_val)


lookup_table("D", "E", "Temp °F", [(0, 0.0), (32, 0.0), (37, 0.1), (46, 0.2), (53, 0.3), (60, 0.4), (66, 0.5), (76, 0.6), (84, 0.7), (94, 0.8), (105, 0.9), (128, 1.0)])
lookup_table("G", "H", "CH ppm", [(0, 0.0), (5, 0.3), (25, 1.0), (50, 1.3), (75, 1.5), (100, 1.6), (150, 1.8), (200, 1.9), (300, 2.1), (400, 2.2), (800, 2.5), (1000, 2.6)])
lookup_table("J", "K", "Carb. alk", [(0, 0.0), (5, 0.7), (25, 1.4), (50, 1.7), (75, 1.9), (100, 2.0), (125, 2.1), (150, 2.2), (200, 2.3), (300, 2.5), (400, 2.6), (800, 2.9)])
lookup_table("M", "N", "TDS ppm", [(0, 12.1), (1000, 12.1), (2000, 12.2), (3000, 12.25), (4000, 12.3), (5000, 12.35), (6000, 12.4)], "#,##0", "0.00")
lookup_table("P", "Q", "pH", [(6.0, 0.20), (7.0, 0.23), (7.2, 0.27), (7.4, 0.31), (7.6, 0.33), (7.8, 0.35), (8.0, 0.36)], "0.0", "0.00")
note(ws, "P13", "CYA → carbonate")
note(ws, "P14", "correction factor")
ws.freeze_panes = "A4"
print_setup(ws, landscape=True, area="A1:Q33")

# -------------------------------------------------------------- Weekly Log --
ws = wb.create_sheet("Weekly Log")
title_block(ws, "Weekly Log", "One row per visit. Out-of-range readings turn red using the Pool Profile targets.", 17)
set_widths(ws, {"A": 7, "B": 13, "C": 7, "D": 7, "E": 7, "F": 7, "G": 7, "H": 7, "I": 8, "J": 8, "K": 10, "L": 9, "M": 11, "N": 10, "O": 22, "P": 36, "Q": 10})
legend(ws, 3)
HDR, R0, R1 = 16, 17, 68
section(ws, "A4", "Season summary")
header_row(ws, 5, ["Parameter", "", "Avg", "Min", "Max", "Out of range", "", "Target"], start_col=1)
ws.merge_cells("A5:B5"); ws.merge_cells("F5:G5")
summary = [  # (row, label, log column, profile row or None, fmt)
    (6, "Free chlorine", "C", 25, PPM1), (7, "Combined chlorine", "D", 26, PPM1), (8, "pH", "E", 27, "0.00"),
    (9, "Total alkalinity", "F", 28, INT), (10, "Calcium hardness", "G", 29, INT), (11, "Cyanuric acid", "H", 30, INT),
    (12, "Salt", "I", 31, "#,##0"), (13, "Water temp °F", "J", None, INT), (14, "Filter PSI", "L", None, INT),
]
for r, lab, col, prow, fmt in summary:
    text_cell(ws, f"A{r}", lab); ws.merge_cells(f"A{r}:B{r}")
    rng = f"{col}${R0}:{col}${R1}"
    calc_cell(ws, f"C{r}", f"=IFERROR(AVERAGE({rng}),\"\")", fmt)
    calc_cell(ws, f"D{r}", f"=IF(COUNT({rng})=0,\"\",MIN({rng}))", fmt)
    calc_cell(ws, f"E{r}", f"=IF(COUNT({rng})=0,\"\",MAX({rng}))", fmt)
    if prow:
        calc_cell(ws, f"F{r}", f"=COUNTIF({rng},\"<\"&{PP}!$C${prow})+COUNTIF({rng},\">\"&{PP}!$D${prow})", INT)
        calc_cell(ws, f"H{r}", f"={PP}!$C${prow}&\" – \"&{PP}!$D${prow}")
    elif col == "L":
        calc_cell(ws, f"F{r}", f"=COUNTIF({rng},\">=\"&{FE}!$B$9)", INT)
        calc_cell(ws, f"H{r}", f"=\"clean at \"&{FE}!$B$9&\" psi\"")
    else:
        calc_cell(ws, f"F{r}", None); calc_cell(ws, f"H{r}", None)
    ws.merge_cells(f"F{r}:G{r}")

label(ws, "J5", "Weeks logged", bold=True); calc_cell(ws, "L5", f"=COUNT(B{R0}:B{R1})", INT, bold=True)
label(ws, "J6", "Weeks with any out-of-range reading"); calc_cell(ws, "L6", f"=COUNTIF(Q{R0}:Q{R1},\">0\")", INT)
label(ws, "J7", "Total liquid chlorine used (fl oz / gal)"); calc_cell(ws, "L7", f"=SUM(M{R0}:M{R1})", "#,##0"); calc_cell(ws, "M7", "=L7/128", "0.00")
label(ws, "J8", "Total muriatic acid used (fl oz / gal)"); calc_cell(ws, "L8", f"=SUM(N{R0}:N{R1})", "#,##0"); calc_cell(ws, "M8", "=L8/128", "0.00")
label(ws, "J9", "Chlorine price per gallon"); input_cell(ws, "L9", 4.5, MONEY)
label(ws, "J10", "Acid price per gallon"); input_cell(ws, "L10", 9, MONEY)
label(ws, "J11", "Chlorine cost"); calc_cell(ws, "L11", "=M7*L9", MONEY)
label(ws, "J12", "Acid cost"); calc_cell(ws, "L12", "=M8*L10", MONEY)
label(ws, "J13", "Total chemical cost (chlorine + acid)", bold=True); calc_cell(ws, "L13", "=L11+L12", MONEY, bold=True)
label(ws, "J14", "Average chemical cost per visit"); calc_cell(ws, "L14", "=IFERROR(L13/L5,0)", MONEY)
for r in range(5, 15): ws.merge_cells(f"J{r}:K{r}")
note(ws, "N9", "← type your prices")

header_row(ws, HDR, ["Week", "Date", "FC", "CC", "pH", "TA", "CH", "CYA", "Salt", "Temp °F", "Water level", "Filter PSI", "Chlorine (fl oz)", "Acid (fl oz)", "Other chemicals added", "Notes", "Out of range"])
example = [
    (datetime.date(2026, 6, 1), 3.5, 0.0, 7.6, 90, 300, 70, 3200, 78, "OK", 12, 0, 0, "", "Opened season. Cell output set to 60%."),
    (datetime.date(2026, 6, 8), 4.0, 0.2, 7.8, 100, 300, 70, 3200, 80, "OK", 13, 0, 24, "", ""),
    (datetime.date(2026, 6, 15), 2.5, 0.6, 7.5, 80, 310, 70, 3100, 82, "Low", 13, 64, 0, "", "Pool party — shocked, topped off water."),
    (datetime.date(2026, 6, 22), 4.5, 0.0, 7.7, 110, 320, 65, 3100, 84, "OK", 14, 0, 16, "", ""),
    (datetime.date(2026, 6, 29), 3.0, 0.2, 7.4, 90, 320, 65, 3000, 86, "OK", 15, 32, 0, "", "Skimmer weir stuck — freed."),
    (datetime.date(2026, 7, 6), 5.5, 0.0, 7.6, 90, 330, 60, 3000, 88, "OK", 16, 0, 0, "", "Cell output down to 50%."),
    (datetime.date(2026, 7, 13), 4.0, 0.2, 7.5, 100, 330, 60, 2900, 89, "OK", 17, 0, 0, "Salt 40 lb", ""),
    (datetime.date(2026, 7, 20), 3.5, 0.2, 7.8, 80, 340, 60, 2900, 90, "OK", 12, 32, 24, "", "Cleaned filter (PSI 17 → 12)."),
]
fmts = {"C": PPM1, "D": PPM1, "E": "0.0", "F": INT, "G": INT, "H": INT, "I": "#,##0", "J": INT, "L": INT, "M": INT, "N": INT}
for i in range(R1 - R0 + 1):
    r = R0 + i
    text_cell(ws, f"A{r}", i + 1, INT).alignment = CENTER
    vals = example[i] if i < len(example) else [None] * 15
    input_cell(ws, f"B{r}", vals[0], DATE)
    for j, col in enumerate("CDEFGHIJKLMNOP"):
        input_cell(ws, f"{col}{r}", vals[j + 1], fmts.get(col))
    oor = "+".join(
        f"IF({col}{r}=\"\",0,IF(OR({col}{r}<{PP}!$C${prow},{col}{r}>{PP}!$D${prow}),1,0))"
        for col, prow in zip("CDEFGHI", range(25, 32)))
    oor += f"+IF(L{r}=\"\",0,IF(L{r}>={FE}!$B$9,1,0))"
    calc_cell(ws, f"Q{r}", f"=IF(B{r}=\"\",\"\",{oor})", INT).alignment = CENTER
dropdown(ws, f"K{R0}:K{R1}", ["Low", "OK", "High"])
for col, prow in zip("CDEFGHI", range(25, 32)):
    rng = f"{col}{R0}:{col}{R1}"
    ws.conditional_formatting.add(rng, FormulaRule(
        formula=[f"AND(ISNUMBER({col}{R0}),OR({col}{R0}<{PP}!$C${prow},{col}{R0}>{PP}!$D${prow}))"], fill=RED_FILL, font=RED_FONT))
ws.conditional_formatting.add(f"L{R0}:L{R1}", FormulaRule(formula=[f"AND(ISNUMBER(L{R0}),L{R0}>={FE}!$B$9)"], fill=RED_FILL, font=RED_FONT))
ws.conditional_formatting.add(f"K{R0}:K{R1}", FormulaRule(formula=[f"OR(K{R0}=\"Low\",K{R0}=\"High\")"], fill=AMBER_FILL, font=AMBER_FONT))
ws.conditional_formatting.add(f"Q{R0}:Q{R1}", CellIsRule(operator="greaterThan", formula=["0"], fill=RED_FILL, font=RED_FONT))
ws.auto_filter.ref = f"A{HDR}:Q{R1}"
ws.freeze_panes = f"C{R0}"
print_setup(ws, landscape=True, area=f"A1:Q{R1}", title_rows=f"{HDR}:{HDR}")

# ----------------------------------------------------- Filter & Equipment --
ws = wb.create_sheet("Filter & Equipment")
title_block(ws, "Filter & Equipment", "Service intervals with automatic next-due dates, plus a service history", 7)
set_widths(ws, {"A": 38, "B": 16, "C": 14, "D": 14, "E": 14, "F": 12, "G": 44})
legend(ws, 3)
section(ws, "A4", "Equipment")
label(ws, "A5", "Filter type"); input_cell(ws, "B5", "Cartridge"); dropdown(ws, "B5", ["Cartridge", "DE", "Sand"])
label(ws, "A6", "Filter make / model"); input_cell(ws, "B6", "Pentair Clean & Clear Plus 420")
label(ws, "A7", "Clean-filter pressure (psi) — baseline"); input_cell(ws, "B7", 12, INT, note="Read the gauge right after a clean or backwash with the pump on its normal speed.")
label(ws, "A8", "Pressure rise that calls for a clean / backwash (psi)"); input_cell(ws, "B8", 8, INT, note="Industry rule: clean or backwash when the gauge reads 8–10 psi over the clean baseline.")
label(ws, "A9", "Clean / backwash when gauge reaches (psi)", bold=True); calc_cell(ws, "B9", "=B7+B8", INT, bold=True)
note(ws, "C9", "← the Weekly Log turns Filter PSI red at this number")
label(ws, "A10", "Pump make / model"); input_cell(ws, "B10", "Pentair IntelliFlo VSF")
label(ws, "A11", "Salt cell make / model (if any)"); input_cell(ws, "B11", "Hayward T-Cell-15")
label(ws, "A12", "Heater make / model (if any)"); input_cell(ws, "B12", "Raypak 406A")
for r in range(5, 13): ws.merge_cells(f"B{r}:C{r}") if r != 7 and r != 8 and r != 9 else None

section(ws, "A14", "Service schedule  (type the last date and the interval; next due, days left and status calculate)")
header_row(ws, 15, ["Item", "Last done", "Interval (days)", "Next due", "Days until due", "Status", "Notes"])
sched = [
    ("Filter clean (cartridge / DE grids)", datetime.date(2026, 7, 20), 90, "Or sooner when PSI hits the trigger above"),
    ("Filter cartridge / grid replacement", datetime.date(2025, 3, 1), 730, "Replace when pleats fray or PSI stays high after a clean"),
    ("Salt cell inspect & clean", datetime.date(2026, 8, 20), 90, "Only acid-wash if scale is visible; each wash shortens cell life"),
    ("Salt cell replacement", datetime.date(2023, 5, 1), 1825, "Typical life 3–7 years / 10,000 hours"),
    ("Pump inspection (seal, lid o-ring, noise)", datetime.date(2026, 4, 1), 180, ""),
    ("O-rings & lube (pump lid, filter tank, unions)", datetime.date(2026, 4, 1), 180, "Silicone lube only"),
    ("Heater service (burner, ignition, bypass)", datetime.date(2025, 10, 1), 365, "Before heating season"),
    ("Pressure gauge check / replace", datetime.date(2025, 4, 1), 365, "Gauges stick — tap it; replace if it does not return to 0"),
    ("Full water panel (store or lab test)", datetime.date(2026, 9, 1), 90, "CH, CYA, salt, metals, phosphates"),
    ("Phosphate test", datetime.date(2026, 9, 1), 30, ""),
    ("Timer / automation schedule check", datetime.date(2026, 3, 8), 180, "Seasonal run-time changes"),
    ("Chlorinator / feeder inspection", datetime.date(2026, 6, 1), 90, ""),
]
S0, S1 = 16, 33
for i in range(S1 - S0 + 1):
    r = S0 + i
    item, last, interval, nt = sched[i] if i < len(sched) else (None, None, None, None)
    input_cell(ws, f"A{r}", item); input_cell(ws, f"B{r}", last, DATE); input_cell(ws, f"C{r}", interval, INT)
    calc_cell(ws, f"D{r}", f"=IF(OR(B{r}=\"\",C{r}=\"\"),\"\",B{r}+C{r})", DATE)
    calc_cell(ws, f"E{r}", f"=IF(D{r}=\"\",\"\",D{r}-TODAY())", INT)
    calc_cell(ws, f"F{r}", f"=IF(E{r}=\"\",\"\",IF(E{r}<0,\"OVERDUE\",IF(E{r}<=14,\"Due soon\",\"OK\")))").alignment = CENTER
    input_cell(ws, f"G{r}", nt)
ws.conditional_formatting.add(f"F{S0}:F{S1}", CellIsRule(operator="equal", formula=['"OVERDUE"'], fill=RED_FILL, font=RED_FONT))
ws.conditional_formatting.add(f"F{S0}:F{S1}", CellIsRule(operator="equal", formula=['"Due soon"'], fill=AMBER_FILL, font=AMBER_FONT))
ws.conditional_formatting.add(f"F{S0}:F{S1}", CellIsRule(operator="equal", formula=['"OK"'], fill=GREEN_FILL, font=GREEN_FONT))
note(ws, "A34", "Status uses today's date, so it updates every time the file is opened.")

section(ws, "A36", "Service history")
header_row(ws, 37, ["Work done", "Date", "PSI before", "PSI after", "Done by", "", "Notes / parts used"])
ws.merge_cells("E37:F37")
hist = [
    ("Filter clean", datetime.date(2026, 7, 20), 17, 12, "MR", "Hosed cartridges, one pleat torn — order replacement"),
    ("Salt cell inspect", datetime.date(2026, 8, 20), None, None, "MR", "Light scale, rinsed only"),
    ("Pump lid o-ring lube", datetime.date(2026, 4, 1), None, None, "MR", ""),
    ("Filter clean", datetime.date(2026, 4, 1), 20, 12, "MR", "Spring clean-out"),
]
for i in range(20):
    r = 38 + i
    w, d, pb, pa, by, nt = hist[i] if i < len(hist) else (None,) * 6
    input_cell(ws, f"A{r}", w); input_cell(ws, f"B{r}", d, DATE); input_cell(ws, f"C{r}", pb, INT); input_cell(ws, f"D{r}", pa, INT)
    input_cell(ws, f"E{r}", by); ws.merge_cells(f"E{r}:F{r}"); input_cell(ws, f"G{r}", nt)
ws.freeze_panes = "A4"
print_setup(ws, area="A1:G57")

xlsx_path = OUT / "Pool-Maintenance-Log-and-Dosing.xlsx"
wb.save(xlsx_path)
print("wrote", xlsx_path)

# ==================================================================== PDF ==
from reportlab.platypus import Table as RLTable  # noqa

pdf_path = OUT / "Pool-Service-Log-Printable.pdf"
doc = pdf_doc(pdf_path, "Pool Service Log (Printable)")
doc.leftMargin = doc.rightMargin = 0.6 * inch
doc.topMargin = 0.7 * inch
P_TINY = ParagraphStyle("tiny", parent=P_SMALL, fontSize=7.5, leading=9)
P_CELL = ParagraphStyle("cell", parent=P_BODY, fontSize=8.5, leading=10, spaceAfter=0)
P_HEAD_CELL = ParagraphStyle("hc", parent=P_CELL, fontName="Helvetica-Bold", textColor=colors.white, alignment=1)
W = letter[0] - 1.2 * inch

CHL = dict(fc="2 – 4", cya="30 – 50", salt=None, name="Chlorine pool")
SALT = dict(fc="3 – 5", cya="60 – 80", salt="2,700 – 3,400", name="Salt pool")


def fill_lines(pairs, widths):
    """A borderless table of 'Label: ________' cells."""
    row = [Paragraph(f"<b>{k}</b> {'_' * n}", P_CELL) for k, n in pairs]
    t = RLTable([row], colWidths=widths)
    t.setStyle(TableStyle([("LEFTPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 6)]))
    return t


def log_page(kind):
    story = [Paragraph(f"Pool Service Log — {kind['name']}", P_TITLE),
             Paragraph("12 visits per sheet. Circle any reading outside the target range and note what you added.", P_SUB),
             fill_lines([("Customer:", 26), ("Address:", 34)], [W * 0.42, W * 0.58]),
             fill_lines([("Pool volume (gal):", 12), ("Surface:", 14), ("Filter clean PSI:", 8), ("Tech:", 12)], [W * 0.3, W * 0.25, W * 0.25, W * 0.2]),
             Spacer(1, 6)]
    heads = ["Date", "FC", "CC", "pH", "TA", "CH", "CYA"] + (["Salt"] if kind["salt"] else []) + ["Temp", "PSI", "Cl fl oz", "Acid fl oz", "Other added", "Init."]
    targets = ["Target", kind["fc"], "< 0.5", "7.4 – 7.6", "80 – 120", "200 – 400 *", kind["cya"]] + ([kind["salt"]] if kind["salt"] else []) + ["", "base + 8", "", "", "", ""]
    n = len(heads)
    fixed = {"Date": 0.7 * inch, "Other added": 0.95 * inch, "Init.": 0.4 * inch, "Cl fl oz": 0.56 * inch, "Acid fl oz": 0.6 * inch}
    rest = (W - sum(fixed.values())) / (n - len(fixed))
    widths = [fixed.get(h, rest) for h in heads]
    rows = [[Paragraph(h, P_HEAD_CELL) for h in heads], [Paragraph(t, P_TINY) for t in targets]]
    for _ in range(12):
        rows.append([Spacer(1, 27)] + [""] * (n - 1))
    t = RLTable(rows, colWidths=widths, repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#" + NAVY)),
        ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#" + GREY)),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#9CA3AF")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 3), ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    story += [t, Spacer(1, 6),
              Paragraph("* CH 200–400 for plaster/pebble; 175–225 for vinyl/fiberglass. Clean or backwash the filter when PSI reads 8–10 over the clean baseline. "
                        + ("Salt: check the cell's own spec — some want 3,000–3,500. " if kind["salt"] else "")
                        + "Shock when CC is over 0.5 ppm.", P_TINY),
              Spacer(1, 8),
              Paragraph("<b>Season notes / items to report to the customer</b>", P_CELL),
              RLTable([[Spacer(1, 16)] for _ in range(3)], colWidths=[W], style=TableStyle([("LINEBELOW", (0, 0), (-1, -1), 0.5, colors.HexColor("#9CA3AF"))])),
              PageBreak()]
    return story


def checklist_page(kind):
    salt = bool(kind["salt"])
    items = [
        "Check gate/access, note anything unusual before touching the water (leaks, low level, cloudy water, green corners)",
        "Skim surface debris; empty skimmer and pump baskets; check the weir door moves freely",
        "Brush walls, steps, tile line and behind ladders",
        "Vacuum or run the cleaner; check the cleaner bag/canister",
        "Test water: FC, CC, pH, TA (every visit); CH, CYA" + (", salt" if salt else "") + " (monthly)",
        "Dose from the sheet: chlorine first, then acid 4+ hours apart if possible; log every ounce",
        "Read the filter gauge; backwash or clean if PSI is 8–10 over the clean baseline; note before/after",
        "Check pump: prime, noise, lid o-ring, no air in the basket; check for drips at unions and the heater",
    ]
    if salt:
        items += ["Check the salt cell: display salt reading, output %, any flow or 'inspect cell' alerts; look through the cell for scale",
                  "Set cell output for the season (raise in heat and heavy use, drop in cool weather) rather than adding liquid chlorine every week"]
    else:
        items += ["Check the chlorinator/feeder: tablets in, dial setting right, no leaks; add tabs for the week"]
    items += ["Check water level (mid-skimmer) and the auto-fill; top off if low",
              "Check timer/automation schedule and heater setpoint if the customer uses it",
              "Lock the gate, leave the door hanger or send the service report with readings and what you added",
              "Note anything to quote: torn pleats, worn seals, cracked lids, hazy water, a cell near end of life"]
    story = [Paragraph(f"Route Stop Checklist — {kind['name']}", P_TITLE),
             Paragraph("Print a stack and keep them on the clipboard, or laminate one per truck.", P_SUB),
             fill_lines([("Customer:", 24), ("Date:", 14), ("Arrived:", 8), ("Left:", 8)], [W * 0.4, W * 0.24, W * 0.18, W * 0.18]),
             Spacer(1, 4)]
    story += checks(items)
    story += [Spacer(1, 8), Paragraph("Readings today", P_H2),
              fill_lines([("FC", 6), ("CC", 6), ("pH", 6), ("TA", 6), ("CH", 6), ("CYA", 6)] + ([("Salt", 6)] if salt else [("Temp", 6)]), [W / 7] * 7),
              fill_lines([("PSI before", 6), ("PSI after", 6), ("Water level", 8), ("Cell / feeder", 10)] if salt else [("PSI before", 6), ("PSI after", 6), ("Water level", 8), ("Feeder / tabs", 10)], [W * 0.2, W * 0.2, W * 0.28, W * 0.32]),
              Paragraph("Chemicals added", P_H2),
              fill_lines([("Chlorine fl oz", 8), ("Acid fl oz", 8), ("Other", 24)], [W * 0.28, W * 0.28, W * 0.44]),
              Paragraph("Notes / to quote", P_H2),
              RLTable([[Spacer(1, 15)] for _ in range(3)], colWidths=[W], style=TableStyle([("LINEBELOW", (0, 0), (-1, -1), 0.5, colors.HexColor("#9CA3AF"))])),
              PageBreak()]
    return story


def wrap_rows(rows):
    return [[Paragraph(str(c), P_CELL) for c in row] for row in rows]


def cheat_sheet():
    story = [Paragraph("Target Ranges & Dosing Cheat Sheet", P_TITLE),
             Paragraph("Standard residential ranges and per-10,000-gallon doses. Your pool: dose × (gallons ÷ 10,000).", P_SUB),
             Paragraph("Target ranges", P_H2),
             pdf_table(["Parameter", "Chlorine pool", "Salt pool", "Why it matters"], wrap_rows([
                 ["Free chlorine (FC)", "2 – 4 ppm", "3 – 5 ppm", "Sanitizer. Below 1 ppm algae starts; keep FC ≥ 7.5% of CYA."],
                 ["Combined chlorine (CC)", "< 0.5 ppm", "< 0.5 ppm", "Chloramines — the 'chlorine smell'. Shock when over 0.5."],
                 ["pH", "7.4 – 7.6", "7.4 – 7.6", "Comfort, chlorine efficiency, scale. Salt cells push pH up."],
                 ["Total alkalinity (TA)", "80 – 120 ppm", "80 – 120 ppm", "pH buffer. Salt pools are often happier at 70 – 90."],
                 ["Calcium hardness (CH)", "200 – 400 ppm plaster / pebble; 175 – 225 vinyl / fiberglass", "same as chlorine", "Low CH etches plaster; high CH scales tile, cell and heater."],
                 ["Cyanuric acid (CYA)", "30 – 50 ppm", "60 – 80 ppm", "UV shield for chlorine. Only dilution lowers it."],
                 ["Salt", "—", "2,700 – 3,400 ppm", "Per the cell's spec. Cells read low when scaled."],
                 ["Phosphates", "< 500 ppb", "< 500 ppb", "Algae food; treat when high."],
                 ["LSI", "−0.3 to +0.3", "−0.3 to +0.3", "Balanced water. Negative = corrosive, positive = scaling."],
             ]), col_widths=[1.35 * inch, 1.75 * inch, 1.05 * inch, W - 4.15 * inch], font_size=8.5),
             Paragraph("Doses per 10,000 gallons", P_H2),
             pdf_table(["To…", "Add", "Notes"], wrap_rows([
                 ["Raise FC 1 ppm", "10 fl oz liquid chlorine 12.5%  ·  or 2 oz cal-hypo 73%", "10% chlorine: 12.5 fl oz. Pour in front of a return, pump on."],
                 ["Lower pH 0.1", "8 fl oz muriatic acid 31.45% at TA 100", "Approximation — scale by TA ÷ 100. Also drops TA ~3 ppm. Retest in 4 h."],
                 ["Raise pH 0.2", "6 oz soda ash", "Or aerate. Soda ash also lifts TA."],
                 ["Raise TA 10 ppm", "1.5 lb sodium bicarbonate", "Broadcast; retest after 6 h."],
                 ["Lower TA 10 ppm", "25.6 fl oz muriatic acid, then aerate", "Acid drops pH and TA; aeration brings pH back without TA."],
                 ["Raise CH 10 ppm", "1.25 lb calcium chloride 77%", "1.0 lb of 94–97% flake. Pre-dissolve; not with baking soda same day."],
                 ["Raise CYA 10 ppm", "13 oz stabilizer", "Skimmer sock; no backwash 48 h; retest in a week."],
                 ["Raise salt 100 ppm", "8.34 lb pool salt", "40 lb bag ≈ 480 ppm per 10,000 gal. Wait 24 h before reading the cell."],
                 ["Lower CH / CYA / salt", "Dilute only", "Drain fraction = (current − target) ÷ current."],
             ]), col_widths=[1.3 * inch, 2.7 * inch, W - 4.0 * inch], font_size=8.5),
             Paragraph("Quick math", P_H2),
             Paragraph("Multiplier = pool gallons ÷ 10,000 (a 22,000-gal pool is 2.2). Dose = (change needed ÷ step) × dose per step × multiplier. "
                       "Example: raise FC from 2 to 4 ppm in 22,000 gal → 2 × 10 fl oz × 2.2 = 44 fl oz of 12.5% chlorine.", P_BODY),
             Paragraph("Filter: clean or backwash when the gauge reads 8–10 psi over the clean baseline. Shock: raise FC to 10× CC, or to 40% of CYA for algae. "
                       "Never mix chemicals; add acid and chlorine hours apart; split big corrections over two visits.", P_SMALL),
             PageBreak()]
    return story


story = cheat_sheet() + log_page(CHL) + checklist_page(CHL) + log_page(SALT) + checklist_page(SALT)
story.pop()  # trailing page break
build_pdf(doc, story)
print("wrote", pdf_path)
