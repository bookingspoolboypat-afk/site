"""Builds the Price Increase Letter & Rate Review Kit into files/."""
from __future__ import annotations
import sys, pathlib, math
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1] / "_build"))
from helpers import *  # noqa
from docblocks import *  # noqa

HERE = pathlib.Path(__file__).resolve().parent
OUT = HERE / "files"
OUT.mkdir(exist_ok=True)

# ============================================================== LETTERS
letters_blocks = [
    ("p", "Five ready-to-send templates plus a short rollout guide. Pick the one that matches the account, replace the highlighted fields, and send it 30 days before the new rate takes effect. Each template is written to be sent as an email or printed on letterhead; the text-message version is for accounts you normally text."),
    ("box", ["Three rules that make every one of these work", "1. State the new rate and the date. Don't apologize, don't ask permission.   2. Keep it short; long letters read as guilty.   3. Give them one easy way to respond, then move on with the route."]),

    ("h1", "1. Annual adjustment"),
    ("small", "Use for: the routine yearly increase on healthy accounts. Send it the same month every year so customers come to expect it."),
    ("p", "Subject: Your [BUSINESS NAME] rate for [YEAR]"),
    ("p", "Hi [CUSTOMER FIRST NAME],"),
    ("p", "Thank you for being a [BUSINESS NAME] customer this year. Starting [EFFECTIVE DATE], your [weekly pool service / lawn service / cleaning] rate will be [NEW RATE] per [month / visit], up from [OLD RATE]."),
    ("p", "We review rates once a year so that we can keep the same technician on your route, keep our trucks stocked, and keep showing up on the day we say we will. Nothing about your service changes."),
    ("p", "If you're on autopay, there's nothing you need to do; the new rate will show on your [MONTH] invoice. Questions? Reply here or text [PHONE]."),
    ("p", "Thanks again for your business,\n[OWNER NAME], [BUSINESS NAME]"),

    ("h1", "2. Cost-driven increase"),
    ("small", "Use for: a mid-year increase you can tie to real cost changes (chemicals, fuel, insurance, labor). One sentence of reason, then the number."),
    ("p", "Subject: A change to your [BUSINESS NAME] rate starting [EFFECTIVE DATE]"),
    ("p", "Hi [CUSTOMER FIRST NAME],"),
    ("p", "Over the past [12] months our cost of [chlorine and acid / fuel / insurance / labor] has gone up by roughly [X]%, and we've absorbed that as long as we could. Starting [EFFECTIVE DATE], your rate will be [NEW RATE] per [month / visit] (currently [OLD RATE])."),
    ("p", "That's about [$X] more per [month / visit]. It lets us keep using the same [products / equipment / crew] you've had, rather than cutting corners to hold the old price."),
    ("p", "Your service day, technician and everything included in your plan stay exactly the same. If you have questions, reply here or text [PHONE] and I'll answer personally."),
    ("p", "Thank you,\n[OWNER NAME], [BUSINESS NAME]"),

    ("h1", "3. Long-time customer on a legacy rate"),
    ("small", "Use for: the account that has been with you for years at a rate you set when you were starting out. Acknowledge the history, then bring them most of the way to current pricing."),
    ("p", "Subject: An update on your rate, and a thank-you"),
    ("p", "Hi [CUSTOMER FIRST NAME],"),
    ("p", "You've been with [BUSINESS NAME] since [YEAR], which makes you one of our first customers. I'm grateful for that, and I've kept your rate at [OLD RATE] far longer than any other account."),
    ("p", "It's time to bring it in line with what we charge today. Starting [EFFECTIVE DATE], your rate will be [NEW RATE] per [month / visit]. That's still [$X] below our current rate for a new customer with a similar [pool / property], and it will hold for at least the next [12] months."),
    ("p", "Everything else stays the same: [TECHNICIAN NAME] on [SERVICE DAY], same plan, same standard. If you'd like to talk it through, call or text me directly at [PHONE]; I'd rather hear from you than have you wonder."),
    ("p", "With thanks,\n[OWNER NAME], [BUSINESS NAME]"),

    ("h1", "4. Underpriced account brought to market rate, with a scope option"),
    ("small", "Use for: the account that costs you money at the current rate (big pool, long drive, constant debris, extra rooms). Give a real choice: full scope at the right price, or a smaller scope at a smaller price. Either answer fixes the margin."),
    ("p", "Subject: Two options for your [BUSINESS NAME] service starting [EFFECTIVE DATE]"),
    ("p", "Hi [CUSTOMER FIRST NAME],"),
    ("p", "We've reviewed the time and materials your [pool / property / home] needs each [week / visit], and the current rate of [OLD RATE] no longer covers it. Rather than quietly do less, I'd like you to choose how we go forward starting [EFFECTIVE DATE]:"),
    ("bullets", [
        "Option A, same service: everything you get today, at [NEW RATE] per [month / visit].",
        "Option B, lighter service: [DESCRIBE THE REDUCED SCOPE, e.g. every-other-week visits / chemicals only, no brushing / 3 rooms instead of 5 / front yard only], at [REDUCED RATE] per [month / visit].",
    ]),
    ("p", "Reply with \"A\" or \"B\" by [RESPONSE DATE]. If we don't hear from you, we'll continue with Option A so your service isn't interrupted. Happy to talk it through: [PHONE]."),
    ("p", "Thank you,\n[OWNER NAME], [BUSINESS NAME]"),

    ("h1", "5. Text-message version"),
    ("small", "Use for: accounts you already text with. Send the first message 30 days out, the reminder 7 days out. Keep each under 320 characters so it doesn't split."),
    ("box", ["30 days out", "Hi [FIRST NAME], it's [OWNER NAME] at [BUSINESS NAME]. Heads-up: starting [EFFECTIVE DATE] your [monthly] rate goes to [NEW RATE] (from [OLD RATE]). Same tech, same day, same service. Nothing to do if you're on autopay. Questions? Just reply here. Thanks for your business!"]),
    ("box", ["7 days out (reminder)", "Hi [FIRST NAME], quick reminder that your [BUSINESS NAME] rate changes to [NEW RATE] on [EFFECTIVE DATE], as mentioned last month. Thanks again, we appreciate you."]),
    ("box", ["If they reply with a question", "Totally fair question. [One sentence: chemicals/fuel/labor are up X% / we review rates every year / your pool takes about X minutes longer than our average stop.] The new rate keeps [TECH NAME] on your route and our standard where it is. Want me to call you to talk it through?"]),

    ("pagebreak",),
    ("h1", "How to roll out a price increase without losing customers"),
    ("h2", "Timing"),
    ("bullets", [
        "Raise rates when service is visibly good: the start of the busy season (pools: March–April; lawns: spring green-up; cleaning: after the holidays; pest: early spring) or right after a strong month of on-time visits and photo reports.",
        "Never raise rates right after a missed visit, a complaint or a repair dispute. Fix that first, wait a month, then send the letter.",
        "Pick one annual date and keep it. Customers who expect an adjustment every [January] don't argue about it.",
    ]),
    ("h2", "Give 30 days' notice, in writing"),
    ("bullets", [
        "30 days is long enough to be fair and short enough that nobody forgets. State the effective date and the new rate in the first two sentences.",
        "Email or letter first, text as a reminder a week out. A conversation on the doorstep is not notice; send the written version even if you've already talked.",
        "Update your service agreement so it says rates are reviewed annually with 30 days' notice. Then the letter is the agreement working, not a surprise.",
    ]),
    ("h2", "Don't over-explain"),
    ("bullets", [
        "One sentence of reason is plenty. A page of reasons invites a page of counter-arguments.",
        "Never apologize for the increase and never ask \"is that okay?\" You're informing them, not requesting permission.",
        "Don't share your costs or margins in detail; \"our costs are up about 12%\" is fine, a breakdown is not.",
    ]),
    ("h2", "Batch by route, not all at once"),
    ("bullets", [
        "Send one route (or one service day) per week. If a few accounts push back, you can handle them in the same week they land, and you're not fielding 40 calls in one afternoon.",
        "Start with the route where your relationship is strongest. Early wins make the next batch easier.",
        "Use the Rate-Review Calculator to decide who gets which letter: healthy accounts get the annual adjustment, flagged accounts get letter 3 or 4.",
        "Track it. Mark each account Sent / Accepted / Declined in the calculator's Status column so you know your real churn instead of guessing.",
    ]),
    ("h2", "The three objections you'll hear, and what to say"),
    ("table", ["Objection", "What they mean", "Say this"], [
        ["\"That's a big jump.\"", "They want to know it's not arbitrary.", "\"It is a real change, and I held the old rate as long as I could. It's the first increase since [YEAR], and it's what we charge every customer with a similar [pool / property]. Everything about your service stays the same.\""],
        ["\"The guy down the street charges less.\"", "They're testing whether you'll fold.", "\"He might, and if price is the main thing, I understand. What you get from us is [same tech every week / photo reports / we actually show up]. I'd rather keep you at the right price than lose money on the stop. If it helps, I can offer [Option B: reduced scope] at [REDUCED RATE].\""],
        ["\"I've been with you for years.\"", "They want the loyalty acknowledged.", "\"You have, and that's why you've been at the old rate longer than anyone. Your new rate is still [$X] under what a new customer pays, and it's locked for the next 12 months.\""],
    ], [1.5, 1.5, 3.5]),
    ("h2", "What to expect"),
    ("p", "A well-run increase of 5–10% typically loses 0–3% of accounts, and the ones that leave are usually the ones costing you money. Run the Summary tab in the calculator: it shows how much churn you can absorb and still come out ahead. It's almost always more than you fear."),
    ("checks", ["Calculator filled in and flagged accounts reviewed", "Letter chosen per account (1, 2, 3 or 4)", "Effective date at least 30 days out", "Service agreement updated with annual review wording", "Route batch schedule set (one route per week)", "Status column updated as replies come in", "Follow-up text sent 7 days before the effective date", "Billing / autopay amounts updated on the effective date"]),
]

# ============================================================== CALCULATOR
EXAMPLES = [  # customer, route/day, monthly rate, minutes on site, drive minutes, visits/month, chem $ per visit, status
    ("Anderson, 4120 Palm Ct", "Mon", 175, 25, 8, 4.33, 6, "Accepted"),
    ("Bautista, 88 Seabreeze Dr", "Mon", 140, 30, 6, 4.33, 7, "Sent"),
    ("Chen, 1502 Ridge Rd", "Mon", 195, 28, 10, 4.33, 8, ""),
    ("Delgado, 7 Cove Ln (spa only)", "Tue", 120, 18, 5, 4.33, 4, ""),
    ("Evans, 310 Lakeview (large + spa)", "Tue", 210, 40, 12, 4.33, 12, "Sent"),
    ("Foster, 22 Marsh Dr", "Tue", 150, 35, 9, 4.33, 8, "Declined"),
    ("Garcia, 903 Sunrise Blvd", "Wed", 180, 25, 7, 4.33, 6, ""),
    ("Huang, 45 Willow Way (since 2019)", "Wed", 110, 30, 15, 4.33, 6, "Accepted"),
    ("Ibrahim, 600 Bay St (screened)", "Wed", 165, 20, 6, 4.33, 5, ""),
    ("Jackson, 18 Orchard Ave (biweekly)", "Thu", 95, 30, 10, 2.17, 7, ""),
    ("Kowalski, 2201 Hilltop Rd", "Thu", 185, 30, 6, 4.33, 7, ""),
    ("Lopez, 71 Cypress Ct (HOA, 3 pools)", "Thu", 420, 75, 4, 4.33, 18, ""),
    ("Martin, 5 Dune Ct (salt)", "Fri", 170, 24, 9, 4.33, 5, ""),
    ("Nguyen, 1300 River Rd (heavy debris)", "Fri", 155, 38, 11, 4.33, 10, "Reduced scope"),
    ("O'Brien, 9 Harbor View (monthly filter clean)", "Fri", 65, 45, 15, 1, 3, ""),
]
LABOR_HR, OVERHEAD, T_MARGIN, T_RPH, ROUND_TO, CHURN = 26, 5, 0.30, 65, 5, 0.10
FIRST, N = 16, 200
LAST = FIRST + N - 1
STATUSES = ["Pending", "Sent", "Accepted", "Declined", "Reduced scope", "Cancelled"]

def mirror():
    """Python copy of the sheet math, printed for a sanity check of the example rows."""
    out = []
    for name, _, c, d, e, f, g, _s in EXAMPLES:
        h = (d + e) * f / 60; L = (d + e) * f * LABOR_HR / 60 + g * f + OVERHEAD * f
        m = c - L; n = m / c; o = c / h; flag = n < T_MARGIN or o < T_RPH
        q = math.ceil(max(c, L / (1 - T_MARGIN), T_RPH * h) / ROUND_TO) * ROUND_TO if flag else c
        out.append((name[:22], c, round(n * 100), round(o), "REVIEW" if flag else "OK", q, q - c))
    return out

def build_calculator():
    wb = Workbook()
    start_here_sheet(wb, "Rate Review Calculator", [
        "Go to the Inputs tab. Set your fully loaded labor cost per hour (wages + payroll taxes + workers comp + benefits, or what you'd pay yourself), overhead per stop, target margin and target revenue per hour.",
        "Replace the 15 example customers with your own list: name, route/day, current monthly rate, minutes on site, drive minutes, visits per month (weekly = 4.33, every other week = 2.17, monthly = 1) and chemicals/materials per visit. Up to 200 rows.",
        "Read the grey columns: cost, profit, margin and revenue per hour for every account. Rows that miss either target are flagged REVIEW and get a suggested new rate, rounded up to the nearest $5.",
        "Open the Summary tab: how many accounts are flagged, the monthly and annual uplift if everyone accepts, and what happens at the churn rate you expect. The break-even churn line tells you how many accounts you can afford to lose.",
        "As you send letters, set the Status column on Inputs (Sent / Accepted / Declined / Reduced scope / Cancelled). The Summary tracks uplift secured so far.",
    ], tips=[
        "Overhead per stop = (monthly overhead you can't tie to one job: truck payment, insurance, software, phone, licenses) ÷ stops per month. Most 1–2 truck operations land between $3 and $8.",
        "Revenue per hour includes drive time. That's on purpose: a 20-minute stop that's 20 minutes from the last one is a 40-minute stop.",
        "Don't lower the targets to make the flags go away. If half your route is flagged, the route is underpriced, and the Summary tab will show you what that costs per year.",
        "Sort or filter freely; the formulas reference their own row. Just don't insert columns between A and U.",
    ])

    ws = wb.create_sheet("Inputs")
    title_block(ws, "Inputs: cost settings and customer list", "Blue = type here. Grey = calculated. Flagged rows are highlighted.", 12)
    label(ws, "A4", "Cost settings and targets", bold=True)
    rows = [
        ("A5", "Fully loaded labor cost per hour", "B5", LABOR_HR, MONEY, "Wages plus payroll taxes, workers comp and benefits. Owner doing the work? Use what you'd have to pay someone."),
        ("A7", "Overhead per stop", "B7", OVERHEAD, MONEY, "Monthly overhead (truck, insurance, software, phone) divided by stops per month."),
        ("A8", "Target margin per account", "B8", T_MARGIN, PCT, "Profit after labor, materials and per-stop overhead. 30–40% is typical for a healthy route."),
        ("A9", "Target revenue per hour (incl. drive)", "B9", T_RPH, MONEY, "What an hour of truck time must bring in. Pools $65–90, lawns $60–80, cleaning $50–70 per person-hour."),
        ("A10", "Round suggested rates up to nearest", "B10", ROUND_TO, MONEY0, "$5 keeps rates looking deliberate."),
    ]
    for la, lt, ca, v, fmt, nt in rows:
        label(ws, la, lt); input_cell(ws, ca, v, fmt, nt); note(ws, "C" + la[1:], nt)
    label(ws, "A6", "Labor cost per minute"); calc_cell(ws, "B6", "=B5/60", MONEY); note(ws, "C6", "Calculated from the hourly figure above.")
    legend(ws, 12)
    note(ws, "D12", "Visits per month: weekly = 4.33, every other week = 2.17, monthly = 1")
    headers = ["Customer", "Route / day", "Current monthly rate", "Minutes on site per visit", "Drive minutes per visit", "Visits per month",
               "Chem / materials per visit", "Hours per month", "Labor cost / month", "Materials / month", "Overhead / month", "Total cost / month",
               "Profit / month", "Margin %", "Revenue per hour", "Flag", "Suggested new rate", "Increase $", "Increase %", "Margin at new rate", "Status"]
    header_row(ws, 15, headers)
    ws.row_dimensions[15].height = 44
    for i in range(N):
        r = FIRST + i
        ex = EXAMPLES[i] if i < len(EXAMPLES) else ("", "", None, None, None, None, None, "")
        for col, v, fmt in (("A", ex[0], None), ("B", ex[1], None), ("C", ex[2], MONEY), ("D", ex[3], "0"), ("E", ex[4], "0"), ("F", ex[5], "0.00"), ("G", ex[6], MONEY)):
            input_cell(ws, f"{col}{r}", v, fmt)
        f = {
            "H": f'=IF(A{r}="","",(D{r}+E{r})*F{r}/60)',
            "I": f'=IF(A{r}="","",(D{r}+E{r})*F{r}*$B$6)',
            "J": f'=IF(A{r}="","",G{r}*F{r})',
            "K": f'=IF(A{r}="","",$B$7*F{r})',
            "L": f'=IF(A{r}="","",I{r}+J{r}+K{r})',
            "M": f'=IF(A{r}="","",C{r}-L{r})',
            "N": f'=IF(OR(A{r}="",C{r}=0),"",M{r}/C{r})',
            "O": f'=IF(OR(A{r}="",H{r}=0),"",C{r}/H{r})',
            "P": f'=IF(A{r}="","",IF(OR(N{r}<$B$8,O{r}<$B$9),"REVIEW","OK"))',
            "Q": f'=IF(A{r}="","",IF(P{r}="REVIEW",CEILING(MAX(C{r},L{r}/(1-$B$8),$B$9*H{r}),$B$10),C{r}))',
            "R": f'=IF(A{r}="","",Q{r}-C{r})',
            "S": f'=IF(OR(A{r}="",C{r}=0),"",R{r}/C{r})',
            "T": f'=IF(OR(A{r}="",Q{r}=0),"",(Q{r}-L{r})/Q{r})',
        }
        fmts = {"H": NUM1, "I": MONEY, "J": MONEY, "K": MONEY, "L": MONEY, "M": MONEY, "N": PCT, "O": MONEY, "P": None, "Q": MONEY, "R": MONEY, "S": PCT, "T": PCT}
        for col, formula in f.items():
            c = calc_cell(ws, f"{col}{r}", formula, fmts[col])
            if col == "P": c.alignment = CENTER
        input_cell(ws, f"U{r}", ex[7] or None)
    dropdown(ws, f"U{FIRST}:U{LAST}", STATUSES)
    ws.conditional_formatting.add(f"A{FIRST}:U{LAST}", FormulaRule(formula=[f'$P{FIRST}="REVIEW"'], fill=PatternFill("solid", fgColor="FDE2E1"), font=Font(color="9F1239")))
    ws.conditional_formatting.add(f"P{FIRST}:P{LAST}", CellIsRule(operator="equal", formula=['"OK"'], font=Font(color="166534", bold=True)))
    ws.freeze_panes = "C16"
    set_widths(ws, {"A": 34, "B": 10, "C": 12, "D": 11, "E": 11, "F": 10, "G": 11, "H": 10, "I": 11, "J": 11, "K": 11, "L": 11, "M": 11, "N": 10, "O": 11, "P": 10, "Q": 12, "R": 11, "S": 10, "T": 11, "U": 15})
    ws.auto_filter.ref = f"A15:U{LAST}"

    sm = wb.create_sheet("Summary")
    title_block(sm, "Summary: what the increase is worth", "Everything here updates from the Inputs tab. The only blue cell is your expected churn.", 6)
    rng = lambda col: f"Inputs!{col}{FIRST}:{col}{LAST}"
    items = [
        (4, "Accounts entered", f"=COUNTA({rng('A')})", "0"),
        (5, "Accounts flagged for review", f'=COUNTIF({rng("P")},"REVIEW")', "0"),
        (6, "Share of accounts flagged", '=IF(B4=0,"",B5/B4)', PCT),
        (7, "Current monthly revenue", f"=SUM({rng('C')})", MONEY),
        (8, "Current monthly profit (after labor, materials, overhead per stop)", f"=SUM({rng('M')})", MONEY),
        (9, "Current blended margin", '=IF(B7=0,"",B8/B7)', PCT),
        (10, "Monthly revenue of flagged accounts", f'=SUMIF({rng("P")},"REVIEW",{rng("C")})', MONEY),
        (11, "Monthly profit of flagged accounts (often near zero or negative)", f'=SUMIF({rng("P")},"REVIEW",{rng("M")})', MONEY),
        (13, "Monthly revenue if every suggested rate is accepted", f"=SUM({rng('Q')})", MONEY),
        (14, "Total monthly uplift if all accepted", f"=SUM({rng('R')})", MONEY),
        (15, "Annual uplift if all accepted", "=B14*12", MONEY),
        (16, "Average increase on flagged accounts", f'=IFERROR(AVERAGEIF({rng("P")},"REVIEW",{rng("S")}),"")', PCT),
        (17, "Blended margin after increase", '=IF(B13=0,"",(B8+B14)/B13)', PCT),
    ]
    for r, t, fml, fmt in items:
        label(sm, f"A{r}", t); calc_cell(sm, f"B{r}", fml, fmt, bold=r in (14, 15))
    label(sm, "A19", "What if some flagged accounts leave?", bold=True)
    label(sm, "A20", "Expected churn among flagged accounts"); input_cell(sm, "B20", CHURN, PCT, "Share of flagged accounts you expect to cancel rather than accept. 5–15% is typical for a 30-day-notice increase.")
    note(sm, "C20", "Type your guess. 5–15% is typical when you give 30 days' notice.")
    items2 = [
        (21, "Accounts you'd expect to lose", "=B20*B5", NUM1),
        (22, "Monthly uplift kept (accounts that stay)", "=(1-B20)*B14", MONEY),
        (23, "Monthly revenue lost (accounts that leave)", "=B20*B10", MONEY),
        (24, "Net monthly revenue change with churn", "=B22-B23", MONEY),
        (25, "Net monthly profit change with churn (lost accounts take their small profit with them)", "=B22-B20*B11", MONEY),
        (26, "Net annual profit change with churn", "=B25*12", MONEY),
        (27, "Break-even churn: you come out ahead on revenue as long as churn stays under", '=IF(B14+B10=0,"",B14/(B14+B10))', PCT),
        (28, "Hours per month freed up if those accounts leave", f'=B20*SUMIF({rng("P")},"REVIEW",{rng("H")})', NUM1),
    ]
    for r, t, fml, fmt in items2:
        label(sm, f"A{r}", t); calc_cell(sm, f"B{r}", fml, fmt, bold=r in (25, 27))
    label(sm, "A30", "Rollout tracker (from the Status column on Inputs)", bold=True)
    header_row(sm, 31, ["Status", "Accounts", "Monthly uplift", "Current revenue"])
    for i, st in enumerate(STATUSES):
        r = 32 + i
        label(sm, f"A{r}", st)
        calc_cell(sm, f"B{r}", f'=COUNTIF({rng("U")},A{r})', "0")
        calc_cell(sm, f"C{r}", f'=SUMIF({rng("U")},A{r},{rng("R")})', MONEY)
        calc_cell(sm, f"D{r}", f'=SUMIF({rng("U")},A{r},{rng("C")})', MONEY)
    r = 32 + len(STATUSES)
    label(sm, f"A{r}", "Uplift secured so far (Accepted)", bold=True); calc_cell(sm, f"B{r}", "=C34", MONEY, bold=True)
    label(sm, f"A{r+1}", "Revenue lost so far (Cancelled)", bold=True); calc_cell(sm, f"B{r+1}", "=D37", MONEY, bold=True)
    note(sm, f"A{r+3}", "Reading it: if the net annual profit change with churn is positive, send the letters. If break-even churn is above 25%, you'd have to lose a quarter of the flagged accounts before the increase hurt you.")
    set_widths(sm, {"A": 70, "B": 16, "C": 16, "D": 16})

    path = OUT / "Rate-Review-Calculator.xlsx"; wb.save(path); print("   Rate-Review-Calculator.xlsx")
    return path

# ============================================================== SCRIPTS PDF
def build_scripts_pdf():
    pdf = OUT / "Customer-Conversation-Scripts.pdf"
    doc = pdf_doc(pdf, "Price Increase Conversation Scripts")
    H = P_H2
    s = [Paragraph("Price Increase Conversation Scripts", P_TITLE),
         Paragraph("Phone, text and in-person. Say the number, say the date, stop talking. Keep this in the truck.", P_SUB),
         Paragraph("Phone (calling a flagged account before the letter lands)", H),
         Paragraph(rl("\"Hi [FIRST NAME], it's [OWNER NAME] from [BUSINESS NAME]. Got two minutes? I'm calling because we're updating rates on [EFFECTIVE DATE], and I wanted you to hear it from me rather than an email. Your [monthly] rate is going from [OLD RATE] to [NEW RATE]. Nothing changes with the service; [TECH NAME] is still there every [SERVICE DAY]. I'll send the details in writing today so you have them. Any questions for me?\""), P_BODY),
         Paragraph("<b>Then be quiet.</b> If they say fine: \"Great, thanks for your business.\" If they push back, use the objection lines below. Don't negotiate on the call; offer to think it over and call back tomorrow if you need to.", P_BODY),
         Paragraph("Text (accounts you normally text)", H),
         Paragraph(rl("Hi [FIRST NAME], it's [OWNER NAME] at [BUSINESS NAME]. Heads-up: starting [EFFECTIVE DATE] your monthly rate goes to [NEW RATE] (from [OLD RATE]). Same tech, same day, same service. Nothing to do if you're on autopay. Reply here with any questions. Thanks for your business!"), P_BODY),
         Paragraph(rl("Reminder, 7 days out: Hi [FIRST NAME], quick reminder that your rate changes to [NEW RATE] on [EFFECTIVE DATE], as mentioned last month. Thanks again."), P_BODY),
         Paragraph("In person (at the gate or the door)", H),
         Paragraph(rl("\"Before I go, one thing: our rates are going up on [EFFECTIVE DATE]; yours will be [NEW RATE]. You'll get it in writing this week, I just didn't want it to be a surprise. Everything else stays the same.\" Smile, thank them, leave. Never do the whole conversation on the doorstep; the letter is the record."), P_BODY),
         Paragraph("The three objections", H),
         rl_table(["They say", "You say"], [
             ["\"That's a big jump.\"", "\"It is a real change, and I held the old rate as long as I could. It's the first increase since [YEAR] and it's what every customer with a similar [pool / property] pays. Your service doesn't change.\""],
             ["\"The guy down the street is cheaper.\"", "\"He might be. What you get from us is [same tech every week / photo reports / we show up]. I'd rather keep you at the right price than lose money on the stop. If budget is the issue, I can do [REDUCED SCOPE] for [REDUCED RATE].\""],
             ["\"I've been with you for years.\"", "\"You have, and that's why you've been at the old rate longer than anyone. Your new rate is still [$X] under what a new customer pays, and it's locked for 12 months.\""],
         ], [1.7, 4.8], small=True),
         Spacer(1, 6),
         Paragraph("<b>Rules:</b> state the new rate and the date in the first sentence · one reason, max · never apologize or ask if it's okay · offer reduced scope, not a discount · if they cancel, thank them and offer to help with the handoff; a third come back within a year.", P_SMALL)]
    build_pdf(doc, s); print("   Customer-Conversation-Scripts.pdf")

if __name__ == "__main__":
    for f in OUT.glob("*"): f.unlink()
    build_doc("Price-Increase-Letters", "Price Increase Letters", "Five templates plus a rollout guide · replace the highlighted fields · send 30 days before the effective date", letters_blocks, OUT)
    build_calculator()
    build_scripts_pdf()
    print("   PDF methods:", PDF_METHOD)
    print("   Example-row mirror (name, rate, margin%, rev/hr, flag, suggested, +$):")
    for row in mirror(): print("     ", row)
