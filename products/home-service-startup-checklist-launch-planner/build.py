"""Builds the Home-Service Business Startup Checklist & 90-Day Launch Planner into files/."""
from __future__ import annotations
import sys, pathlib, csv, io, zipfile, datetime
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1] / "_build"))
from helpers import *  # noqa
from openpyxl.worksheet.datavalidation import DataValidation

HERE = pathlib.Path(__file__).resolve().parent
OUT = HERE / "files"; OUT.mkdir(exist_ok=True)
INDUSTRIES = ["Pool service", "Landscaping", "House cleaning", "Pressure washing", "Pest control"]

# ------------------------------------------------------------------ shared content --
LEGAL = [
    "Pick a business name; check your state's business registry, the domain and social handles before you print anything",
    "Form the entity: an LLC through [YOUR STATE] Secretary of State (typically $50–$500) or start as a sole proprietor and convert later",
    "Get an EIN from the IRS at irs.gov (free, about 10 minutes); you need it for the bank account and payroll",
    "Open a business checking account and a business debit/credit card; from day one nothing personal runs through them",
    "Register for state tax accounts: sales tax if [YOUR STATE] taxes services, withholding when you hire",
    "City / county business license or occupational tax certificate: [CITY / COUNTY]",
    "Trade license, certification or applicator license required for your industry (see the table below)",
    "General liability insurance, $1M per occurrence / $2M aggregate is the common ask ($400–$1,200 a year for a solo operator)",
    "Commercial auto policy; most personal auto policies exclude business use and will deny a claim",
    "Workers' compensation: required in most states as soon as you have an employee; ask about a ghost policy if a customer demands a certificate",
    "Bond (cleaning, some HOAs and property managers ask for it; $100–$300 a year)",
    "Service agreement / terms of service the customer signs, including rate review, cancellation and access terms",
    "Bookkeeping set up (app or spreadsheet), a folder for receipts, and a fixed owner pay amount",
    "Google Business Profile claimed and verified, with your service area, hours and 10 photos",
    "Business phone number (separate from personal) with texting, and a business email on your domain",
]
LICENSES = [
    ["Pool service", "Business license. CPO (Certified Pool Operator) is required for commercial pools in many states and worth having for residential. Repairs and equipment work above a dollar threshold need a contractor license in states such as FL, CA and AZ.", "[STATE] contractor board; health dept."],
    ["Landscaping", "Business license. Pesticide / fertilizer applicator license from the state dept. of agriculture if you apply anything, including weed-and-feed. Contractor license for irrigation or hardscape in some states.", "[STATE] dept. of agriculture; contractor board"],
    ["House cleaning", "Business license. No trade license in most states. Bonding and background checks are what customers and property managers ask about.", "[CITY] business licensing"],
    ["Pressure washing", "Business license. No trade license in most states, but stormwater rules restrict where wash water can drain; some cities require a permit for commercial work.", "[CITY / COUNTY] stormwater office"],
    ["Pest control", "State pest control operator / applicator license is required everywhere: exam, often supervised hours, and a licensed business registration. Categories differ for termite, lawn and structural pests.", "[STATE] dept. of agriculture / structural pest board"],
]
TOOLS = {
    "Pool service": ("$1,500–$3,500 plus vehicle", [["Telescopic poles (2), leaf rake, skimmer net", "$150–$250"], ["Wall brush, tile brush, vacuum head and hose", "$150–$300"], ["Test kit (FAS-DPD, e.g. Taylor K-2006) and reagents", "$90–$150"], ["Chemical containers, secondary containment, spill kit", "$100–$250"], ["Filter cleaning tools, o-ring lube, basic wrench set", "$100–$200"], ["Starting chemical stock (chlorine, acid, tabs, shock, stabilizer)", "$300–$600"], ["Portable pool vacuum (optional, saves time on debris)", "$600–$1,500"], ["Truck rack or bed organizer for poles and chemicals", "$150–$500"]]),
    "Landscaping": ("$5,000–$15,000 plus vehicle", [["Commercial mower (walk-behind $1,500–$4,000; zero-turn $3,500–$9,000)", "$1,500–$9,000"], ["String trimmer, stick edger, hedge trimmer (commercial grade)", "$800–$1,400"], ["Backpack blower", "$350–$600"], ["Trailer (5×10 or 6×12) with ramp and trimmer racks", "$1,500–$4,000"], ["Hand tools, rakes, shovels, tarps, gas cans", "$200–$400"], ["Safety: eye and ear protection, chaps, gloves, first aid", "$100–$250"], ["Spreader and sprayer if you'll treat lawns (license first)", "$150–$500"]]),
    "House cleaning": ("$600–$1,500 plus vehicle", [["Commercial vacuum (backpack or canister)", "$200–$500"], ["Mop system, buckets, caddies", "$100–$250"], ["Microfiber cloths and towels (color-coded by area), scrub pads", "$80–$200"], ["Cleaning products (all-purpose, glass, bathroom, degreaser, disinfectant)", "$100–$250"], ["Extension duster, step stool, small ladder", "$60–$150"], ["Uniform shirts, gloves, shoe covers", "$60–$150"]]),
    "Pressure washing": ("$3,000–$9,000 plus vehicle", [["Pressure washer, 4 GPM / 4,000 PSI belt-drive (the rental-grade unit will not keep up)", "$1,500–$3,500"], ["Surface cleaner (20 in) for flatwork", "$200–$600"], ["Hoses (200 ft), reels, wands, nozzle set, ball valve", "$300–$800"], ["Soft-wash pump and tank setup for siding and roofs", "$500–$2,000"], ["Chemicals: sodium hypochlorite, surfactant, degreaser", "$150–$400"], ["Water tank and buffer tank (optional)", "$300–$1,000"], ["Ladder, safety gear, respirator, drop cloths for plants", "$200–$500"], ["Trailer or truck bed skid", "$1,000–$3,500"]]),
    "Pest control": ("$1,500–$4,000 plus vehicle and licensing", [["Backpack sprayer and a B&G 1-gallon sprayer", "$350–$700"], ["Hand duster, bulb duster, granular spreader", "$100–$300"], ["Bait stations (rodent, ant) and starter baits", "$150–$400"], ["Starting chemical stock (general pest, termiticide if licensed)", "$400–$900"], ["PPE: respirator, gloves, goggles, coveralls", "$100–$250"], ["Flashlight, inspection mirror, moisture meter", "$80–$250"], ["Licensing, exams, study materials", "$300–$1,000"], ["Vehicle chemical lockbox and secondary containment", "$150–$400"]]),
}
SOFTWARE = [
    ["Scheduling, CRM and invoicing (field-service app)", "Customers, route, recurring jobs, invoices and payments in one place. Start on the lowest tier.", "$0–$60 / month"],
    ["Card and ACH payments", "Built into the field-service app or a processor. Autopay for recurring service from day one.", "2.6–3.5% per card charge"],
    ["Bookkeeping", "Bank feed, categories, owner pay, quarterly tax estimates. A spreadsheet is fine for 90 days.", "$0–$40 / month"],
    ["Business phone with texting", "A number for the trucks and customers that isn't your cell.", "$10–$30 / month"],
    ["Google Business Profile", "Your most important listing, free: photos, service area, hours, reviews.", "Free"],
    ["Website and domain email", "One page: services, area, reviews, quote form. Domain email looks like a real company.", "$10–$30 / month"],
    ["Review requests", "Usually built into the field-service app; otherwise a text with your link after visit 3.", "Included or $0–$20"],
    ["Route planning", "Built into most field-service apps; otherwise a maps app with stops in order.", "Included"],
]
FIRST10 = [
    ("Your warm list (days 1–7)", "Write down 25 people who own homes and know you: family, neighbors, coworkers, church, kids' teams. Text each one personally: \"I've started [BUSINESS NAME], doing [service] in [AREA]. If you or anyone you know needs it, I'd love the chance. Here's what I charge: [RATE].\" Expect 2–4 customers."),
    ("Google Business Profile (week 1)", "Verified, 10 real photos, services listed, and your first three reviews from people who have actually used you (the warm list). This is where the second ten come from."),
    ("Route-density canvassing (weeks 1–6)", "Every time you land a customer, hit the 100 nearest homes with a door hanger or flyer the same day; a truck they've seen next door is the best ad. Two more customers on the same street is worth more than five across town."),
    ("Neighborhood groups", "Post once in the local Facebook groups and Nextdoor with photos of your work, not a logo. Answer every \"anyone know a good...\" thread for your trade for 90 days."),
    ("Partners who see your customers first", "Realtors, property managers, pool builders / landscapers / home inspectors / cleaning-for-realtors. Offer a fast turnaround and a referral fee or reciprocal referrals. Two active partners is a customer a week."),
    ("Yard signs and truck lettering", "A $30 sign at every job for the week you're there, and a lettered truck. Both are permanent salespeople you pay once."),
    ("Follow up every quote in 24 hours", "Half of lost quotes were never followed up. Text the next day: \"Any questions on the quote? I have Thursday open.\" Then once more a week later."),
    ("Referral offer from customer one", "Give $[25], get $[25]. Say it at the end of the first visit and put it on the invoice footer."),
]
WEEKS = [
    (1, "Launch", "Entity, EIN, bank, insurance and license done. Google Business Profile live. Warm-list texts sent (25). Rate card set.", "3 customers"),
    (2, "First customers", "First visits done with first-visit reports and photos. Autopay set up for every customer. Door hangers on 100 homes around each new stop.", "5 customers total"),
    (3, "Reviews", "Ask your first three customers for a Google review. Post before/after photos in two local groups. Follow up every open quote.", "8 customers, 3 reviews"),
    (4, "Month-one review", "Count leads, quotes, closes and revenue. Check margin on every stop. Fix the one thing that wasted the most time this month.", "10 customers"),
    (5, "Partners", "Meet two potential referral partners (realtor, property manager, adjacent trade). Leave cards and a one-page offer.", "12 customers"),
    (6, "Systems", "Recurring jobs, invoices and route in the app, not your head. Written first-visit and per-visit checklists. Chemical / materials reorder point set.", "15 customers"),
    (7, "Density", "Look at the map. Canvass the two streets where you already have the most stops. Say no to the far-away one-off.", "17 customers"),
    (8, "Month-two review", "Revenue per hour by route day. Raise your quoted rate 5–10% for new customers if close rate is above 60%.", "20 customers, 10 reviews"),
    (9, "Upsells", "Offer one add-on to every existing customer (filter clean, bed cleanup, deep clean, roof wash, rodent stations). Quote it from the first-visit report.", "22 customers"),
    (10, "Cash", "Collect anything over 30 days. Confirm every customer is on autopay. Set aside tax money (25–30% of profit).", "24 customers"),
    (11, "Capacity", "Decide: hire a helper, buy the time-saving tool, or cap the route. Write the job ad or the equipment budget either way.", "26 customers"),
    (12, "Reputation", "Second review push: text every customer with the link. Reply to every review. Update photos on your profile.", "28 customers, 20 reviews"),
    (13, "90-day review", "Compare the KPI page to your goals. Set the next 90-day targets. Book your annual rate review date on the calendar.", "30 customers"),
]
BUDGET_ROWS = [  # category, line item, presets per INDUSTRIES order
    ("Legal & admin", "LLC formation / state filing", [150, 150, 150, 150, 150]),
    ("Legal & admin", "EIN, DBA, city business license", [100, 100, 100, 100, 100]),
    ("Legal & admin", "Trade license, exams, certifications", [400, 250, 0, 0, 900]),
    ("Legal & admin", "Service agreement and legal documents", [100, 100, 100, 100, 100]),
    ("Insurance", "General liability (first year)", [700, 900, 500, 900, 900]),
    ("Insurance", "Commercial auto (first year, over personal)", [800, 1000, 600, 1000, 900]),
    ("Insurance", "Bond (if required)", [0, 0, 150, 0, 0]),
    ("Vehicle", "Truck / van (down payment or used purchase)", [5000, 5000, 2000, 5000, 4000]),
    ("Vehicle", "Trailer, racks, bed storage", [500, 2500, 0, 2000, 300]),
    ("Vehicle", "Vehicle lettering or magnets", [400, 400, 300, 400, 400]),
    ("Equipment & tools", "Primary equipment", [900, 6000, 500, 3500, 700]),
    ("Equipment & tools", "Secondary equipment and hand tools", [400, 1200, 200, 1200, 400]),
    ("Equipment & tools", "Safety gear, PPE, uniforms", [200, 300, 200, 300, 350]),
    ("Equipment & tools", "Starting chemical / materials stock", [450, 300, 200, 300, 600]),
    ("Software", "Scheduling / CRM / invoicing (3 months)", [150, 150, 150, 150, 150]),
    ("Software", "Bookkeeping app (3 months)", [90, 90, 90, 90, 90]),
    ("Software", "Business phone line (3 months)", [60, 60, 60, 60, 60]),
    ("Software", "Website, domain, email (first year)", [250, 250, 250, 250, 250]),
    ("Marketing", "Google Business Profile photos", [100, 100, 100, 100, 100]),
    ("Marketing", "Door hangers, flyers, yard signs", [300, 300, 250, 300, 300]),
    ("Marketing", "Business cards and review cards", [80, 80, 80, 80, 80]),
    ("Marketing", "Initial ads budget (first 60 days)", [400, 400, 300, 500, 400]),
    ("Working capital", "Fuel (first 60 days)", [500, 700, 300, 500, 500]),
    ("Working capital", "Training and courses", [150, 150, 100, 200, 400]),
    ("Working capital", "Cash reserve for the slow first months", [2000, 2000, 2000, 2000, 2000]),
]
KPIS = [
    ["Leads per week", "Every inbound call, text, form or referral", "10+ by week 8", "Count them in the CRM; no lead, no quote"],
    ["Quotes per week", "Priced proposals sent", "5+", "Same-day quotes close more"],
    ["Close rate", "Closes ÷ quotes", "40–70%", "Above 70%: raise prices. Below 30%: fix the follow-up or the pitch"],
    ["New customers per week", "Signed recurring accounts or booked jobs", "2–3", "The 90-day plan assumes ~2.3 a week"],
    ["Active recurring customers", "Accounts on the route this week", "30 by day 90", "The number that makes the business sellable"],
    ["Revenue per hour (with drive)", "Weekly revenue ÷ hours in the truck", "See your rate card", "Pools $65–90, lawns $60–80, cleaning $50–70 per person-hour, PW $100–150"],
    ["Average ticket", "Revenue ÷ visits (or ÷ jobs)", "Your minimum or higher", "Trending down means you're taking small jobs"],
    ["Churn", "Customers lost ÷ customers at start of month", "Under 3% a month", "Ask every lost customer why; the answer is usually access, communication or a missed visit"],
    ["Accounts receivable over 30 days", "Unpaid invoices older than 30 days", "$0 (autopay)", "If this isn't zero, autopay isn't mandatory yet"],
    ["Google reviews", "Total count and rating", "20 by day 90, 4.8+", "Ask at visit 3, then every quarter"],
]

# ------------------------------------------------------------------ PDF --
P_CK = ParagraphStyle("ck9", parent=P_CHECK, fontSize=9.5, leading=12.5, spaceAfter=2)
P_S8 = ParagraphStyle("s8", parent=P_SMALL, fontSize=8.5, leading=11)
P_HW = ParagraphStyle("hw", parent=P_S8, fontName="Helvetica-Bold", textColor=colors.white)
P_B9 = ParagraphStyle("b9", parent=P_BODY, fontSize=9.5, leading=13, spaceAfter=4)

def tbl(headers, rows, widths, fs=8.5, pad=2.5, wrap=False):
    if wrap:
        rows = [[c if not isinstance(c, str) else Paragraph(c, P_S8) for c in r] for r in rows]; headers = [Paragraph(h, P_HW) for h in headers]
    t = pdf_table(headers, rows, [w * inch for w in widths], font_size=fs)
    t.setStyle(TableStyle([("TOPPADDING", (0, 0), (-1, -1), pad), ("BOTTOMPADDING", (0, 0), (-1, -1), pad)]))
    return t

def build_planner_pdf():
    pdf = OUT / "Startup-Checklist-and-90-Day-Planner.pdf"
    doc = pdf_doc(pdf, "Startup Checklist & 90-Day Launch Planner")
    s = [Paragraph("Home-Service Business Startup Checklist &amp; 90-Day Launch Planner", P_TITLE),
         Paragraph("Pool service · landscaping · house cleaning · pressure washing · pest control. Written by an operator: the order of steps matters more than any one step.", P_SUB),
         Paragraph("How to use this", P_H1),
         Paragraph("Work the four phases in order. <b>Set up</b> (the two to four weeks before you take money), <b>launch</b> (weeks 1–4: first ten customers), <b>systems</b> (weeks 5–8: get it out of your head), <b>grow</b> (weeks 9–13: density, upsells, capacity). The workbook that comes with this planner holds the budget, the weekly tracker and the break-even math; the Notion pack holds the same checklists as to-dos. Placeholders in [BRACKETS] are yours to fill in.", P_B9),
         Paragraph("Phase 1: Legal and admin setup", P_H1),
         Paragraph("Do these before the first paid visit. Most take an hour; the insurance and license take a week or two, so start them first.", P_B9)]
    s += [Paragraph("☐&nbsp;&nbsp;" + i, P_CK) for i in LEGAL]
    s += [PageBreak(),
          Paragraph("Licenses and certifications by industry", P_H1),
          Paragraph("Rules vary by state and city. Use the right column to write down who you called and what they said.", P_SMALL),
          tbl(["Industry", "What is usually required", "Who to ask"], LICENSES, [1.1, 3.9, 1.5], wrap=True),
          Paragraph("Pricing setup", P_H1),
          Paragraph("Set prices before you talk to the first customer, and set them from your costs, not from the cheapest competitor. The full formula and worked examples are in the free Pricing Cheat Sheet; here is the short version.", P_B9),
          tbl(["Step", "How"], [
              ["1. Fully loaded labor per hour", "Wage × 1.25 (taxes, workers comp, downtime). If it's you, use what you'd pay a replacement, never $0."],
              ["2. Overhead per stop or job", "Monthly overhead (truck, insurance, software, phone, licenses) ÷ stops or jobs per month."],
              ["3. Materials per visit", "Chemicals, equipment fuel, consumables, disposal."],
              ["4. Cost per visit", "Labor (minutes on site + drive) + overhead + materials."],
              ["5. Price", "Cost ÷ (1 − target margin). Recurring 30–40%; project work 40–55% because quoting time is unpaid."],
              ["6. Minimums", "A trip minimum for one-off work and a minimum monthly rate for recurring. Small jobs without a minimum lose money."],
          ], [1.9, 4.6], wrap=True),
          Paragraph("Your starting rate card", P_H2),
          tbl(["Service", "Unit", "Your cost", "Target margin", "Price", "Minimum"], [["", "", "", "", "", ""] for _ in range(4)], [2.0, 0.9, 0.9, 0.9, 0.9, 0.9], pad=4),
          Paragraph("Rules that save new operators: publish a starting-from price; charge a flat monthly rate for recurring work (a month has 4.33 weeks, not 4); quote add-ons from the first-visit report; review rates once a year on a fixed date written into the service agreement.", P_B9),
          PageBreak(),
          Paragraph("Tools and truck starter list", P_H1),
          Paragraph("Ranges are 2026 US retail for new or good used commercial gear. Buy the primary tool new and everything else used. The vehicle is the biggest line: an existing truck plus a $1,500 trailer beats a $40,000 payment in year one.", P_B9)]
    for ind, (total, rows) in TOOLS.items():
        s.append(KeepTogether([Paragraph(f"{ind} <font color='#6B7280'>(typical total: {total})</font>", P_H2), tbl(["Item", "Budget range"], rows, [5.1, 1.4])]))
    s += [Paragraph("Software stack (keep it small)", P_H1),
          Paragraph("Generic categories, because the right app changes every year. Rule: one app for scheduling, invoicing and payments; one for books; one phone number. Add nothing else until 20 customers.", P_B9),
          tbl(["Category", "What it does for you", "Starting cost"], SOFTWARE, [1.8, 3.5, 1.2], wrap=True),
          PageBreak(),
          Paragraph("Phase 2: The first ten customers", P_H1),
          Paragraph("Ten recurring customers in 30 days is the goal. The math behind it: 10 customers ≈ 20 quotes ≈ 40 conversations ≈ 150 people who hear about you. Every tactic below is a way to get to 150.", P_BODY)]
    for h, t in FIRST10:
        s.append(Paragraph(f"<b>{h}.</b> {t}", P_BODY))
    s += [PageBreak(), Paragraph("Phases 2–4: 90-day week-by-week planner", P_H1),
          Paragraph("Goals assume a solo operator starting from zero with a target of 30 recurring customers by day 90. Scale the numbers to your market; keep the order. Fill in the four tracker columns every Friday.", P_B9),
          tbl(["Wk", "Focus", "Goals and key tasks", "Target", "Leads", "Quotes", "Closes", "Revenue"],
              [[str(w), f, t, g, "", "", "", ""] for w, f, t, g in WEEKS],
              [0.35, 0.85, 2.75, 0.9, 0.4, 0.45, 0.45, 0.55], wrap=True),
          Paragraph("Weekly review, every Friday, 15 minutes: What did I quote? What closed? What's the revenue per hour by day? What's the one thing I'll change next week?", P_B9),
          PageBreak(), Paragraph("Startup budget worksheet", P_H1),
          Paragraph("Write your estimate before you spend, then the actual. The workbook version pulls a preset for your industry; these are the same line items.", P_B9)]
    cur = None; brows = []
    for cat, item, _p in BUDGET_ROWS:
        brows.append([cat if cat != cur else "", item, "", "", ""]); cur = cat
    brows.append(["", "Total", "", "", ""])
    s += [tbl(["Category", "Line item", "Estimate", "Actual", "Notes"], brows, [1.2, 2.7, 0.8, 0.8, 1.0], pad=4),
          Paragraph("Typical all-in totals excluding the vehicle: cleaning $3,000–$6,000; pool service $5,000–$9,000; pest control $6,000–$10,000; pressure washing $8,000–$14,000; landscaping $10,000–$22,000. Working capital (the cash reserve line) is the item most people skip and most people regret.", P_SMALL),
          PageBreak(), Paragraph("KPI page: the ten numbers that tell you the truth", P_H1),
          Paragraph("Track weekly in the tracker, review monthly. Targets are for a solo operator in the first 90 days.", P_B9),
          tbl(["KPI", "How to measure", "90-day target", "What it tells you"], KPIS, [1.3, 1.7, 1.0, 2.5], wrap=True),
          Paragraph("Month-end questions", P_H2)]
    s += [Paragraph("☐&nbsp;&nbsp;" + i, P_CK) for i in ["Which route day makes the most per hour, and why?", "Which customer took the most unpaid time this month (calls, re-dos, access problems)? Fix or price it.", "Did every customer get an invoice or autopay charge on time?", "What did I say no to? What should I have said no to?", "Is the next 30-day customer target written down, with the tactic that will hit it?"]]
    build_pdf(doc, s); print("   Startup-Checklist-and-90-Day-Planner.pdf")
    import pymupdf
    print("   pages:", len(pymupdf.open(str(pdf))))

# ------------------------------------------------------------------ XLSX --
def build_workbook():
    wb = Workbook()
    start_here_sheet(wb, "Startup Budget & 90-Day Tracker", [
        "Startup Budget tab: pick your industry from the dropdown in the blue cell. The Preset column fills in typical 2026 costs for that industry. Type your own number in Your estimate to override a preset, then record Actuals as you spend.",
        "Weekly Tracker tab: enter your launch date and 90-day customer goal, then fill in leads, quotes, closes and revenue every Friday. Close rate, cumulative totals and on-track flags calculate for you.",
        "Break-even tab: list your monthly fixed costs, average ticket and gross margin. It tells you how many visits, customers and visits per day you need before the business pays you.",
        "The Presets tab holds the industry cost table. Edit it if your market is different; the budget pulls from it with INDEX/MATCH.",
    ], tips=[
        "Presets are ballpark US figures for a solo operator. They are a starting point for your estimate, not a quote.",
        "Weeks 1–3 on the tracker have example numbers so you can see the formulas work. Overwrite them.",
        "Owner pay belongs in fixed costs on the Break-even tab. A business that can't pay you isn't at break-even.",
    ])
    # Presets
    pr = wb.create_sheet("Presets")
    title_block(pr, "Presets: typical startup costs by industry", "Edit freely; the Startup Budget tab looks these up by line item and industry.", 6)
    header_row(pr, 4, ["Line item"] + INDUSTRIES)
    for i, (cat, item, vals) in enumerate(BUDGET_ROWS):
        r = 5 + i; label(pr, f"A{r}", item)
        for j, v in enumerate(vals): input_cell(pr, f"{get_column_letter(2 + j)}{r}", v, MONEY0)
    pr_last = 4 + len(BUDGET_ROWS)
    label(pr, f"A{pr_last + 1}", "Total", bold=True)
    for j in range(len(INDUSTRIES)):
        col = get_column_letter(2 + j); calc_cell(pr, f"{col}{pr_last + 1}", f"=SUM({col}5:{col}{pr_last})", MONEY0, bold=True)
    set_widths(pr, {"A": 42, "B": 14, "C": 14, "D": 16, "E": 16, "F": 14})

    # Startup Budget
    sb = wb.create_sheet("Startup Budget", 1)
    title_block(sb, "Startup Budget: estimate vs. actual", "Pick your industry, review the presets, write your own estimates, record actuals.", 8)
    label(sb, "A4", "Your industry", bold=True); input_cell(sb, "B4", INDUSTRIES[0]); dropdown(sb, "B4", INDUSTRIES)
    note(sb, "C4", "Dropdown. Changes the Preset column.")
    legend(sb, 5)
    first = 8; last = first + len(BUDGET_ROWS) - 1
    header_row(sb, 7, ["Category", "Line item", "Preset (your industry)", "Your estimate", "Working estimate", "Actual", "Variance (actual − est.)", "Notes"])
    for i, (cat, item, _v) in enumerate(BUDGET_ROWS):
        r = first + i
        label(sb, f"A{r}", cat); label(sb, f"B{r}", item)
        calc_cell(sb, f"C{r}", f'=IFERROR(INDEX(Presets!$B$5:$F${pr_last},MATCH($B{r},Presets!$A$5:$A${pr_last},0),MATCH($B$4,Presets!$B$4:$F$4,0)),0)', MONEY0)
        input_cell(sb, f"D{r}", None, MONEY0)
        calc_cell(sb, f"E{r}", f'=IF(D{r}="",C{r},D{r})', MONEY0)
        input_cell(sb, f"F{r}", None, MONEY0)
        calc_cell(sb, f"G{r}", f'=IF(F{r}="","",F{r}-E{r})', MONEY0)
        input_cell(sb, f"H{r}", None)
    # example overrides / actuals so the sheet shows life
    sb[f"D{first}"] = 125; sb[f"F{first}"] = 125; sb[f"H{first}"] = "Filed online"
    sb[f"F{first + 2}"] = 350; sb[f"H{first + 2}"] = "Example actual; overwrite"
    t = last + 1
    label(sb, f"B{t}", "Total", bold=True)
    for col in "CDEFG":
        calc_cell(sb, f"{col}{t}", f"=SUM({col}{first}:{col}{last})", MONEY0, bold=True)
    sb[f"G{t}"] = f'=IF(COUNT(F{first}:F{last})=0,"",SUM(F{first}:F{last})-SUMIF(F{first}:F{last},"<>",E{first}:E{last}))'
    note(sb, f"H{t}", "Variance total compares actuals only against the estimates of lines that have an actual.")
    r0 = t + 3
    label(sb, f"A{r0}", "By category", bold=True)
    header_row(sb, r0 + 1, ["Category", "Working estimate", "Actual", "Share of estimate"])
    cats = []
    for cat, _i, _v in BUDGET_ROWS:
        if cat not in cats: cats.append(cat)
    for k, cat in enumerate(cats):
        r = r0 + 2 + k
        label(sb, f"A{r}", cat)
        calc_cell(sb, f"B{r}", f'=SUMIF($A${first}:$A${last},A{r},$E${first}:$E${last})', MONEY0)
        calc_cell(sb, f"C{r}", f'=SUMIF($A${first}:$A${last},A{r},$F${first}:$F${last})', MONEY0)
        calc_cell(sb, f"D{r}", f'=IF($E${t}=0,"",B{r}/$E${t})', PCT)
    rr = r0 + 2 + len(cats)
    label(sb, f"A{rr}", "Total", bold=True); calc_cell(sb, f"B{rr}", f"=SUM(B{r0+2}:B{rr-1})", MONEY0, bold=True); calc_cell(sb, f"C{rr}", f"=SUM(C{r0+2}:C{rr-1})", MONEY0, bold=True)
    note(sb, f"A{rr + 2}", "Vehicle is the swing item. Presets assume a down payment or a used purchase, not a new truck.")
    sb.freeze_panes = "A8"
    set_widths(sb, {"A": 18, "B": 42, "C": 18, "D": 14, "E": 16, "F": 12, "G": 18, "H": 28})

    # Weekly Tracker
    wt = wb.create_sheet("Weekly Tracker", 2)
    title_block(wt, "Weekly Tracker: 13 weeks", "Fill in the blue cells every Friday. Everything else calculates.", 12)
    label(wt, "A4", "Launch date (Monday of week 1)"); input_cell(wt, "C4", datetime.date(2026, 3, 2), "yyyy-mm-dd")
    label(wt, "A5", "90-day goal: recurring customers"); input_cell(wt, "C5", 30, "0")
    label(wt, "A6", "90-day goal: monthly recurring revenue"); input_cell(wt, "C6", 4500, MONEY0)
    legend(wt, 8)
    header_row(wt, 10, ["Week", "Week of", "Focus / goal for the week", "Leads", "Quotes", "Closes (new customers)", "Revenue collected", "Close rate", "Customers so far", "Revenue so far", "Target customers by now", "On track?"])
    wt.row_dimensions[10].height = 44
    example = {1: (14, 6, 3, 240), 2: (9, 5, 2, 610), 3: (11, 6, 3, 1180)}
    f0, f1 = 11, 23
    for i, (w, focus, tasks, goal) in enumerate(WEEKS):
        r = f0 + i
        c = wt[f"A{r}"]; c.value = w; c.font = F_BOLD; c.alignment = CENTER; c.border = BORDER
        calc_cell(wt, f"B{r}", f"=$C$4+7*(A{r}-1)", "mmm d")
        input_cell(wt, f"C{r}", f"{focus}: {goal}")
        ex = example.get(w, (None, None, None, None))
        input_cell(wt, f"D{r}", ex[0], "0"); input_cell(wt, f"E{r}", ex[1], "0"); input_cell(wt, f"F{r}", ex[2], "0"); input_cell(wt, f"G{r}", ex[3], MONEY0)
        calc_cell(wt, f"H{r}", f'=IF(E{r}>0,F{r}/E{r},"")', PCT)
        calc_cell(wt, f"I{r}", f"=SUM($F${f0}:F{r})", "0")
        calc_cell(wt, f"J{r}", f"=SUM($G${f0}:G{r})", MONEY0)
        calc_cell(wt, f"K{r}", f"=ROUND($C$5*A{r}/13,0)", "0")
        calc_cell(wt, f"L{r}", f'=IF(COUNT(D{r}:G{r})=0,"",IF(I{r}>=K{r},"Yes","Behind"))')
    tr = f1 + 1
    label(wt, f"C{tr}", "Totals / overall", bold=True)
    for col in "DEFG": calc_cell(wt, f"{col}{tr}", f"=SUM({col}{f0}:{col}{f1})", MONEY0 if col == "G" else "0", bold=True)
    calc_cell(wt, f"H{tr}", f'=IF(E{tr}>0,F{tr}/E{tr},"")', PCT, bold=True)
    label(wt, f"A{tr + 2}", "Progress to goal", bold=True)
    label(wt, f"A{tr + 3}", "Customers so far vs. 90-day goal"); calc_cell(wt, f"C{tr + 3}", f'=IF($C$5=0,"",I{f1}/$C$5)', PCT)
    label(wt, f"A{tr + 4}", "Weeks with numbers entered"); calc_cell(wt, f"C{tr + 4}", f'=COUNT(F{f0}:F{f1})', "0")
    label(wt, f"A{tr + 5}", "Average new customers per week so far"); calc_cell(wt, f"C{tr + 5}", f'=IF(C{tr+4}=0,"",F{tr}/C{tr+4})', NUM1)
    label(wt, f"A{tr + 6}", "Needed per remaining week to hit the goal"); calc_cell(wt, f"C{tr + 6}", f'=IF(13-C{tr+4}<=0,"",MAX(0,($C$5-F{tr})/(13-C{tr+4})))', NUM1)
    wt.conditional_formatting.add(f"L{f0}:L{f1}", CellIsRule(operator="equal", formula=['"Behind"'], fill=PatternFill("solid", fgColor="FDE2E1"), font=Font(color="9F1239", bold=True)))
    wt.conditional_formatting.add(f"L{f0}:L{f1}", CellIsRule(operator="equal", formula=['"Yes"'], font=Font(color="166534", bold=True)))
    wt.freeze_panes = "D11"
    set_widths(wt, {"A": 7, "B": 10, "C": 46, "D": 8, "E": 8, "F": 12, "G": 12, "H": 10, "I": 11, "J": 12, "K": 12, "L": 10})

    # Break-even
    be = wb.create_sheet("Break-even", 3)
    title_block(be, "Break-even: how many visits and customers you need", "Monthly fixed costs ÷ gross profit per visit = visits per month before the business pays you.", 6)
    label(be, "A4", "Monthly fixed costs", bold=True)
    fixed = [("Owner pay (what you need to take home)", 3000), ("Truck payment / lease", 450), ("Insurance (GL + auto, monthly)", 150), ("Software (CRM, books, phone)", 80), ("Fuel (base amount regardless of jobs)", 300), ("Marketing", 200), ("Licenses, subscriptions, other", 100)]
    for i, (t, v) in enumerate(fixed):
        r = 5 + i; label(be, f"A{r}", t); input_cell(be, f"B{r}", v, MONEY0)
    fl = 4 + len(fixed)
    label(be, f"A{fl + 1}", "Total monthly fixed costs", bold=True); calc_cell(be, f"B{fl + 1}", f"=SUM(B5:B{fl})", MONEY0, bold=True)
    r = fl + 3
    label(be, f"A{r}", "Per-visit economics", bold=True)
    label(be, f"A{r+1}", "Average ticket per visit (or per job)"); input_cell(be, f"B{r+1}", 45, MONEY, "Pool weekly visit $35–$70; mowing $45–$85; cleaning $120–$250; pressure washing job $250–$500; pest quarterly $120–$225.")
    label(be, f"A{r+2}", "Gross margin per visit (after materials and any helper labor)"); input_cell(be, f"B{r+2}", 0.80, PCT, "If you do the work yourself, gross margin is 1 − materials share; your own pay is already in fixed costs above.")
    label(be, f"A{r+3}", "Visits per customer per month"); input_cell(be, f"B{r+3}", 4.33, "0.00", "Weekly 4.33, every other week 2.17, monthly 1, one-off jobs 1.")
    label(be, f"A{r+4}", "Working days per month"); input_cell(be, f"B{r+4}", 22, "0")
    label(be, f"A{r+6}", "Results", bold=True)
    label(be, f"A{r+7}", "Gross profit per visit"); calc_cell(be, f"B{r+7}", f"=B{r+1}*B{r+2}", MONEY)
    label(be, f"A{r+8}", "Visits needed per month to break even"); calc_cell(be, f"B{r+8}", f'=IF(B{r+7}<=0,"",CEILING(B{fl+1}/B{r+7},1))', "0", bold=True)
    label(be, f"A{r+9}", "Recurring customers needed"); calc_cell(be, f"B{r+9}", f'=IF(OR(B{r+8}="",B{r+3}<=0),"",CEILING(B{r+8}/B{r+3},1))', "0", bold=True)
    label(be, f"A{r+10}", "Visits per working day needed"); calc_cell(be, f"B{r+10}", f'=IF(B{r+8}="","",B{r+8}/B{r+4})', NUM1)
    label(be, f"A{r+11}", "Monthly revenue at break-even"); calc_cell(be, f"B{r+11}", f'=IF(B{r+8}="","",B{r+8}*B{r+1})', MONEY0)
    label(be, f"A{r+13}", "What if: customers on the route"); input_cell(be, f"B{r+13}", 30, "0")
    label(be, f"A{r+14}", "Monthly revenue at that count"); calc_cell(be, f"B{r+14}", f"=B{r+13}*B{r+3}*B{r+1}", MONEY0)
    label(be, f"A{r+15}", "Monthly profit after fixed costs (on top of owner pay)"); calc_cell(be, f"B{r+15}", f"=B{r+13}*B{r+3}*B{r+7}-B{fl+1}", MONEY0, bold=True)
    label(be, f"A{r+16}", "Hours in the truck per week at that count (assumes 45 min per visit incl. drive)"); calc_cell(be, f"B{r+16}", f"=B{r+13}*B{r+3}*0.75/4.33", NUM1)
    note(be, f"A{r+18}", "If visits per working day is above 12 for pools, 8 for lawns, 3 for cleaning, 2 for pressure washing or 10 for pest, the ticket is too low for one person to reach break-even. Raise the price, not the hours.")
    set_widths(be, {"A": 70, "B": 16, "C": 40})

    path = OUT / "Startup-Budget-and-90-Day-Tracker.xlsx"; wb.save(path); print("   Startup-Budget-and-90-Day-Tracker.xlsx")

# ------------------------------------------------------------------ NOTION ZIP --
TASKS = [  # name, phase, week, owner, notes
    ("Choose business name and check state registry, domain, social handles", "Setup", 0, "Owner", "Say it out loud on the phone; if you have to spell it, pick another"),
    ("File LLC (or decide on sole prop) with the Secretary of State", "Setup", 0, "Owner", "Registered agent can be you"),
    ("Get EIN from irs.gov", "Setup", 0, "Owner", "Free, 10 minutes"),
    ("Open business checking account and card", "Setup", 0, "Owner", "Bring EIN letter and LLC docs"),
    ("Register state tax accounts (sales tax on services if applicable)", "Setup", 0, "Owner", "Check your state's rules"),
    ("Apply for city / county business license", "Setup", 0, "Owner", ""),
    ("Apply for trade license / certification (CPO, applicator, contractor)", "Setup", 0, "Owner", "Pest control: required before any paid work"),
    ("Get general liability insurance quotes (3) and bind one", "Setup", 0, "Owner", "$1M / $2M"),
    ("Add commercial auto coverage", "Setup", 0, "Owner", "Personal policies exclude business use"),
    ("Write service agreement with rate-review, cancellation and access terms", "Setup", 0, "Owner", ""),
    ("Set up bookkeeping app and receipts folder", "Setup", 0, "Owner", ""),
    ("Get business phone number with texting", "Setup", 0, "Owner", ""),
    ("Buy domain and set up business email", "Setup", 0, "Owner", ""),
    ("Build rate card from cost formula; set minimums", "Setup", 0, "Owner", "Use the pricing cheat sheet"),
    ("Buy primary equipment (new) and secondary tools (used)", "Setup", 0, "Owner", "Budget tab"),
    ("Set up truck: racks, storage, chemical containment, lettering or magnets", "Setup", 0, "Owner", ""),
    ("Order starting chemical / materials stock", "Setup", 0, "Owner", ""),
    ("Set up field-service app: services, prices, recurring job templates, autopay", "Setup", 0, "Owner", ""),
    ("Claim and verify Google Business Profile; add 10 photos and services", "Setup", 0, "Owner", ""),
    ("Order business cards, review cards, door hangers, 5 yard signs", "Setup", 0, "Owner", ""),
    ("Write the warm-list text and list 25 people", "Launch", 1, "Owner", ""),
    ("Send warm-list texts (25) and log replies as leads", "Launch", 1, "Owner", "Expect 2–4 customers"),
    ("Post launch in 2 local Facebook groups and Nextdoor with real photos", "Launch", 1, "Owner", ""),
    ("Quote every lead within 24 hours", "Launch", 1, "Owner", "Same-day quotes close more"),
    ("Do first visits with first-visit report and photos", "Launch", 2, "Owner", ""),
    ("Put every new customer on autopay before the second visit", "Launch", 2, "Owner", ""),
    ("Door hangers on 100 homes around each new customer", "Launch", 2, "Owner", "Route density"),
    ("Put a yard sign at every job for a week", "Launch", 2, "Owner", ""),
    ("Ask first 3 customers for a Google review (text the link)", "Launch", 3, "Owner", ""),
    ("Follow up every open quote (day 1 and day 7)", "Launch", 3, "Owner", ""),
    ("Post before/after photos weekly", "Launch", 3, "Owner", ""),
    ("Month-one review: leads, quotes, closes, revenue, margin per stop", "Launch", 4, "Owner", "Use the KPI page"),
    ("Fix the one thing that wasted the most time this month", "Launch", 4, "Owner", ""),
    ("Set month-two customer target and the tactic to hit it", "Launch", 4, "Owner", ""),
    ("List 10 potential referral partners (realtors, property managers, adjacent trades)", "Systems", 5, "Owner", ""),
    ("Meet 2 referral partners; leave cards and a one-page offer", "Systems", 5, "Owner", ""),
    ("Set up referral program: give $25 / get $25 on invoice footer", "Systems", 5, "Owner", ""),
    ("Move every recurring job, invoice and route into the app", "Systems", 6, "Owner", "Nothing lives in your head"),
    ("Write per-visit checklist and first-visit checklist", "Systems", 6, "Owner", ""),
    ("Set reorder points for chemicals / materials", "Systems", 6, "Owner", ""),
    ("Set up automatic review request after visit 3", "Systems", 6, "Owner", ""),
    ("Map all stops; canvass the two densest streets", "Systems", 7, "Owner", ""),
    ("Decline or reprice one-offs outside the service area", "Systems", 7, "Owner", ""),
    ("Set a service area boundary and publish it", "Systems", 7, "Owner", ""),
    ("Month-two review: revenue per hour by route day", "Systems", 8, "Owner", ""),
    ("Raise quoted rate 5–10% for new customers if close rate > 60%", "Systems", 8, "Owner", ""),
    ("Reply to every review; update profile photos", "Systems", 8, "Owner", ""),
    ("Offer one add-on to every existing customer from first-visit reports", "Grow", 9, "Owner", "Filter clean, bed cleanup, deep clean, roof wash, rodent stations"),
    ("Create add-on price list", "Grow", 9, "Owner", ""),
    ("Collect every invoice over 30 days; make autopay mandatory", "Grow", 10, "Owner", ""),
    ("Open a tax savings account; move 25–30% of profit monthly", "Grow", 10, "Owner", ""),
    ("Review insurance certificates and license renewals", "Grow", 10, "Owner", ""),
    ("Decide: hire a helper, buy the time-saving tool, or cap the route", "Grow", 11, "Owner", ""),
    ("Write the helper job ad or the equipment budget", "Grow", 11, "Owner", ""),
    ("Check workers comp requirements before first hire", "Grow", 11, "Owner", ""),
    ("Second review push: text every customer the review link", "Grow", 12, "Owner", "Target 20 reviews"),
    ("Ask top 5 customers for a referral by name", "Grow", 12, "Owner", ""),
    ("90-day review against KPI targets", "Grow", 13, "Owner", ""),
    ("Set next 90-day targets and tactics", "Grow", 13, "Owner", ""),
    ("Put annual rate-review date on the calendar and in the agreement", "Grow", 13, "Owner", ""),
]
VENDORS = [
    ("Secretary of State (LLC filing)", "Legal", "", "", "", "Annual report due date: ____"),
    ("IRS (EIN)", "Legal", "", "", "", "Keep the CP 575 letter"),
    ("City / county business license", "Legal", "", "", "", "Renews yearly"),
    ("State trade / applicator license", "Legal", "", "", "", "Continuing education hours: ____"),
    ("General liability insurer", "Insurance", "", "", "", "Certificate of insurance on file"),
    ("Commercial auto insurer", "Insurance", "", "", "", ""),
    ("Business bank", "Finance", "", "", "", ""),
    ("Payment processor", "Finance", "", "", "", "Rate: ____% + ____"),
    ("Bookkeeping app", "Software", "", "", "", ""),
    ("Field-service / CRM app", "Software", "", "", "", ""),
    ("Business phone provider", "Software", "", "", "", ""),
    ("Domain / email / website host", "Software", "", "", "", "Renewal date: ____"),
    ("Chemical / materials supplier", "Supplies", "", "", "", "Account number: ____"),
    ("Equipment dealer / repair shop", "Supplies", "", "", "", ""),
    ("Print shop (cards, hangers, signs)", "Marketing", "", "", "", ""),
    ("Uniform / lettering vendor", "Marketing", "", "", "", ""),
]

def md_checklist():
    lines = ["# Startup Checklist", "", "Work the phases in order. Check items off as you go; each phase links to the Tasks database for dates and owners.", "", "## Phase 1: Legal and admin setup (before the first paid visit)", ""]
    lines += [f"- [ ] {t}" for t in LEGAL]
    lines += ["", "### Licenses and certifications by industry", ""]
    lines += [f"- **{a}:** {b} *Who to ask: {c}*" for a, b, c in LICENSES]
    lines += ["", "## Phase 1: Pricing setup", "", "- [ ] Fully loaded labor cost per hour (wage × 1.25; never $0 for yourself)", "- [ ] Overhead per stop or job (monthly overhead ÷ stops)", "- [ ] Materials per visit", "- [ ] Price = cost ÷ (1 − target margin); 30–40% recurring, 40–55% project work", "- [ ] Minimum charge for one-off work and a minimum monthly rate", "- [ ] Rate card written and in the field-service app", "- [ ] Annual rate-review date in the service agreement", ""]
    lines += ["## Phase 1: Tools and truck", ""]
    for ind, (total, rows) in TOOLS.items():
        lines += [f"### {ind} (typical total: {total})", ""] + [f"- [ ] {a} ({b})" for a, b in rows] + [""]
    lines += ["## Phase 1: Software stack", ""] + [f"- [ ] {a}: {b} ({c})" for a, b, c in SOFTWARE] + [""]
    lines += ["## Phase 2: First ten customers", ""] + [f"- [ ] **{h}.** {t}" for h, t in FIRST10] + [""]
    lines += ["## KPIs to track weekly", ""] + [f"- [ ] {a} ({b}); target {c}" for a, b, c, _d in KPIS] + [""]
    return "\n".join(lines)

def md_plan():
    lines = ["# 90-Day Plan", "", "Solo operator, starting from zero, target 30 recurring customers by day 90. Scale the numbers to your market; keep the order.", ""]
    for w, focus, tasks, goal in WEEKS:
        lines += [f"## Week {w}: {focus}", "", f"**Goal:** {goal}", ""] + [f"- [ ] {t.strip()}" for t in tasks.split(". ") if t.strip()] + [""]
    lines += ["## Weekly review (every Friday, 15 minutes)", "", "- [ ] What did I quote?", "- [ ] What closed?", "- [ ] Revenue per hour by route day?", "- [ ] One thing I'll change next week?", ""]
    return "\n".join(lines)

README = f"""# READ ME FIRST: importing this planner into Notion

This pack is three Markdown pages and three CSV databases. Import takes about five minutes.

## 1. Create a home page
In Notion, add a new page called "{BRAND} Startup Planner" (or whatever you like). Everything below goes inside it.

## 2. Import the Markdown pages
1. Open the home page → click the `...` menu (top right) → **Import** → **Text & Markdown**.
2. Select `Startup-Checklist.md`. Repeat for `90-Day-Plan.md`.
3. Every `- [ ]` line becomes a Notion to-do block you can check off.

## 3. Import the CSV databases
1. Same menu → **Import** → **CSV**.
2. Select `Tasks.csv`. Notion creates a table database with one row per task (60 tasks across Setup, Launch, Systems, Grow).
3. Repeat for `Vendors-and-Accounts.csv` and `Weekly-Numbers.csv`.
4. Optional but worth it: in the Tasks database, change the **Status** property type to *Status* or *Select*, **Phase** to *Select*, and add a **Board** view grouped by Phase. Add a *Date* property if you want reminders.

## 4. Make it yours
- Replace anything in [BRACKETS].
- Delete the tool lists for industries you're not in.
- Weekly-Numbers.csv mirrors the Weekly Tracker tab in the Excel file; use whichever you'll actually open on Friday.

Files in this pack:
- READ-ME-FIRST.md (this file)
- Startup-Checklist.md: legal setup, licenses by industry, pricing, tools, software, first ten customers, KPIs
- 90-Day-Plan.md: week-by-week goals and tasks as to-dos
- Tasks.csv: 60 tasks with Phase, Week, Status, Owner, Notes
- Vendors-and-Accounts.csv: every account you'll open, with login/contact fields
- Weekly-Numbers.csv: 13 weeks of leads, quotes, closes, revenue

Template by {BRAND} ({BRAND_URL}). Licensed for use in your own business, not for resale.
"""

def build_notion_zip():
    def csv_text(headers, rows):
        buf = io.StringIO(); w = csv.writer(buf); w.writerow(headers); w.writerows(rows); return buf.getvalue()
    tasks = csv_text(["Name", "Phase", "Week", "Status", "Owner", "Notes"], [(n, p, w, "Not started", o, nt) for n, p, w, o, nt in TASKS])
    vendors = csv_text(["Name", "Category", "Account / policy number", "Login email", "Phone / contact", "Notes"], VENDORS)
    start = datetime.date(2026, 3, 2)
    weekly = csv_text(["Week", "Week of", "Focus", "Leads", "Quotes", "Closes", "Revenue", "Notes"], [(w, (start + datetime.timedelta(days=7 * (w - 1))).isoformat(), f"{f}: {g}", "", "", "", "", "") for w, f, _t, g in WEEKS])
    path = OUT / "Notion-Startup-Planner.zip"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("READ-ME-FIRST.md", README)
        z.writestr("Startup-Checklist.md", md_checklist())
        z.writestr("90-Day-Plan.md", md_plan())
        z.writestr("Tasks.csv", tasks)
        z.writestr("Vendors-and-Accounts.csv", vendors)
        z.writestr("Weekly-Numbers.csv", weekly)
    print(f"   Notion-Startup-Planner.zip ({len(TASKS)} tasks)")

if __name__ == "__main__":
    for f in OUT.glob("*"): f.unlink()
    build_planner_pdf(); build_workbook(); build_notion_zip()
