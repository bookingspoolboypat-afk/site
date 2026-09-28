"""Builds the Customer Onboarding & Welcome Kit into files/.

Every document is written once as a list of content blocks (see _build/docblocks.py),
rendered to .docx with python-docx and to .pdf through LibreOffice or, when soffice is
not available, straight from the same blocks with reportlab.
"""
from __future__ import annotations
import sys, pathlib
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1] / "_build"))
from helpers import *  # noqa
from docblocks import *  # noqa
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_ROW_HEIGHT_RULE
from reportlab.lib.pagesizes import landscape

HERE = pathlib.Path(__file__).resolve().parent
OUT = HERE / "files"
OUT.mkdir(exist_ok=True)

# ============================================================== 1. WELCOME LETTER
welcome_blocks = [
    ("p", "[DATE]"),
    ("p", "Dear [CUSTOMER FIRST NAME],"),
    ("p", "Welcome to [BUSINESS NAME]! Thank you for trusting us with your [pool / lawn / home / property]. I'm [OWNER NAME], the owner, and I want you to know exactly what to expect from us, starting with your first visit."),
    ("h2", "Your first visit"),
    ("p", "Your service day is [SERVICE DAY], and your first visit is scheduled for [FIRST VISIT DATE]. On that visit, [TECHNICIAN NAME] will do a full walk-through, take photos, and send you a short First-Visit Report with the condition of everything we're responsible for. If anything needs attention, we'll give you a price before doing any extra work."),
    ("p", "Our technicians arrive in a marked vehicle wearing a [BUSINESS NAME] shirt; regular visits take about [30–45] minutes and you don't need to be home."),
    ("h2", "How billing works"),
    ("p", "Your service is [MONTHLY RATE] per month, billed on the [1st] of each month [in advance / after service] to the card or bank account on file, with an emailed receipt each time. Repairs and extra work are quoted separately and approved by you before we start. Questions about an invoice? Reply to it or text us; we'll sort it out the same day."),
    ("h2", "What we need from you"),
    ("checks", [
        "Gate access: please leave the gate unlocked on [SERVICE DAY], or give us the code or a key (we'll keep it secured and never share it).",
        "Dogs: please keep dogs inside or in a separate area on service day. We love them, but we can't safely work around a loose dog, and we'll have to skip the visit if we can't get in.",
        "Water on: keep the [pool fill / outdoor spigots / irrigation] on and working so we can [top off the water level / rinse equipment / run the system].",
        "Tell us about changes: a new gate code, a new pet, a renovation, or a house-sitter. A quick text is all we need.",
    ]),
    ("h2", "How to reach us"),
    ("p", "Text or call [PHONE]  ·  [EMAIL]  ·  Office hours [Mon–Fri 8am–5pm]. A text is fastest; we reply the same business day. For emergencies (a leak, equipment running dry, a safety issue) call any time."),
    ("p", "We're glad to have you. If anything ever isn't right, tell me directly; I'd rather hear it from you than lose you."),
    ("p", "Warm regards,\n[OWNER NAME], [BUSINESS NAME]  ·  [PHONE]  ·  [WEBSITE]"),
]

# ============================================================== 2. WHAT TO EXPECT
expect_blocks = [
    ("p", "Keep this on the fridge. It's everything you need to know about your service with [BUSINESS NAME]."),
    ("h2", "Every visit, we:"),
    ("checks", [
        "Skim the surface and empty the skimmer and pump baskets",
        "Brush walls, steps and tile line; vacuum as needed",
        "Test the water and balance chemicals (chlorine, pH, alkalinity, stabilizer)",
        "Check the filter pressure, pump and equipment for leaks or unusual noise",
        "Backwash or clean the filter when the pressure calls for it",
        "Leave a service tag or text you a photo so you know we were there",
    ]),
    ("small", "Pool example shown. Swap these lines for your trade using the lists on page 2."),
    ("h2", "What is not included"),
    ("bullets", [
        "Repairs, parts and equipment replacement (always quoted first, never surprise-billed)",
        "Draining, acid washes, green-to-clean recoveries, filter cartridge replacement, [OTHER]",
        "Cleaning up after storms, construction or landscaping work; extra debris is billed as a [CLEANUP FEE] visit",
        "Anything not listed above; if you're not sure, just ask, we'll tell you straight",
    ]),
    ("h2", "Weather policy"),
    ("p", "We work in light rain. In heavy rain, lightning or unsafe conditions we'll reschedule within [48 hours] or, if the route is full, [skip the visit and double-check chemistry on the next one / credit the visit]. You'll get a text either way."),
    ("h2", "Holidays"),
    ("p", "We don't run routes on [New Year's Day, Memorial Day, July 4th, Labor Day, Thanksgiving, Christmas]. Holiday-week visits shift by a day and your monthly rate stays the same; the rate is based on the year, not the week."),
    ("h2", "Billing"),
    ("p", "[MONTHLY RATE]/month, charged automatically on the [1st]. Receipts go to [CUSTOMER EMAIL]. Rate changes come with at least 30 days' notice."),
    ("h2", "Reach us"),
    ("p", "Text or call [PHONE]  ·  [EMAIL]  ·  [WEBSITE]. Same-day replies during office hours [Mon–Fri 8–5]."),
    ("pagebreak",),
    ("h1", "Swap-in lists for other trades"),
    ("p", "Replace the \"Every visit, we:\" list on page 1 with the one that matches your business, then delete this page."),
    ("h2", "Landscaping / lawn care"),
    ("checks", ["Mow at the right height for the season and stripe where possible", "String-trim edges, beds, fences and obstacles", "Edge sidewalks and driveway", "Blow clippings off hard surfaces and patios", "Check irrigation heads and note anything broken", "Close the gate behind us"]),
    ("h2", "House cleaning"),
    ("checks", ["Kitchen: counters, sink, stovetop, exterior of appliances, floors", "Bathrooms: toilets, showers/tubs, sinks, mirrors, floors", "All rooms: dust surfaces, vacuum and mop floors, empty trash, make beds if linens are out", "Lock up and set the alarm as instructed on your access form", "Leave a checklist card showing what was done"]),
    ("h2", "Pressure washing"),
    ("checks", ["Pre-treat and rinse [driveway / siding / roof / deck] with the right pressure and cleaner for the surface", "Cover or move planters and outdoor furniture; rinse plants before and after", "Check windows and doors are closed before we start", "Walk the job with you (or send photos) when we're done"]),
    ("h2", "Pest control"),
    ("checks", ["Inspect the exterior and note activity, entry points and conducive conditions", "Treat the exterior perimeter and eaves; de-web", "Check and refill bait stations", "Treat inside only on request or when activity is reported", "Leave a service report with what was applied and any re-entry time"]),
]

# ============================================================== 3. ACCESS & PET FORM
access_blocks = [
    ("p", "Please complete and return before your first visit. We keep this information private and only share it with the technician assigned to your route."),
    ("h2", "Customer"),
    ("fill2", [("Name", "Phone (text OK?)"), ("Service address", "Email"), ("Preferred contact", "Emergency contact")]),
    ("h2", "Property access"),
    ("table", ["Item", "Your answer"], [
        ["Gate type", "☐ None   ☐ Unlocked   ☐ Keypad, code: ________   ☐ Padlock (we'll add our lock)   ☐ Key provided"],
        ["Side of house to enter", "☐ Left   ☐ Right   ☐ Rear   ☐ Through garage   Notes: ______________"],
        ["Best time window", "☐ Any time   ☐ Mornings   ☐ Afternoons   ☐ Only when home"],
        ["Water / power", "Outdoor spigot location: ____________   Breaker panel location: ____________"],
        ["Alarm / cameras", "☐ No alarm   ☐ Alarm code: ________   ☐ Cameras on property (we're fine with that)"],
        ["Other people on site", "Housekeeper, nanny, tenants, roommates we might meet: ______________"],
    ], [1.8, 4.7]),
    ("h2", "Pets"),
    ("table", ["Pet name", "Type / breed", "Friendly with strangers?", "Where will they be on service day?"], [
        ["", "", "☐ Yes  ☐ No  ☐ Unsure", "☐ Inside  ☐ Separate yard  ☐ Crated  ☐ Loose (we'll text first)"],
        ["", "", "☐ Yes  ☐ No  ☐ Unsure", "☐ Inside  ☐ Separate yard  ☐ Crated  ☐ Loose (we'll text first)"],
    ], [1.4, 1.5, 1.6, 2.0]),
    ("p", "If a dog is loose in the service area and we can't safely get in, we'll text you, wait [10] minutes, and then skip the visit (a skipped-access visit is [still billed / rescheduled once at no charge]). Please let us know about new pets."),
    ("h2", "Special instructions"),
    ("p", "Anything we should know: plants to protect, areas to avoid, HOA rules, sprinkler timing, where to leave the door hanger, etc."),
    ("fill", "", 90), ("fill", "", 90),
    ("h2", "Access agreement"),
    ("p", "I authorize [BUSINESS NAME] and its technicians to enter the service area of the property above on scheduled service days without further notice. I will let [BUSINESS NAME] know promptly if the gate code, alarm code or pet situation changes. [BUSINESS NAME] will secure the gate on leaving and keep access details confidential."),
    ("sig", ["Customer signature", "Date"]),
    ("small", "Office use: entered in CRM ☐   Code stored securely ☐   Route/day assigned: ________   Tech: ________"),
]

# ============================================================== 4. AUTOPAY
autopay_blocks = [
    ("p", "Recurring payment authorization for [BUSINESS NAME] services. Keeping a payment method on file lets us bill automatically each month so you never have to think about it."),
    ("box", ["Please read before filling this in", "Do not write your full card number or bank account number on this form. Enter your payment details securely through [PAYMENT LINK / CUSTOMER PORTAL / OUR TECHNICIAN'S TABLET], or call us and we'll take it over the phone. This form records your consent; the numbers live only in our payment processor. Your processor ([STRIPE / SQUARE / JOBBER / OTHER]) may also require you to accept its own authorization at the time the card is saved, and bank (ACH) debits require a separate ACH authorization. Ask your processor for its form if you're not sure."]),
    ("h2", "Customer"),
    ("fill2", [("Name on account", "Phone"), ("Service address", "Email for receipts"), ("Billing address (if different)", "")]),
    ("h2", "Payment method on file"),
    ("p", "☐ Credit / debit card   ☐ Bank account (ACH)      Card type: ☐ Visa ☐ Mastercard ☐ Amex ☐ Discover      Last 4 digits: ______    Expires: ___ / ___"),
    ("h2", "What you're authorizing"),
    ("nums", [
        "Recurring charge of [MONTHLY RATE] for [SERVICE DESCRIPTION, e.g. weekly pool service] on the [1st] of each month, starting [START DATE], until this authorization is cancelled by either party.",
        "Approved extra work: repairs, parts or add-on services I approve by text, email, phone or signature may be charged to this payment method. Work under [$150] may be completed and charged without separate approval if it is needed to keep the [pool / system] safe and running; anything above that is quoted first.",
        "Rate changes: [BUSINESS NAME] will give at least [30] days' written notice (email or text) before changing the monthly rate. Continued service after the notice date is acceptance of the new rate.",
        "Declined payments: if a payment is declined, we'll notify you and retry within [3] business days. A [$15] declined-payment fee may apply, and service may pause until the balance is paid.",
        "Cancelling: I can cancel this authorization or stop service at any time with [15] days' notice by emailing [EMAIL] or texting [PHONE]. Cancelling autopay does not cancel amounts already owed.",
        "Receipts: a receipt is emailed after each charge. I'll review them and report any error within 30 days.",
    ]),
    ("p", "I confirm that I am the authorized user of the payment method above and that this authorization will remain in effect until I cancel it in writing or [BUSINESS NAME] receives notice of cancellation."),
    ("sig", ["Customer signature", "Date"]),
    ("sig", ["Printed name", "For [BUSINESS NAME] (initials)"]),
    ("small", "This template is not legal advice. Card-network and ACH (Nacha) rules vary by processor and state; keep a copy of this form and your processor's own consent record for as long as the account is active plus two years."),
]

# ============================================================== 5. FIRST VISIT REPORT
fvr_blocks = [
    ("p", "Completed on the first visit and sent to the customer the same day. It sets the baseline so that later \"it was like that when we started\" conversations are short."),
    ("fill2", [("Customer", "Date"), ("Service address", "Technician"), ("Service plan", "Arrival / departure time")]),
    ("h2", "1. Access and site notes"),
    ("p", "Gate / access worked as described: ☐ Yes ☐ No, notes: ______________________   Pets on site: ☐ None ☐ Secured ☐ Loose   Water on: ☐ Yes ☐ No   Power to equipment: ☐ Yes ☐ No"),
    ("h2", "2. Condition found"),
    ("table", ["Area / item", "Condition", "Notes (be specific; this is the baseline)"], [
        ["[Water / surface / turf / interior]", "☐ Good ☐ Fair ☐ Poor", ""],
        ["[Equipment / irrigation / appliances]", "☐ Good ☐ Fair ☐ Poor", ""],
        ["[Tile line / edges / grout / siding]", "☐ Good ☐ Fair ☐ Poor", ""],
        ["[Deck / hardscape / walkways]", "☐ Good ☐ Fair ☐ Poor", ""],
        ["Pre-existing damage (cracks, stains, chips, broken parts)", "☐ None ☐ Noted", ""],
        ["Safety concerns (drain covers, fence, electrical, trip hazards)", "☐ None ☐ Noted", ""],
    ], [2.4, 1.3, 2.8]),
    ("h2", "3. Photos"),
    ("p", "Take at least 6 photos: wide shot of the service area, equipment/system, any pre-existing damage (close-up plus wide), and anything you're recommending. Attach or list file names below."),
    ("table", ["Photo", "What it shows", "Photo", "What it shows"], [["1", "", "4", ""], ["2", "", "5", ""], ["3", "", "6", ""]], [0.6, 2.65, 0.6, 2.65]),
    ("h2", "4. Chemistry baseline (pool and spa service)"),
    ("table", ["Test", "Found", "Target range", "Adjusted to / added"], [
        ["Free chlorine (FC)", "", "2–4 ppm (salt: 3–5)", ""],
        ["Combined chlorine (CC)", "", "< 0.5 ppm", ""],
        ["pH", "", "7.4–7.6", ""],
        ["Total alkalinity (TA)", "", "80–120 ppm", ""],
        ["Calcium hardness (CH)", "", "200–400 ppm (plaster)", ""],
        ["Cyanuric acid (CYA)", "", "30–50 ppm (salt: 60–80)", ""],
        ["Salt (if SWG)", "", "per cell spec, typically 2,700–3,400 ppm", ""],
        ["Phosphates", "", "< 500 ppb", ""],
        ["TDS / water temp", "", "note for reference", ""],
    ], [1.8, 1.1, 2.1, 1.5]),
    ("table", ["Equipment", "Found", "Equipment", "Found"], [
        ["Pump: brand / HP / noise / leaks", "", "Filter type & pressure (PSI)", ""],
        ["Timer / automation schedule", "", "Chlorinator / salt cell", ""],
        ["Heater", "", "Cleaner", ""],
        ["Valves, unions, o-rings", "", "Water level / autofill", ""],
    ], [1.9, 1.35, 1.9, 1.35]),
    ("h2", "5. Baseline for other trades (use the row that fits, delete the rest)"),
    ("table", ["Trade", "Record on the first visit"], [
        ["Landscaping", "Turf condition and bare spots, weeds in beds, irrigation zones tested (working / broken heads), tree and shrub health, drainage issues, fence and gate condition."],
        ["Cleaning", "Room-by-room condition, existing stains or damage to floors, counters and fixtures, products the customer wants used or avoided, supplies on hand."],
        ["Pressure washing", "Surfaces and materials, existing stains (rust, oil, algae), loose paint or mortar, window seals and screens, plants near the work area, water source and pressure."],
        ["Pest control", "Activity found by zone (interior / exterior / attic / garage), entry points, conducive conditions (moisture, wood contact, clutter), bait stations placed and numbered."],
    ], [1.3, 5.2]),
    ("h2", "6. Recommendations"),
    ("table", ["Recommendation", "Priority", "Estimate", "Customer approved?"], [
        ["", "☐ Safety ☐ Soon ☐ Optional", "$", "☐ Yes ☐ No ☐ Later"],
        ["", "☐ Safety ☐ Soon ☐ Optional", "$", "☐ Yes ☐ No ☐ Later"],
        ["", "☐ Safety ☐ Soon ☐ Optional", "$", "☐ Yes ☐ No ☐ Later"],
    ], [2.9, 1.5, 0.8, 1.3]),
    ("h2", "7. Sign-off"),
    ("p", "Technician notes for the office (route timing, access problems, upsell follow-up): ____________________________________________"),
    ("sig", ["Technician", "Customer (optional; report also sent by email/text)"]),
]

# ============================================================== 6. REVIEW CARDS (8-up)
CARD_LINES = ["How did we do?", "A quick Google review helps a small local business more than you'd think.", "[SHORT URL, e.g. g.page/r/yourbusiness/review]", "Text a photo or a question any time: [PHONE]"]

def review_cards_docx(path):
    d = new_doc("Review Request Cards", "8 business-card-size cards per sheet (3.5 in × 2 in). Print on cardstock, cut on the lines.")
    rich(d.add_paragraph(), "How to use: replace [BUSINESS NAME], the short review URL and the phone number, then paste your QR code image into each [QR CODE] box (right-click the box → Insert Picture, or delete the box and place the image). Get your review link and QR code from Google Business Profile → Ask for reviews. Hand a card to the customer at the end of visit 3 or 4, or leave it with a door hanger.")
    rich(d.add_paragraph(), "Print settings: Letter, 100% scale (no \"fit to page\"), 65–80 lb cardstock. Compatible with Avery 8371 / 5371 layout for 2 × 4 cards.", italic=True, size=9, color="6B7280")
    sec = d.add_section(WD_SECTION.NEW_PAGE)
    sec.left_margin = sec.right_margin = Inches(0.75); sec.top_margin = Inches(0.5); sec.bottom_margin = Inches(0.5)
    t = d.add_table(rows=4, cols=2); t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
    for row in t.rows:
        row.height = Inches(2); row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        for c in row.cells:
            c.width = Inches(3.5); c.text = ""
            inner = c.add_table(rows=1, cols=2); inner.autofit = False
            left, right = inner.rows[0].cells
            left.width = Inches(2.35); right.width = Inches(0.95)
            left.text = ""; rich(left.paragraphs[0], "[BUSINESS NAME]", bold=True, size=11, color=NAVY)
            rich(left.add_paragraph(), CARD_LINES[0], bold=True, size=10)
            rich(left.add_paragraph(), CARD_LINES[1], size=7.5)
            rich(left.add_paragraph(), CARD_LINES[2], bold=True, size=7.5, color=TEAL)
            rich(left.add_paragraph(), CARD_LINES[3], size=7)
            right.text = ""
            qr = right.add_table(rows=1, cols=1); qr.style = "Table Grid"; qr.autofit = False
            qr.rows[0].height = Inches(0.9); qr.rows[0].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
            qc = qr.rows[0].cells[0]; qc.width = Inches(0.9); qc.text = ""
            rich(qc.paragraphs[0], "[QR CODE]", size=7, align="center")
            for p in left.paragraphs + right.paragraphs: p.paragraph_format.space_after = Pt(1)
    d.save(path)

def review_cards_pdf(pdf):
    doc = pdf_doc(pdf, "Review Request Cards")
    s = [Paragraph("Review Request Cards", P_TITLE), Paragraph("8 business-card-size cards per sheet (3.5 in × 2 in). Print on cardstock, cut on the lines.", P_SUB),
         Paragraph(rl("How to use: replace [BUSINESS NAME], the short review URL and the phone number, and place your QR code in each [QR CODE] box (use the .docx to edit). Get the link and QR code from Google Business Profile → Ask for reviews. Hand a card to the customer at the end of visit 3 or 4."), P_BODY),
         Paragraph("Print settings: Letter, 100% scale, 65–80 lb cardstock.", P_SMALL), PageBreak()]
    small = ParagraphStyle("cs", parent=P_CELL, fontSize=7.5, leading=9.5)
    def card():
        txt = [Paragraph(rl("<b>[BUSINESS NAME]</b>"), ParagraphStyle("cn", parent=P_CELL, textColor=colors.HexColor("#" + NAVY), fontSize=11, leading=13)),
               Paragraph("<b>" + CARD_LINES[0] + "</b>", P_CELL), Paragraph(rl(CARD_LINES[1]), small),
               Paragraph("<b>" + rl(CARD_LINES[2]) + "</b>", ParagraphStyle("cu", parent=small, textColor=colors.HexColor("#" + TEAL))), Paragraph(rl(CARD_LINES[3]), small)]
        qr = Table([[Paragraph(rl("[QR CODE]"), ParagraphStyle("q", parent=small, alignment=1))]], colWidths=[0.9 * inch], rowHeights=[0.9 * inch])
        qr.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), 0.5, colors.grey), ("VALIGN", (0, 0), (-1, -1), "MIDDLE")]))
        inner = Table([[txt, qr]], colWidths=[2.4 * inch, 1.0 * inch]); inner.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LEFTPADDING", (0, 0), (-1, -1), 4)]))
        return inner
    grid = Table([[card(), card()] for _ in range(4)], colWidths=[3.5 * inch] * 2, rowHeights=[2 * inch] * 4)
    grid.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#9CA3AF")), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LEFTPADDING", (0, 0), (-1, -1), 2), ("RIGHTPADDING", (0, 0), (-1, -1), 2)]))
    s.append(grid)
    build_pdf(doc, s)

# ============================================================== 7. DOOR HANGERS (3-up)
HANGERS = [
    ("WE SERVICED YOUR POOL TODAY", "Hi! We were here today, [DATE], and your pool is clean, balanced and ready to use.", [
        "☐ Skimmed and brushed", "☐ Baskets emptied", "☐ Water tested and balanced", "☐ Filter pressure checked", "☐ Equipment checked, no issues", "☐ Note: ______________"],
        "Water tested at: FC ____  pH ____  TA ____"),
    ("WE COULDN'T GET IN TODAY", "We came by on [DATE] at ____ : ____ but couldn't access the yard.", [
        "☐ Gate locked / code didn't work", "☐ Dog loose in the yard", "☐ Vehicle or debris blocking access", "☐ Nobody home (access requires someone present)", "☐ Other: ______________"],
        "Please text us at [PHONE] so we can get you back on the schedule. Missed-access visits: [see your service agreement]."),
    ("WE NOTICED A PROBLEM", "We serviced your pool on [DATE] and spotted something that needs your attention.", [
        "☐ Equipment issue: ______________", "☐ Leak or low water level", "☐ Filter needs cleaning / replacement", "☐ Water chemistry needs follow-up", "☐ Safety concern: ______________", "☐ Other: ______________"],
        "No extra work has been done. We'll text you a photo and a price; reply YES to approve or call [PHONE] with questions."),
]

def door_hangers_docx(path):
    d = new_doc("Door Hangers", "Three versions, three per landscape sheet (3.5 in × 7.5 in each). Cut on the lines; punch or cut a 1.25 in hole at the top.")
    rich(d.add_paragraph(), "How to use: replace [BUSINESS NAME], [PHONE] and the date line, adjust the checklist wording for your trade (\"pool\" → \"lawn\", \"home\", \"driveway\", \"property\"), then print each page on 80–100 lb cardstock, cut, and punch a hole at the top. Keep a stack of each version in every truck. Page 2 = serviced today, page 3 = couldn't access, page 4 = we noticed a problem.")
    rich(d.add_paragraph(), "Print settings: Letter, landscape, 100% scale. A 1.25 in hole punch or a door-hanger die (available online for about $20) makes the hook.", italic=True, size=9, color="6B7280")
    for title, intro, items, foot in HANGERS:
        sec = d.add_section(WD_SECTION.NEW_PAGE)
        sec.orientation = WD_ORIENT.LANDSCAPE; sec.page_width, sec.page_height = Inches(11), Inches(8.5)
        sec.left_margin = sec.right_margin = Inches(0.25); sec.top_margin = Inches(0.35); sec.bottom_margin = Inches(0.5)
        t = d.add_table(rows=1, cols=3); t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
        t.rows[0].height = Inches(7.5); t.rows[0].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        for c in t.rows[0].cells:
            c.width = Inches(3.5); c.text = ""
            p = c.paragraphs[0]; rich(p, "○", size=26, color="9CA3AF", align="center")  # hole guide
            rich(c.add_paragraph(), "[BUSINESS NAME]", bold=True, size=16, color=NAVY, align="center")
            rich(c.add_paragraph(), title, bold=True, size=15, color=TEAL, align="center")
            rich(c.add_paragraph(), intro, size=11)
            for it in items: rich(c.add_paragraph(), it, size=11)
            rich(c.add_paragraph(), foot, size=10, italic=True)
            rich(c.add_paragraph(), "Notes: ______________________", size=10)
            rich(c.add_paragraph(), "Technician: ____________", size=10)
            rich(c.add_paragraph(), "Text or call [PHONE]  ·  [WEBSITE]", bold=True, size=10, color=NAVY, align="center")
            for para in c.paragraphs: para.paragraph_format.space_after = Pt(7)
    d.save(path)

def door_hangers_pdf(pdf):
    doc = SimpleDocTemplate(str(pdf), pagesize=letter, leftMargin=inch, rightMargin=inch, topMargin=0.9 * inch, bottomMargin=0.9 * inch, title="Door Hangers", author=BRAND)
    s = [Paragraph("Door Hangers", P_TITLE), Paragraph("Three versions, three per landscape sheet (3.5 in × 7.5 in each). Cut on the lines; punch a 1.25 in hole at the top.", P_SUB),
         Paragraph(rl("How to use: replace [BUSINESS NAME], [PHONE] and the date line in the .docx, adjust the wording for your trade, print each page on 80–100 lb cardstock, cut and punch. Page 2 = serviced today, page 3 = couldn't access, page 4 = we noticed a problem."), P_BODY)]
    from reportlab.platypus import NextPageTemplate, PageTemplate, Frame
    from reportlab.platypus.doctemplate import BaseDocTemplate
    doc = BaseDocTemplate(str(pdf), pagesize=letter, title="Door Hangers", author=BRAND)
    port = PageTemplate("port", [Frame(inch, 0.9 * inch, letter[0] - 2 * inch, letter[1] - 1.8 * inch, id="f")], onPage=_footer)
    land = PageTemplate("land", [Frame(0.25 * inch, 0.5 * inch, 10.5 * inch, 7.65 * inch, id="g")], pagesize=landscape(letter), onPage=lambda c, d: None)
    doc.addPageTemplates([port, land])
    s.append(NextPageTemplate("land")); s.append(PageBreak())
    body = ParagraphStyle("hb", parent=P_CELL, fontSize=11, leading=14, spaceAfter=7)
    for n, (title, intro, items, foot) in enumerate(HANGERS):
        def cell():
            return [Paragraph("○", ParagraphStyle("hole", parent=P_CENTER, fontSize=26, leading=30, textColor=colors.grey)),
                    Paragraph(rl("[BUSINESS NAME]"), ParagraphStyle("bn", parent=P_CENTER, fontSize=13, leading=16)),
                    Paragraph(title, ParagraphStyle("ht", parent=P_CENTER, fontSize=14, leading=18, textColor=colors.HexColor("#" + TEAL), spaceAfter=8)),
                    Paragraph(rl(intro), body)] + [Paragraph(rl(i), body) for i in items] + [
                    Paragraph("<i>" + rl(foot) + "</i>", ParagraphStyle("hf", parent=body, fontSize=9, leading=12)), Paragraph("Technician: ____________", body),
                    Paragraph("<b>" + rl("Text or call [PHONE]  ·  [WEBSITE]") + "</b>", ParagraphStyle("hc", parent=P_CENTER, fontSize=9))]
        t = Table([[cell(), cell(), cell()]], colWidths=[3.5 * inch] * 3, rowHeights=[7.5 * inch])
        t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#9CA3AF")), ("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 8), ("RIGHTPADDING", (0, 0), (-1, -1), 8), ("TOPPADDING", (0, 0), (-1, -1), 8)]))
        s.append(t)
        if n < len(HANGERS) - 1: s.append(PageBreak())
    doc.build(s)

# ============================================================== 8. REFERRAL FLYER
referral_blocks = [
    ("center", "Know someone who'd love a [clean pool / great lawn / spotless home]?", 16),
    ("center", "Give $[25]. Get $[25].", 26),
    ("p", "Refer a friend or neighbor to [BUSINESS NAME]. When they sign up for [regular service / a job over $X], they get $[25] off their first month and you get a $[25] credit on your next invoice. No limit: refer five neighbors, get five credits."),
    ("h2", "How it works"),
    ("nums", ["Give them the card below or text them our number: [PHONE].", "They mention your name when they sign up (or we ask, we always ask).", "After their first paid visit, your credit shows up on your next invoice, automatically."]),
    ("h2", "Why people refer us"),
    ("bullets", ["Same technician every week, so they know your property", "Photo reports after each visit, never a mystery whether we showed up", "Straight pricing: [MONTHLY RATE FROM] a month, repairs quoted before we touch anything", "[YOUR BEST GOOGLE REVIEW LINE, e.g. \"5 stars, 140 reviews\"]"]),
    ("box", ["Fine print", "Credit applied after the referred customer's first paid month (or first completed job). Referred customer must be new to [BUSINESS NAME] and within our service area. Credits have no cash value, can't be combined with other new-customer offers, and expire after [12] months. Program can change at any time."]),
    ("spacer",),
    ("center", "✂  cut here  ·  hand one to a neighbor  ✂", 9),
    ("table", ["Referral from: ________________", "Referral from: ________________"], [[
        "[BUSINESS NAME] · $[25] off your first month\nCall or text [PHONE] · [WEBSITE]\nMention the name above when you sign up.",
        "[BUSINESS NAME] · $[25] off your first month\nCall or text [PHONE] · [WEBSITE]\nMention the name above when you sign up."]], [3.25, 3.25]),
]

# ============================================================== 9. ONBOARDING CHECKLIST (owner side, pdf)
def onboarding_checklist_pdf():
    pdf = OUT / "Onboarding-Checklist.pdf"
    doc = pdf_doc(pdf, "New Customer Onboarding Checklist")
    steps = [
        ["1", "Agreement signed and saved to the customer folder (PDF, not just a text saying \"sounds good\")", "Owner / office", "Day 0", "☐"],
        ["2", "Customer created in CRM / scheduling app: name, address, phone, email, service day, rate, notes", "Office", "Day 0", "☐"],
        ["3", "Welcome letter or email sent (attach What-to-Expect one-pager, Access & Pet form, Autopay form)", "Office", "Day 0", "☐"],
        ["4", "Autopay authorization received; payment method saved in processor; billing day and rate entered", "Office", "Before visit 1", "☐"],
        ["5", "Property Access & Pet form received; gate/alarm codes stored in the CRM (never in a group text)", "Office", "Before visit 1", "☐"],
        ["6", "Route assignment: stop added to the right day, drive time checked, tech briefed on access and pets", "Owner / lead tech", "Before visit 1", "☐"],
        ["7", "First visit confirmed with the customer by text the day before (arrival window, what we need from them)", "Office", "Day before", "☐"],
        ["8", "First visit done: full walk-through, 6+ photos, chemistry / condition baseline, First-Visit Report completed", "Tech", "Visit 1", "☐"],
        ["9", "First-Visit Report and photos sent to customer; recommendations quoted separately the same day", "Tech / office", "Visit 1", "☐"],
        ["10", "48-hour check-in call or text: \"Anything you noticed? Any questions on the report?\"", "Owner", "Visit 1 + 2 days", "☐"],
        ["11", "First invoice sent / autopay charged; receipt confirmed delivered (check for bounces)", "Office", "Billing day", "☐"],
        ["12", "Review request card handed over or texted", "Tech", "Visit 3–4", "☐"],
        ["13", "Referral flyer left with the customer; customer added to the referral list", "Tech", "Visit 4–6", "☐"],
        ["14", "30-day review: margin on this stop vs. target, route timing, any access problems. Adjust rate or route if needed", "Owner", "Day 30", "☐"],
    ]
    s = [Paragraph("New Customer Onboarding Checklist", P_TITLE),
         Paragraph("Owner-side steps from signed agreement to first invoice. One sheet per new customer, or build these into your CRM as a workflow.", P_SUB),
         Paragraph(rl("Customer: ________________________    Service day: __________    Start date: __________    Tech: __________"), P_BODY),
         rl_table(["#", "Step", "Who", "When", "Done"], steps, [0.3, 4.15, 0.95, 0.75, 0.45], small=True), Spacer(1, 8),
         Paragraph("<b>Why the order matters:</b> billing and access are set up <i>before</i> the first visit, so the tech never shows up to a locked gate and you never chase the first payment. The First-Visit Report is your protection on pre-existing damage and your best upsell tool; it's the step most operators skip.", P_BODY),
         Paragraph("Notes: ______________________________________________________________________________", P_BODY)]
    build_pdf(doc, s); PDF_METHOD[pdf.name] = "reportlab"
    print("   Onboarding-Checklist.pdf")

# ============================================================== BUILD
if __name__ == "__main__":
    for f in OUT.glob("*"): f.unlink()
    build_doc("Welcome-Letter", "Welcome to [BUSINESS NAME]", "Edit the highlighted fields, then email it or print it for the first-visit folder", welcome_blocks, OUT)
    build_doc("What-to-Expect-One-Pager", "What to Expect From Your Service", "[BUSINESS NAME] · what we do every visit, what's not included, weather and holidays", expect_blocks, OUT)
    build_doc("Property-Access-and-Pet-Form", "Property Access & Pet Form", "[BUSINESS NAME] · so our technician can get in safely every time", access_blocks, OUT)
    build_doc("Autopay-Authorization-Form", "Autopay Authorization", "[BUSINESS NAME] · card or bank account on file for recurring service", autopay_blocks, OUT)
    build_doc("First-Visit-Report-Template", "First-Visit Report", "[BUSINESS NAME] · condition found, photos, baseline and recommendations", fvr_blocks, OUT)
    build_doc("Referral-Program-Flyer", "Refer a Neighbor", "[BUSINESS NAME] referral program", referral_blocks, OUT)
    p = OUT / "Review-Request-Card.docx"; review_cards_docx(p); docx_to_pdf(p, review_cards_pdf); print("   Review-Request-Card.docx / .pdf")
    p = OUT / "Door-Hangers.docx"; door_hangers_docx(p); docx_to_pdf(p, door_hangers_pdf); print("   Door-Hangers.docx / .pdf")
    onboarding_checklist_pdf()
    print("   PDF methods:", PDF_METHOD)
