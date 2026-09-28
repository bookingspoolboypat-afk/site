"""Builds "Service Agreement Templates for Home-Service Businesses" into files/.

Every document is written once as a list of blocks (data), then rendered to .docx with
python-docx and to .pdf either by LibreOffice (preferred, exact copy of the Word file) or,
if LibreOffice is unavailable, straight from the same blocks with reportlab.
"""
from __future__ import annotations
import sys, pathlib, re, os, shutil, subprocess, time
from xml.sax.saxutils import escape

HERE = pathlib.Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parents[0] / "_build"))
from helpers import *  # noqa: E402,F401

OUT = HERE / "files"
LEGAL = "Template for your own use. Not legal advice; have a local attorney review before relying on it."
HL = "#FFF3A0"  # placeholder highlight in reportlab PDFs

# ============================================================== block model ==
# ("legal",)                       one-line legal notice
# ("h1", text) / ("h2", text)      headings
# ("p", text)                      paragraph; inline **bold** and [PLACEHOLDER]
# ("small", text)                  grey note
# ("bullets", [..]) ("numbers", [..]) ("checks", [..])
# ("table", headers, rows, widths_in_inches)
# ("fill", label) ("sig",) ("pagebreak",)

_INLINE = re.compile(r"(\*\*.+?\*\*|\[[^\]]+\])")
_PH = re.compile(r"(\[[^\]]+\])")


def _add_runs(p, text: str, bold_all: bool = False):
    """python-docx: bold **x** and yellow-highlight [PLACEHOLDERS]."""
    for part in _INLINE.split(text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            for sub in _PH.split(part[2:-2]):
                if not sub:
                    continue
                r = p.add_run(sub); r.bold = True
                if sub.startswith("["):
                    r.font.highlight_color = 7
        elif part.startswith("[") and part.endswith("]"):
            r = p.add_run(part); r.font.highlight_color = 7; r.bold = bold_all
        else:
            r = p.add_run(part); r.bold = bold_all


def _rl(text: str) -> str:
    """reportlab markup for the same inline syntax."""
    t = escape(text)
    t = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", t)
    t = re.sub(r"(\[[^\]]+\])", rf'<font backColor="{HL}">\1</font>', t)
    return t


SIG_ROWS = [["Signature:\n\n_______________________________", "Signature:\n\n_______________________________"],
            ["Printed name: ______________________", "Printed name: ______________________"],
            ["Title: ____________________________", "Date: _____________________________"],
            ["Date: _____________________________", ""]]


def render_docx(path: pathlib.Path, title: str, subtitle: str, blocks: list):
    d = new_doc(title, subtitle)
    for b in blocks:
        kind = b[0]
        if kind == "legal":
            p = d.add_paragraph(); r = p.add_run(LEGAL); r.italic = True; r.font.size = Pt(9)
            r.font.color.rgb = RGBColor.from_string("6B7280")
        elif kind == "h1":
            d.add_heading(b[1], 1)
        elif kind == "h2":
            d.add_heading(b[1], 2)
        elif kind == "p":
            _add_runs(d.add_paragraph(), b[1])
        elif kind == "small":
            p = d.add_paragraph(); _add_runs(p, b[1])
            for r in p.runs:
                r.font.size = Pt(9); r.font.color.rgb = RGBColor.from_string("6B7280"); r.italic = True
        elif kind == "bullets":
            for it in b[1]:
                _add_runs(bullet(d, ""), it)
        elif kind == "numbers":
            for it in b[1]:
                _add_runs(bullet(d, "", style="List Number"), it)
        elif kind == "checks":
            for it in b[1]:
                p = d.add_paragraph(); p.add_run("☐  ").font.size = Pt(12); _add_runs(p, it)
        elif kind == "table":
            headers, rows, widths = b[1], b[2], (b[3] if len(b) > 3 else None)
            t = table(d, headers, rows, widths)
            if widths:
                t.autofit = False
                for i, w in enumerate(widths):
                    t.columns[i].width = Inches(w)
            for row in t.rows[1:]:
                for cell in row.cells:
                    orig = cell.text; cell.text = ""
                    for i, line in enumerate(orig.split("\n")):
                        p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
                        _add_runs(p, line)
        elif kind == "fill":
            fill_line(d, b[1], b[2] if len(b) > 2 else 40)
        elif kind == "sig":
            d.add_heading("Signatures", 2)
            _add_runs(d.add_paragraph(), "By signing, each party agrees to this Agreement. Electronic signatures and text/email acceptance count as signatures.")
            t = table(d, ["[COMPANY NAME]", "Customer"], SIG_ROWS, [3.25, 3.25]); t.autofit = False
            for i in range(2): t.columns[i].width = Inches(3.25)
            _add_runs(t.rows[0].cells[0].paragraphs[0], ""); hdr = t.rows[0].cells[0].paragraphs[0]
            for r in hdr.runs: r.font.highlight_color = 7
        elif kind == "pagebreak":
            d.add_page_break()
        else:
            raise ValueError(kind)
    d.save(path)


def render_pdf(path: pathlib.Path, title: str, subtitle: str, blocks: list):
    story = [Paragraph(escape(title), P_TITLE)]
    if subtitle:
        story.append(Paragraph(escape(subtitle), P_SUB))
    for b in blocks:
        kind = b[0]
        if kind == "legal":
            story.append(P(f"<i>{escape(LEGAL)}</i>", P_SMALL))
        elif kind == "h1":
            story.append(P(_rl(b[1]), P_H1))
        elif kind == "h2":
            story.append(P(_rl(b[1]), P_H2))
        elif kind == "p":
            story.append(P(_rl(b[1])))
        elif kind == "small":
            story.append(P(f"<i>{_rl(b[1])}</i>", P_SMALL))
        elif kind in ("bullets", "numbers"):
            items = [ListItem(P(_rl(i)), leftIndent=14) for i in b[1]]
            story.append(ListFlowable(items, bulletType="bullet" if kind == "bullets" else "1",
                                      start="•" if kind == "bullets" else None, leftIndent=14, bulletFontSize=9))
        elif kind == "checks":
            story.extend(checks([_rl(i) for i in b[1]]))
        elif kind == "table":
            headers, rows, widths = b[1], b[2], (b[3] if len(b) > 3 else None)
            data = [[P(_rl(c).replace("\n", "<br/>")) for c in r] for r in rows]
            story.append(pdf_table([P(f"<b>{_rl(h)}</b>", ParagraphStyle("th", parent=P_BODY, textColor=colors.white, fontSize=9.5)) for h in headers],
                                   data, [w * inch for w in widths] if widths else None))
            story.append(Spacer(1, 8))
        elif kind == "fill":
            story.append(P(f"<b>{_rl(b[1])}:</b> " + "_" * (b[2] if len(b) > 2 else 40)))
        elif kind == "sig":
            story.append(P("Signatures", P_H2))
            story.append(P("By signing, each party agrees to this Agreement. Electronic signatures and text/email acceptance count as signatures."))
            data = [[P(_rl(c).replace("\n", "<br/>")) for c in r] for r in SIG_ROWS]
            story.append(pdf_table([P(f"<b>{_rl('[COMPANY NAME]')}</b>", ParagraphStyle("th2", parent=P_BODY, textColor=colors.white)), P("<b>Customer</b>", ParagraphStyle("th3", parent=P_BODY, textColor=colors.white))],
                                   data, [3.25 * inch, 3.25 * inch]))
        elif kind == "pagebreak":
            story.append(PageBreak())
        else:
            raise ValueError(kind)
    build_pdf(pdf_doc(path, title), story)


def soffice_convert(docx_paths: list[pathlib.Path]) -> set[pathlib.Path]:
    """Converts .docx → .pdf with LibreOffice. Returns the set of docx paths that got a PDF."""
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe or not docx_paths:
        return set()
    profile = pathlib.Path(os.environ.get("TMPDIR", "/tmp")) / f"lo_profile_{os.getpid()}"
    done: set[pathlib.Path] = set()
    for attempt in range(2):
        try:
            r = subprocess.run([exe, f"-env:UserInstallation=file://{profile}", "--headless", "--convert-to", "pdf",
                                "--outdir", str(OUT), *map(str, docx_paths)], capture_output=True, text=True, timeout=900)
            msg = (r.stdout or "") + (r.stderr or "")
        except Exception as e:  # noqa
            msg = str(e)
        done = {p for p in docx_paths if p.with_suffix(".pdf").exists()}
        if len(done) == len(docx_paths):
            break
        if "could not be loaded" in msg and attempt == 0:
            print("   LibreOffice Writer not ready; waiting 2 minutes and retrying once…"); time.sleep(120)
        else:
            break
    shutil.rmtree(profile, ignore_errors=True)
    return done


# ================================================================= content ==
def parties(agreement: str, extra: list[str]) -> list:
    return [("h2", "Parties and property"),
            ("p", f"This {agreement} (the \"Agreement\") is between **[COMPANY NAME]** (\"we,\" \"us\" or \"Company\"), "
                  "[COMPANY ADDRESS], [COMPANY PHONE], [COMPANY EMAIL], and **[CUSTOMER NAME]** (\"you\" or \"Customer\"), "
                  "[CUSTOMER PHONE], [CUSTOMER EMAIL]."),
            ("p", "Service address: **[SERVICE ADDRESS]**. " + " ".join(extra))]


def rate_change(n: int, notice: str = "30") -> list:
    return [("h2", f"{n}. Rates and rate changes"),
            ("p", f"Your rates are listed above. We may change rates with at least {notice} days' written notice (email, text or a note on your invoice all count). "
                  "If you do not want the new rate, cancel in writing before it takes effect and we will finish out your service at the old rate. "
                  "Continuing service after the effective date means you accept the new rate.")]


def payment(n: int, how: str, extra: list[str] | None = None) -> list:
    items = [how,
             "**Autopay.** You authorize us to charge the card or bank account on file for each invoice on its due date. You can update your payment method any time. "
             "If you prefer to pay by check or cash, tell us in writing; a $[5] paper-billing fee [may / does not] apply.",
             "**Late payments.** Invoices unpaid [10] days after the due date may be charged a late fee of $[25] or [1.5]% per month, whichever is greater, where allowed by law. "
             "Returned payments are charged $[35].",
             "**Service pause.** If an invoice is more than [30] days past due we may pause service until the balance is paid. Restarting may require a $[RESTART FEE] "
             "and any catch-up work at our regular rates.",
             "**Collections.** If we have to send an account to collections or court, you agree to pay our reasonable collection costs and attorney fees where the law allows."]
    if extra:
        items += extra
    return [("h2", f"{n}. Payment"), ("bullets", items)]


def liability(n: int, items: list[str]) -> list:
    base = ["**Insurance.** We carry general liability insurance of $[1,000,000] per occurrence [and workers' compensation as required]. A certificate is available on request.",
            "**Our responsibility.** We are responsible for damage caused by our negligence. Report any concern to us within [7] days with photos so we can make it right; "
            "we cannot investigate claims reported months later.",
            "**Not our responsibility.** Normal wear and tear, pre-existing conditions, hidden defects, damage caused by others, or conditions we told you about in writing and you chose not to fix."]
    tail = ["**Limit.** To the extent the law allows, our total liability under this Agreement is limited to the amount you paid us in the [3] months before the claim. "
            "Neither party is liable to the other for indirect or consequential damages (for example, lost income or loss of use)."]
    return [("h2", f"{n}. Liability, insurance and damage"), ("bullets", base + items + tail)]


def photos(n: int, what: str, sensitive: bool = False) -> list:
    body = [("h2", f"{n}. Photos and marketing consent"),
            ("p", f"We take photos {what} as part of our service records. They document what we did, what we found, and any pre-existing damage. "
                  "We never publish your name, address, house number or anything that identifies you.")]
    if sensitive:
        body.append(("p", "Photos of the inside of your home are used for quality control and training only and are never posted publicly without your separate written OK."))
    body.append(("checks", ["**Yes**, you may use photos of the work (not my name or address) on your website and social media.",
                            "**No**, keep photos for service records only."]))
    return body


def disputes(n: int) -> list:
    return [("h2", f"{n}. If there is a problem"),
            ("bullets", ["**Talk to us first.** Call or email the owner at [OWNER PHONE / EMAIL]. We will respond within [2] business days and try to fix it on the next visit.",
                         "**Then mediate.** If we cannot resolve it within 30 days, either of us may ask for mediation with a mutually agreed mediator in [COUNTY, STATE]; we split the mediator's fee.",
                         "**Then court.** Claims within the small-claims limit go to small-claims court in [COUNTY, STATE]. This Agreement is governed by the laws of [STATE]. "
                         "[Optional: replace this bullet with a binding-arbitration clause; ask your attorney whether that makes sense for your business.]"])]


def general(n: int, extra: list[str] | None = None) -> list:
    items = ["This is the entire agreement between us and replaces any earlier quotes or conversations about this service.",
             "Changes must be in writing. A text or email confirmed by both sides counts.",
             "Notices go to the phone numbers and emails listed above; tell us if yours change.",
             "If a court finds one part of this Agreement unenforceable, the rest still applies.",
             "We may use employees or subcontractors to perform the work; we remain responsible for the work.",
             "If we let something slide once, that does not mean we waive it in the future.",
             "Electronic signatures and acceptance by text or email are valid."]
    if extra:
        items += extra
    return [("h2", f"{n}. General terms"), ("bullets", items)]


# ------------------------------------------------------------------- POOL --
def pool_agreement() -> list:
    b = [("legal",)]
    b += parties("Recurring Pool Service Agreement",
                 ["Pool type and size: [IN-GROUND PLASTER / PEBBLE / VINYL / FIBERGLASS, APPROX. 15,000 GAL]. Attached spa: [YES / NO]. "
                  "Service starts on **[START DATE]**."])
    b += [("h2", "1. Service plan and frequency"),
          ("table", ["Plan", "Frequency", "Rate"],
           [["☐ Full service (cleaning + chemicals)", "☐ Weekly    ☐ Every other week", "$[MONTHLY RATE] per month"],
            ["☐ Chemical-only service", "☐ Weekly    ☐ Every other week", "$[MONTHLY RATE] per month"],
            ["☐ Other: [DESCRIBE]", "[FREQUENCY]", "$[RATE]"]], [2.6, 2.4, 1.5]),
          ("p", "Your service day is **[DAY OF WEEK]**. The day can shift by a day or two for holidays, weather or route changes; we will text you when it does."),
          ("p", "The monthly rate is a flat rate. It is based on 52 weekly visits spread evenly over 12 months (about 4.3 visits a month), so months with five service days "
                "and months with four service days cost the same. For every-other-week service the same idea applies with 26 visits a year."),
          ("h2", "2. What we do at every visit"),
          ("bullets", ["Test the water and balance sanitizer (chlorine or salt cell output), pH and total alkalinity; check stabilizer and calcium [monthly].",
                       "Skim the surface and remove floating debris.",
                       "Empty the skimmer basket(s), pump basket and automatic cleaner bag or canister.",
                       "Brush walls, steps, benches and the tile line as needed.",
                       "Vacuum the floor when there is settled debris the cleaner has not picked up.",
                       "Check that the pump, filter, cleaner, timer or automation and (if present) salt cell and heater are running normally, and note any issues.",
                       "Clean the cartridge or backwash the filter when pressure is [8–10] psi above its clean reading.",
                       "Send a service report (text, email or app) with chemical readings, what we did, and a photo of the pool."]),
          ("h2", "3. What is not included"),
          ("p", "These are available at extra cost or under a separate quote:"),
          ("bullets", ["Filter cleans and teardowns beyond the schedule in section 5, acid washes, drain-and-refills, and green-to-clean recovery (section 8).",
                       "Equipment repair or replacement beyond the pre-approved limit in section 5; leak detection; heater or automation troubleshooting beyond a visual check.",
                       "Heavy debris after storms, construction, tree trimming, landscaping or parties. If a visit needs more than [15] extra minutes we will finish and bill "
                       "the extra time at $[HOURLY RATE] per hour, or call you first if it looks like more than [1] hour.",
                       "Deck cleaning, patio furniture, cover removal or replacement, and cleaning water features or fountains not plumbed into the pool.",
                       "Algae treatments beyond routine prevention, phosphate removal, metal treatment and stain removal (billed as chemicals under section 4)."]),
          ("h2", "4. Chemicals (choose one)"),
          ("checks", ["**Option A – Flat rate.** Routine chemicals are included in your monthly rate: chlorine or other sanitizer, muriatic acid or soda ash for pH, "
                      "alkalinity increaser, and stabilizer top-offs. Not included: salt, phosphate remover, metal sequestrant, calcium, algaecide shock treatments and "
                      "specialty products. Those are billed at [our price list / cost plus [X]%]; we get your OK first for anything over $[50].",
                      "**Option B – Billed as used.** All chemicals are billed on your monthly invoice at [our price list / cost plus [X]%]. We log what we add at each visit "
                      "and the log is available on request."]),
          ("p", "Chemical prices follow the market. If our chemical costs rise more than [15]% we may adjust the chemical portion of your rate with 30 days' notice (section 9)."),
          ("p", "**Please do not add chemicals between visits without telling us.** Home-added chemicals are the most common cause of chemistry swings, cloudy water and "
                "staining, and we cannot be responsible for results when we are not the only one treating the water."),
          ("h2", "5. Filter cleans, salt cells and repairs"),
          ("bullets", ["**Cartridge filter cleans:** [quarterly] at $[FILTER CLEAN PRICE] each, or sooner when pressure calls for it.",
                       "**DE filter teardown and recharge:** [twice a year] at $[PRICE] each, DE included.",
                       "**Salt cell inspection and acid cleaning:** [quarterly] at $[PRICE]. Salt is billed as used.",
                       "**Pre-approved small repairs.** Repairs up to **$[150]** in parts and labor per occurrence are pre-approved and billed on your next invoice. "
                       "This lets us replace an o-ring, gauge, cleaner part or timer tripper on the spot instead of leaving your pool down for a week while we trade texts.",
                       "**Larger repairs.** Anything over that amount gets a written estimate first. We only proceed once you approve by text, email or e-signature. "
                       "Estimates are good for [14] days.",
                       "**Emergency shut-off.** If we find equipment leaking, running dry, or an electrical hazard, we may shut it off to prevent damage and will notify you the same day.",
                       "Parts carry the manufacturer's warranty. Our labor on repairs is warranted for [30] days."]),
          ("h2", "6. Access, gates and dogs"),
          ("bullets", ["Please leave gates unlocked on service day or give us the code: [GATE CODE / LOCKBOX CODE]. We keep codes confidential and never write them on the truck.",
                       "**Locked out.** If we cannot get in, we will call or text and wait up to [5] minutes. After that the visit counts as completed. Where it is safe to do so we will "
                       "test and treat from outside the fence, and we will add extra attention at the next visit at no charge.",
                       "**Dogs.** Please keep dogs inside or in a separate area during service. Our technicians will not enter a yard with a dog they are unsure about, and that "
                       "counts as a lockout. You are responsible for any injury caused by your animals.",
                       "We close gates behind us. You remain responsible for pool safety barriers, gate latches, alarms and covers.",
                       "Keep the equipment pad accessible and clear of storage, plants and debris so we can service it."]),
          ("h2", "7. Missed visits, weather and holidays"),
          ("bullets", ["We service in light rain. In lightning, heavy rain, high wind or other unsafe conditions we may do a chemical-only visit or skip and return on the "
                       "next scheduled day. There is no credit for a weather skip: chemicals still get balanced and the route continues.",
                       "**Holidays:** we do not run routes on [LIST HOLIDAYS]. That week's visit is combined with the visit before or after it.",
                       "If we miss a visit for our own reasons, we make it up within [3] business days or credit that visit on your next invoice.",
                       "**Water level.** If the water is below the skimmer we cannot run the equipment safely. Keeping the pool filled is your responsibility. We can start "
                       "the hose for you but cannot stay to turn it off, and we are not responsible for overflow or a pump that runs dry between visits.",
                       "**Vacation.** We do not pause pool service while you are away; the water still needs care. You may switch to chemical-only for that period with [7] days' notice."]),
          ("h2", "8. Water clarity, green pools and surfaces"),
          ("p", "Normal service keeps a properly working, properly filled pool clear. We cannot guarantee water clarity when any of the following apply, because they are outside our control:"),
          ("bullets", ["The pump, filter, cleaner, timer or salt cell is not working, is undersized for the pool, or the run time is cut below what we recommend ([8–10] hours a day in summer).",
                       "The water level is not maintained, the filter is past its service life, or the pool has high phosphates, metals or fill-water problems.",
                       "Extreme heat, heavy rain, heavy bather load, pets in the pool, or fertilizer and landscaping runoff.",
                       "You or someone else adds chemicals or changes equipment settings between visits."]),
          ("p", "If the pool turns green or cloudy for one of those reasons, recovery is a separate charge: $[GREEN POOL RATE] per extra visit plus chemicals, "
                "and we will tell you in writing what we recommend before we start. We are not responsible for staining, scaling, etching or plaster and tile damage caused by "
                "aging surfaces, fill water, or chemistry we did not control."),
          ]
    b += rate_change(9)
    b += payment(10, "**Billing.** Your monthly rate is billed [on the 1st of each month in advance / at the end of each month] and is due [on receipt / within 10 days]. "
                     "Chemicals, repairs and extras appear as separate lines on the same invoice.")
    b += [("h2", "11. Term, auto-renewal and cancellation"),
          ("bullets", ["This Agreement starts on the start date above and continues **month to month**. It renews automatically each month until either of us cancels.",
                       "**Cancelling.** Either party may cancel with **[30] days' written notice** (text or email is fine). We will service through the end of the notice period "
                       "and bill for those visits. Any prepaid amount for visits after the end date is refunded or credited.",
                       "[Optional initial term: The first [12] months are a minimum term. If you cancel early, the start-up discount of $[X] is re-billed / an early-cancellation "
                       "fee of $[X] applies. Delete this bullet if you do not use minimum terms.]",
                       "**Selling the home.** Let us know before closing. This Agreement does not transfer to a new owner without their signature.",
                       "**We may end service immediately** for non-payment over [30] days, unsafe conditions, threats or abuse toward our staff, or repeated lockouts."])]
    b += liability(12, ["**Pool-specific.** We are not responsible for wear items (o-rings, gaskets, cleaner tires and hoses, gauges, laterals, salt cells), aging plaster, tile or "
                        "coping, or equipment failures we did not cause. We are not responsible for injury to swimmers, water quality between visits, or use of the pool. "
                        "Keep swimmers out of the water after a treatment for as long as our service note says."])
    b += photos(13, "of the pool and equipment at each visit")
    b += disputes(14)
    b += general(15)
    b += [("sig",), ("pagebreak",),
          ("h1", "Attachment A – Pool and equipment details"),
          ("p", "Fill this in at the first visit. It helps any technician service the pool correctly and settles what was already there."),
          ("table", ["Item", "Details"],
           [["Pump", "[BRAND / MODEL / HP]  ☐ single speed  ☐ variable speed"],
            ["Filter", "☐ Cartridge  ☐ DE  ☐ Sand   [BRAND / MODEL]   Clean pressure: [__] psi"],
            ["Sanitizer", "☐ Chlorine (tabs/liquid)  ☐ Salt system [BRAND / MODEL]  ☐ Other: [____]"],
            ["Automatic cleaner", "☐ Suction  ☐ Pressure  ☐ Robotic  ☐ None   [BRAND / MODEL]"],
            ["Heater / automation", "[BRAND / MODEL]   Run time set to: [__] hours/day"],
            ["Water features / spa", "[DESCRIBE]"],
            ["Known issues at start", "[LEAKS, CRACKS, STAINS, NOISY PUMP, ETC. – WITH PHOTOS ON FILE]"],
            ["Access", "Gate code: [____]   Dogs: [____]   Equipment location: [____]"]], [2.0, 4.5])]
    return b


# ------------------------------------------------------------------- LAWN --
def lawn_agreement() -> list:
    b = [("legal",)]
    b += parties("Recurring Lawn and Landscape Maintenance Agreement",
                 ["Approximate lawn area: [SQ FT / ACRES]. Fenced back yard: [YES / NO]. Service starts on **[START DATE]**."])
    b += [("h2", "1. Service plan and frequency"),
          ("table", ["Season", "Frequency", "Rate"],
           [["Growing season: [MARCH] through [OCTOBER]", "☐ Weekly    ☐ Every other week", "$[RATE] per visit  /  $[RATE] per month"],
            ["Off season: [NOVEMBER] through [FEBRUARY]", "☐ Every other week  ☐ Monthly  ☐ No service", "$[RATE] per visit  /  $[RATE] per month"]], [2.6, 2.4, 1.5]),
          ("p", "Your service day is **[DAY OF WEEK]**. Rain and holidays can push the route by a day or two; we will text you when that happens."),
          ("p", "**If you are on a flat monthly rate:** it is the yearly cost of the plan divided into 12 equal payments. You pay the same in a short winter month as in a "
                "five-visit summer month. If you cancel mid-year, we true up: visits completed at the per-visit rate minus what you have paid, either as a final bill or a refund."),
          ("h2", "2. What we do at every visit"),
          ("bullets", ["Mow all turf areas at the height we recommend for your grass type ([3–4] inches for most warm- and cool-season lawns), alternating pattern when possible.",
                       "String-trim around trees, beds, fences, posts and anything the mower cannot reach.",
                       "Edge sidewalks, driveway and curbs [every visit / every other visit].",
                       "Blow clippings and debris off driveways, walks, patios and the pool deck.",
                       "Clippings are ☐ mulched back into the lawn (recommended)  ☐ bagged and hauled away for $[X] per visit.",
                       "Close gates behind us and report anything we notice: broken sprinkler heads, fungus, grubs, dead patches, pest activity.",
                       "Send a quick completion note or photo when we are done."]),
          ("h2", "3. What is not included"),
          ("p", "Available as an add-on or under a separate quote. Check the ones you want to include:"),
          ("table", ["Add-on", "Frequency", "Price"],
           [["☐ Shrub and hedge trimming", "[MONTHLY / QUARTERLY]", "$[X] per visit"],
            ["☐ Bed weeding and pre-emergent", "[EVERY VISIT / MONTHLY]", "$[X] per visit"],
            ["☐ Fertilization and weed control program", "[X] applications per year", "$[X] per application"],
            ["☐ Mulch installation", "[SPRING / FALL]", "$[X] per yard installed"],
            ["☐ Leaf removal (beyond light blowing)", "[FALL, AS NEEDED]", "$[X] per hour, [2] hour minimum"],
            ["☐ Irrigation check and head adjustment", "[MONTHLY / SEASONAL]", "$[X]"]], [2.8, 2.2, 1.5]),
          ("p", "Never included: tree work above [8] feet, storm cleanup, irrigation repair, hauling of items we did not generate, pressure washing, dog-waste cleanup "
                "(see section 5), and any pesticide or fertilizer application unless we are licensed for it and it is listed above."),
          ("h2", "4. Your property and things we need to know about"),
          ("bullets", ["**Mark hidden items.** Sprinkler heads, drip lines, invisible-fence wire, low-voltage lighting, cable and irrigation valves near the surface, and stepping "
                       "stones in tall grass. We are careful, but we are not responsible for damage to unmarked or hidden items, or to sprinkler heads that do not fully retract.",
                       "**Pick up the yard.** Toys, hoses, furniture, bowls and tools. We mow around what we find. We do not move heavy items, and we are not responsible for "
                       "items left in the grass that are hit by a mower.",
                       "**Debris and rocks.** Mowers throw what they hit. Keep vehicles off the lawn edge on service day. Tell us about gravel or rock areas near turf.",
                       "**Turf health.** We mow the right way, but we do not control weeds, disease, drought, shade, grubs, pets, foot traffic or watering. We will tell you what "
                       "we see and what we recommend; results depend on the whole program, not just mowing.",
                       "**Wet ground.** If the ground is soaked we may skip or delay to avoid ruts; that is a judgement call we make for the health of your lawn."]),
          ("h2", "5. Access, dogs and dog waste"),
          ("bullets", ["Please leave gates unlocked on service day or give us the code: [GATE CODE]. If we cannot get in, we service the front only and the visit counts as completed.",
                       "Keep dogs inside during service. Our crew will not enter a yard with a loose dog. You are responsible for injuries caused by your animals.",
                       "**Dog waste.** Please pick up before service day. If the yard has not been picked up we will ☐ mow around it  ☐ skip the back lawn  ☐ pick up and add $[X]. "
                       "Repeated heavy waste can lead us to end service."]),
          ("h2", "6. Weather, holidays and skipped visits"),
          ("bullets", ["Rain delays push the route, they do not cancel it. We catch up within [2] business days, sometimes on a Saturday.",
                       "In a drought or dormant period the grass may not need cutting. We will still come to check, edge and blow, or skip the visit and tell you. "
                       "Per-visit customers are not billed for a skipped visit; flat-rate customers pay the same monthly amount because it already averages the year.",
                       "**Holidays:** no routes on [LIST HOLIDAYS]; that visit moves to the next day or is combined with the next visit.",
                       "If we miss a visit for our own reasons we make it up within [3] business days or credit it."])]
    b += rate_change(7)
    b += payment(8, "**Billing.** ☐ Per visit, billed [weekly / at month end] and due [on receipt].  ☐ Flat monthly rate billed on the [1st] in advance.")
    b += [("h2", "9. Term, auto-renewal and cancellation"),
          ("bullets", ["This Agreement runs from the start date through [DECEMBER 31] and **renews automatically each season** unless either of us cancels.",
                       "Either party may cancel with **[14] days' written notice** (text or email is fine). Flat-rate customers get the true-up described in section 1.",
                       "**Pauses.** You can pause service for up to [4] weeks a year with [7] days' notice. Longer pauses count as a cancellation and your route slot may be filled.",
                       "**Selling the home.** Let us know before closing; this Agreement does not transfer without the new owner's signature.",
                       "We may end service immediately for non-payment over [30] days, unsafe conditions, threats or abuse toward our crew, or repeated lockouts."])]
    b += liability(10, ["**Lawn-specific.** We are not responsible for damage to unmarked sprinkler heads, drip lines, wires or lighting; for items left in the grass; for "
                        "chipped paint or windows from debris hidden in the turf; or for the health of plants and turf affected by weather, pests, disease or watering.",
                        "**Chemicals.** Any fertilizer, herbicide or insecticide we apply is applied by a [licensed applicator, license #[____]] per the label. Keep children and "
                        "pets off treated areas until dry, and tell us about ponds, vegetable gardens and sensitivities."])
    b += photos(11, "of the lawn and any issues we find at each visit")
    b += disputes(12)
    b += general(13)
    b += [("sig",), ("pagebreak",),
          ("h1", "Attachment A – Property notes"),
          ("table", ["Item", "Details"],
           [["Grass type", "[BERMUDA / ST. AUGUSTINE / ZOYSIA / FESCUE / BLUEGRASS / OTHER]   Mow height: [__] in."],
            ["Irrigation", "☐ None  ☐ Sprinklers  ☐ Drip   Controller location: [____]   Known issues: [____]"],
            ["Hidden items marked", "☐ Sprinkler heads  ☐ Invisible fence  ☐ Lighting  ☐ Cables   Notes: [____]"],
            ["Areas to skip / special care", "[VEGETABLE BEDS, NEW SOD, WILDFLOWER AREA, ETC.]"],
            ["Access", "Gate code: [____]   Dogs: [____]   Parking: [____]"],
            ["Known damage at start", "[CRACKED PAVERS, BROKEN HEADS, BARE SPOTS – PHOTOS ON FILE]"]], [2.0, 4.5])]
    return b


# --------------------------------------------------------------- CLEANING --
def cleaning_agreement() -> list:
    b = [("legal",)]
    b += parties("Recurring House Cleaning Agreement",
                 ["Home: [BEDROOMS] bedrooms, [BATHROOMS] bathrooms, about [SQ FT] sq ft, [1 / 2] stories. Service starts on **[START DATE]**."])
    b += [("h2", "1. Service plan"),
          ("table", ["Plan", "Price"],
           [["☐ Initial deep clean (first visit; brings the home up to maintenance level)", "$[INITIAL CLEAN PRICE]"],
            ["☐ Weekly recurring clean", "$[PRICE] per visit"],
            ["☐ Every-other-week recurring clean", "$[PRICE] per visit"],
            ["☐ Every 4 weeks recurring clean", "$[PRICE] per visit"]], [4.7, 1.8]),
          ("p", "Your service day is **[DAY OF WEEK]** with an arrival window of **[8:00–10:00 AM]**. A team of [1–2] cleaners will take about [2–3] hours. Team members may change; "
                "everyone is trained the same way and background-checked."),
          ("p", "Recurring prices assume the home is cleaned at the chosen frequency. If you skip more than [2] visits in a row, the next visit is priced as an initial clean."),
          ("h2", "2. What we do at every visit"),
          ("table", ["Area", "Every visit"],
           [["Kitchen", "Counters and backsplash wiped; outside of appliances; sink scrubbed; stovetop; microwave inside and out; cabinet fronts spot-cleaned; floor vacuumed and mopped; trash out."],
            ["Bathrooms", "Toilets, showers, tubs and sinks scrubbed; mirrors; counters; fixtures shined; floor vacuumed and mopped; trash out; towels straightened."],
            ["Bedrooms and living areas", "Dust reachable surfaces, furniture, sills and decor; beds made (sheets changed if left out); floors vacuumed and mopped; cobwebs; light switches and door handles wiped."],
            ["Rotating detail", "One of these each visit in rotation: baseboards, ceiling fans, door frames, window sills, cabinet fronts. Tell us if you want a different rotation."]], [1.8, 4.7]),
          ("h2", "3. What is not included"),
          ("p", "Add-ons by request (priced on your invoice): ☐ inside oven $[X]  ☐ inside fridge $[X]  ☐ interior windows $[X]  ☐ blinds detailed $[X]  ☐ laundry (wash/fold) $[X]  "
                "☐ dishes beyond a light load $[X]  ☐ inside cabinets $[X]  ☐ garage or patio $[X]."),
          ("p", "Not offered: biohazards (blood, bodily fluids, mold, rodent droppings), pet accidents and litter boxes, hoarding conditions, post-construction dust, "
                "exterior windows, anything higher than we can reach from a [2]-step stool, moving furniture or appliances over [35] lb, and organizing or decluttering."),
          ("h2", "4. Getting the home ready"),
          ("bullets", ["Please pick up clothes, toys and papers so we can clean surfaces and floors. If a room is too cluttered to clean we will clean around it or, with "
                       "your OK by text, spend extra time at $[X] per hour.",
                       "Put away cash, jewelry, medications, firearms and anything irreplaceable. Our team is trusted and insured, but this protects everyone.",
                       "Tell us about surfaces that need special care (marble, unsealed stone, oiled wood, antiques) so we use the right products.",
                       "**Supplies.** We bring our own supplies and equipment. If you want us to use your products or vacuum, say so in writing; we will, but we are not "
                       "responsible for results or damage from products we did not choose.",
                       "If someone in the home has a contagious illness, please reschedule; it protects our team and our other customers."]),
          ("h2", "5. Access, alarms, keys and pets"),
          ("bullets", ["How we get in: ☐ someone home  ☐ key on file  ☐ lockbox [CODE]  ☐ garage/door code [CODE]  ☐ smart lock. Alarm code: [CODE]. We keep keys and codes "
                       "coded and locked up; nothing with your address is attached to a key.",
                       "**Lockout.** If we arrive and cannot get in, or are turned away, a lockout fee of $[50% OF THE VISIT PRICE] applies, because that time was reserved for you.",
                       "**Pets.** Friendly pets are welcome. Please secure pets that are anxious or protective. We do not clean up pet waste or accidents.",
                       "We set the alarm and lock up when we leave unless you tell us otherwise."]),
          ("h2", "6. Reschedules, cancellations and holidays"),
          ("bullets", ["Give us at least **[48] hours'** notice to skip or move a visit. Less notice than that is charged $[50% OF THE VISIT PRICE].",
                       "We may need to move a visit for severe weather, illness or emergencies; we will offer the next available day and never charge for our reschedule.",
                       "**Holidays:** no service on [LIST HOLIDAYS]; we will offer another day that week."]),
          ("h2", "7. Breakage, damage and our guarantee"),
          ("bullets", ["We treat your home with care. If we break or damage something, we will tell you the same day, note it in our report, and repair or replace it "
                       "up to $[X] per item directly or through our insurance.",
                       "We are not responsible for items that were already damaged, unstable, improperly hung or mounted, or for irreplaceable items that were not put away "
                       "or pointed out to us. Please tell us about anything fragile or sentimental.",
                       "**Our guarantee.** If something was missed, tell us within **[24] hours** with a photo and we will come back and re-clean that area at no charge. "
                       "We do not give refunds for a visit once it is complete, but we will always make it right."]),
          ("h2", "8. Working with our team"),
          ("bullets", ["Tips are never expected. If you leave one, 100% goes to the team that cleaned your home.",
                       "Please give instructions through the office (call/text [OFFICE PHONE]) so they reach every team and are on your file.",
                       "**Hiring our staff.** We invest heavily in training and screening. If you hire one of our cleaners directly, or through someone else, within [12] months "
                       "of their last visit, you agree to pay a placement fee of $[2,500]. [Optional – ask your attorney whether this is enforceable where you are.]"])]
    b += rate_change(9)
    b += payment(10, "**Billing.** Each visit is charged to the card on file [the day of service / the day after service]. Add-ons and extra time appear as separate lines.")
    b += [("h2", "11. Term and cancellation"),
          ("bullets", ["This Agreement continues **visit to visit** and renews automatically until either of us cancels.",
                       "Either party may cancel with **[14] days' written notice** (text or email is fine). No cancellation fees.",
                       "If you cancel within [30] days of an initial deep clean priced at a recurring discount, the difference to the standard initial-clean price ($[X]) is billed.",
                       "We may end service immediately for non-payment, unsafe or unsanitary conditions, or disrespect toward our team."])]
    b += liability(12, ["**Home-specific.** We are not responsible for damage from products you asked us to use, for wear on aged finishes (worn floor finishes, loose grout, "
                        "faded paint) that shows once dirt is removed, or for pre-existing scratches and chips. Please tell us about any surface with a history of problems."])
    b += photos(13, "of finished rooms and anything unusual we find", sensitive=True)
    b += disputes(14)
    b += general(15)
    b += [("sig",)]
    return b


# ------------------------------------------------------------------- PEST --
def pest_agreement() -> list:
    b = [("legal",)]
    b += parties("Recurring Pest Control Service Agreement",
                 ["Structure: [HOME / TOWNHOME / DUPLEX], about [SQ FT] sq ft, [1 / 2] stories, [CRAWLSPACE / SLAB / BASEMENT]. Service starts on **[START DATE]**. "
                  "[COMPANY NAME] is licensed by [STATE AGENCY], license #[LICENSE NUMBER]."])
    b += [("h2", "1. Service plan"),
          ("table", ["Service", "When", "Price"],
           [["Initial service (interior + exterior, heavier treatment to knock down activity)", "[START DATE]", "$[INITIAL PRICE]"],
            ["☐ Quarterly service   ☐ Every other month   ☐ Monthly", "Every [90] days, starting [MONTH]", "$[RECURRING PRICE] per visit"],
            ["☐ Rodent exterior bait stations ([X] stations)", "Checked every visit", "$[X] per visit"],
            ["☐ Mosquito treatment", "Monthly, [APRIL–OCTOBER]", "$[X] per treatment"]], [3.4, 1.6, 1.5]),
          ("p", "We will text you [2] days before each scheduled visit. You do not need to be home for exterior service."),
          ("h2", "2. Covered pests"),
          ("table", ["Covered by this plan", "Not covered (separate quote)"],
           [["Ants (common household), cockroaches (American, Oriental, smokybrown), spiders, crickets, silverfish, earwigs, centipedes and millipedes, pill bugs, "
             "paper wasps and hornets within [12] feet of the ground, and [mice and rats – exterior baiting, if selected above].",
             "Termites and other wood-destroying insects, bed bugs, fleas and ticks, German cockroaches, carpenter ants and carpenter bees, honey bees, stored-product and "
             "pantry pests, birds, bats, wildlife, mosquitoes (unless selected), and any pest not listed at left."]], [3.25, 3.25]),
          ("p", "If we find a pest that is not covered we will tell you and give you a separate quote. Treating it is your choice."),
          ("h2", "3. What we do at each visit"),
          ("bullets", ["Treat the exterior perimeter of the foundation, entry points, door and window frames, weep holes and utility penetrations.",
                       "Remove reachable webs and wasp nests from eaves, soffits, porches and around doors.",
                       "Apply granular or bait products in mulch, turf edges and harborage areas as needed.",
                       "Interior: treat baseboards, kitchen and bath plumbing voids and entry points at the initial visit and any time you ask (see section 5).",
                       "Check and refill bait stations if you have that service.",
                       "Leave or send a service ticket listing what we found, what we did, and every product used (name, EPA registration number and rate)."]),
          ("h2", "4. Our warranty: free re-treats between visits"),
          ("bullets", ["If a **covered pest** comes back between scheduled visits, call or text us. We will come back and re-treat at **no charge** within [3] business days.",
                       "The warranty applies as long as your account is current, you keep the regular schedule, you give us access when we ask for it, and you follow the "
                       "prep and sanitation recommendations we leave in writing (for example fixing a moisture problem or removing a harborage area).",
                       "The warranty does not cover pests that are not listed, does not promise a home with zero insects ever, and ends when the Agreement ends.",
                       "Some pests (for example large ant colonies or rodents) take more than one visit to control. We will explain what to expect at the first visit."]),
          ("h2", "5. Interior access"),
          ("bullets", ["Interior treatment is included at the initial visit and on request at any regular visit. Just tell us when we send the reminder text.",
                       "If we cannot get inside for [2] requested interior visits in a row, the warranty for interior activity is limited until we can treat inside.",
                       "Someone [18] or older must be home for interior service unless you have given us written permission to enter with a key, code or lockbox: [ACCESS DETAILS]."]),
          ("h2", "6. Getting ready and staying safe"),
          ("bullets", ["Before we arrive: pick up pet food and water bowls, cover or turn off aquariums and terrariums, put away children's toys near the foundation, and "
                       "move items away from interior baseboards you want treated.",
                       "Keep children and pets off treated surfaces until they are dry, usually [30–60] minutes. Our ticket will tell you if a longer re-entry time applies.",
                       "**Tell us** about anyone in the home who is pregnant, has asthma or allergies, or is chemically sensitive, and about beehives, ponds, vegetable gardens "
                       "and organic areas. We will adjust products and placement.",
                       "Every product we use is EPA-registered and applied according to its label by a [licensed / registered] technician. Labels and Safety Data Sheets are "
                       "available on request or at [WEBSITE / LINK].",
                       "We do not treat the exterior in rain, high wind or freezing conditions. We will reschedule and let you know."]),
          ("h2", "7. What we need from you"),
          ("bullets", ["Fix conditions that attract pests when we point them out: leaks, standing water, gaps around doors, wood-to-soil contact, overflowing trash, pet food left out.",
                       "Do not apply your own pesticides on top of ours without telling us; it can make ours less effective and it makes it hard to know what worked.",
                       "Let us know about any new activity as soon as you see it. Early calls are cheaper for both of us."])]
    b += rate_change(8)
    b += payment(9, "**Billing.** The initial service is due at the time of service. Recurring visits are charged to the card on file the day of service, or invoiced due [on receipt].")
    b += [("h2", "10. Term, auto-renewal and cancellation"),
          ("bullets", ["The initial term is **[12] months** from the start date (the initial service plus [4] quarterly visits). After that, the Agreement **renews automatically "
                       "month to month** at the then-current rate until either of us cancels.",
                       "After the initial term either party may cancel with **[30] days' written notice** (text or email is fine).",
                       "**Cancelling during the initial term.** The initial service is discounted because it is the start of a program. If you cancel before the initial term "
                       "ends, the difference between the discounted initial price and our standard one-time price of $[X] is due, and the warranty ends.",
                       "If you move, we can transfer the remaining term to your new home in our service area, or you may cancel as above.",
                       "We may end service immediately for non-payment over [30] days, unsafe conditions, threats or abuse toward our staff, or if you refuse to correct "
                       "conditions that make control impossible."])]
    b += liability(11, ["**Pest-specific.** We are not responsible for damage caused by pests (for example rodents chewing wiring, or insect damage to wood or fabric), "
                        "for structural repairs, or for pests that are not covered. We do not inspect for or warrant against termites or wood-destroying insects under this Agreement."])
    b += photos(12, "of pest activity, conditions we find, and treated areas at each visit")
    b += disputes(13)
    b += general(14, ["This Agreement includes the service ticket we leave at each visit and any written recommendations we give you."])
    b += [("sig",)]
    return b


# ---------------------------------------------------------------- ONE-TIME --
def one_time_agreement() -> list:
    b = [("legal",)]
    b += parties("One-Time Job Agreement",
                 ["Job date: **[JOB DATE]** (rain date [RAIN DATE]). Quote #[QUOTE NUMBER] dated [QUOTE DATE] is attached and part of this Agreement."])
    b += [("h2", "1. Scope of work"),
          ("p", "We will do exactly what is listed here. Anything not listed is not included, even if it seems related. Check what applies and describe it:"),
          ("table", ["Area or item", "Method", "Notes / approx. size", "Price"],
           [["☐ House exterior siding: [VINYL / BRICK / STUCCO / HARDIE / WOOD]", "☐ Soft wash  ☐ Pressure wash", "[SQ FT / STORIES]", "$[X]"],
            ["☐ Driveway", "☐ Surface cleaner  ☐ Pressure wash", "[SQ FT]  ☐ Sealed", "$[X]"],
            ["☐ Walkways, porch, patio", "☐ Surface cleaner  ☐ Pressure wash", "[SQ FT]", "$[X]"],
            ["☐ Deck or fence: [WOOD / COMPOSITE / VINYL]", "☐ Low pressure  ☐ Clean + [SEAL / STAIN]", "[LINEAR FT / SQ FT]", "$[X]"],
            ["☐ Roof", "☐ Soft wash only (no pressure)", "[SHINGLE / TILE / METAL]", "$[X]"],
            ["☐ Gutters: exterior brightening / interior clean-out", "☐ Exterior  ☐ Interior", "[LINEAR FT]", "$[X]"],
            ["☐ Other: [DESCRIBE – E.G., WINDOW CLEANING, RUST REMOVAL, GUM REMOVAL]", "[METHOD]", "[SIZE]", "$[X]"],
            ["", "", "**Total**", "**$[TOTAL]**"]], [2.5, 1.6, 1.4, 1.0]),
          ("h2", "2. Price, deposit and payment"),
          ("bullets", ["Total price: **$[TOTAL]**, including materials and disposal unless noted. Sales tax [is included / is added] where applicable.",
                       "**Deposit:** $[DEPOSIT / 25%] is due at booking to hold your date. It is refundable if you cancel at least [48] hours before the job; otherwise it covers our lost day.",
                       "**Balance** is due on completion the same day by card, check, cash or bank transfer. A [3]% fee applies to card payments [where allowed].",
                       "Invoices unpaid after [7] days may be charged a late fee of $[25] or [1.5]% per month, whichever is greater, where allowed by law.",
                       "This quote is good for [30] days from the quote date."]),
          ("h2", "3. Change orders"),
          ("p", "If you want more done while we are there, or we find something that changes the job (for example a second story that was not in the quote, or heavy oxidation that "
                "needs a second pass), we will price it and get your OK **by text or email before we do it**. Approved change orders are added to the final invoice. "
                "We will never add a charge you did not approve in writing."),
          ("h2", "4. Scheduling and weather"),
          ("bullets", ["We will arrive between [ARRIVAL WINDOW]. The job should take about [X] hours; you do not need to be home if we have access and water.",
                       "We do not work in lightning, high wind, freezing temperatures, or heavy rain that would affect results. We will move to the rain date or the next open day.",
                       "If you need to reschedule, give us [24] hours' notice. Less notice than that, or a lockout when we arrive, is charged $[TRIP FEE]."]),
          ("h2", "5. Getting ready (customer checklist)"),
          ("checks", ["Close and latch all windows and doors. Tell us about any window or door that leaks or does not seal.",
                      "Move vehicles out of the driveway and away from the house.",
                      "Remove furniture, grills, planters, mats, decorations, hoses and anything on the surfaces being cleaned. We can move light items for $[X].",
                      "Keep pets and children inside during the job and until surfaces are dry.",
                      "Turn off irrigation for the day and cover or tell us about exterior outlets, doorbell cameras, speakers and lights.",
                      "Tell us about loose siding, rotten wood, peeling paint, cracked mortar, loose shingles or anything you already know is fragile.",
                      "Provide working exterior water spigots and, if needed, an exterior power outlet. [We bring our own water: YES / NO.]"]),
          ("h2", "6. Surface risks: please read before signing"),
          ("p", "We inspect before we start and use the lowest pressure that gets the job done. Even so, some conditions cannot be seen until cleaning begins and are not caused by the wash. "
                "By signing you acknowledge these:"),
          ("bullets", ["**Oxidation.** Vinyl, aluminum and painted surfaces develop a chalky oxidized layer over time. Cleaning can leave streaks, stripes or a blotchy \"clean\" look where "
                       "oxidation was heavier. That is the surface, not the wash; the fix is restoration or paint, which is not included.",
                       "**Mortar, brick and stone.** Old or soft mortar can lose sand and loose brick faces can flake under any cleaning. We cannot restore mortar that was already failing.",
                       "**Wood.** Old decks and fences can show raised grain (\"furring\"), loose boards, popped nails and lifted stain. Sealing or staining afterward is strongly recommended.",
                       "**Paint.** Loose, peeling or failing paint will come off. Homes built before 1978 may have lead paint; we will not pressure wash surfaces we suspect contain lead paint.",
                       "**Windows and seals.** We keep pressure off glass, but older windows with failed seals or clogged weep holes can let water in. Screens should be removed before we arrive.",
                       "**Stains that may not come out.** Rust, oil, tannin (leaf and berry), battery acid, efflorescence, tire marks, artillery fungus and paint may lighten but not "
                       "disappear. Rust and oil treatments are add-ons and results vary.",
                       "**Concrete.** Cleaning reveals pre-existing cracks, patches and aggregate. Previously sealed concrete may show a pattern where the sealer has worn.",
                       "**Roofs.** Soft washing removes algae streaks right away; moss and lichen die and release over several weeks of weather. We only walk on a roof when it is safe to.",
                       "**Plants.** We wet down and rinse plants and use detergents chosen to be plant-safe, but sensitive plants may show some leaf spotting. Move potted plants away.",
                       "**Outlets, fixtures and electronics.** We cover what we can, but water can reach light fixtures, outlets and cameras. Let them dry before use."]),
          ("h2", "7. Photos"),
          ("p", "We take photos **before, during and after** every job. Before photos document existing damage and stains; after photos confirm the work. You will receive a link "
                "or text with the photos when we are done. They are also our record if there is ever a question about the job."),
          ("checks", ["**Yes**, you may use before-and-after photos of the work (not my name or address) on your website and social media.",
                      "**No**, keep photos for job records only."]),
          ("h2", "8. Completion and acceptance"),
          ("bullets", ["If you are home we will walk the job with you before we leave. If not, we will text the after photos.",
                       "Look the job over and tell us about any concern within **[48] hours**. If something on our list was missed we will come back and take care of it at no charge.",
                       "Results are judged against the surface conditions above, not against new construction. We promise our best work, not a new surface."])]
    b += liability(9, ["**Job-specific.** We are not responsible for the surface conditions listed in section 6, for water intrusion through pre-existing gaps, for damage to items you "
                       "were asked to move or tell us about, or for plants that were not disclosed as sensitive."])
    b += disputes(10)
    b += general(11)
    b += [("sig",)]
    return b


# ------------------------------------------------------- CHANGE / CANCEL --
def change_form() -> list:
    return [("legal",),
            ("p", "Use this form to change, pause or cancel your service. Fill in what applies and text or email it to [OFFICE PHONE / EMAIL]. We will confirm in writing within "
                  "[2] business days; nothing changes until we do."),
            ("h2", "Customer"),
            ("fill", "Name"), ("fill", "Service address"), ("fill", "Phone / email"), ("fill", "Current plan and service day"),
            ("h2", "What would you like to do? (check all that apply)"),
            ("checks", ["**Change frequency** to: ☐ weekly  ☐ every other week  ☐ every 4 weeks  ☐ monthly  ☐ other: __________",
                        "**Add a service:** ______________________________________________",
                        "**Remove a service:** ___________________________________________",
                        "**Change service day** to: ____________________ (we will confirm what is available on your route)",
                        "**Pause / vacation hold** from ____________ to ____________ (pool service switches to chemical-only rather than pausing)",
                        "**Update payment method** (we will send a secure link; do not write card numbers on this form)",
                        "**Change of address or contact details:** _______________________________",
                        "**Cancel service** – last visit date requested: ____________"]),
            ("fill", "Requested effective date"),
            ("h2", "If you are cancelling"),
            ("p", "We are sorry to see you go. Your answer helps us improve and is optional."),
            ("checks", ["Moving or selling the home", "Cost / budget", "Switching to another company", "Going to do it myself", "Quality or reliability concern (please tell us what happened): ___________________",
                        "Seasonal / no longer needed", "Other: ___________________"]),
            ("p", "**Before your last visit:** ☐ return any company equipment (bait stations, timers, keys)   ☐ we will return your keys or lockbox codes   ☐ final invoice, including any "
                  "balance and any early-cancellation terms in your Agreement, will be sent by [EMAIL / TEXT]."),
            ("p", "I understand the notice period in my Service Agreement ([14 / 30] days) still applies, and that visits during the notice period are billed as usual."),
            ("fill", "Customer signature"), ("fill", "Date"),
            ("h2", "Office use"),
            ("table", ["Step", "Done by / date"],
             [["Confirmation sent to customer", ""], ["Route and schedule updated", ""], ["Billing / autopay updated", ""], ["Final invoice sent (if cancelling)", ""],
              ["Keys, codes and equipment returned", ""], ["Reason logged for tracking", ""]], [3.5, 3.0])]


# -------------------------------------------------------------- INTAKE --
def intake_form() -> list:
    return [("legal",),
            ("p", "This form gives our technicians what they need to service your property safely and correctly. Everything on it is kept confidential and used only for your service. "
                  "Fill in what applies; skip what does not."),
            ("h2", "1. Contact"),
            ("table", ["Field", "Your answer"],
             [["Name(s)", ""], ["Service address", ""], ["Billing address (if different)", ""], ["Mobile phone", ""], ["Email", ""],
              ["Best way to reach you", "☐ Text   ☐ Email   ☐ Call"], ["Emergency / alternate contact", "Name: ____________  Phone: ____________"],
              ["How did you hear about us?", "☐ Google  ☐ Referral from: ________  ☐ Social media  ☐ Truck / yard sign  ☐ Nextdoor  ☐ Other: ________"]], [2.3, 4.2]),
            ("h2", "2. Schedule"),
            ("table", ["Field", "Your answer"],
             [["Preferred service day", "☐ Mon  ☐ Tue  ☐ Wed  ☐ Thu  ☐ Fri   (we will confirm what your route allows)"],
              ["Preferred time window", "☐ Morning  ☐ Afternoon  ☐ No preference"], ["Days or times we should never come", ""],
              ["Do we need someone home?", "☐ No  ☐ Yes, because: ________"]], [2.3, 4.2]),
            ("h2", "3. Access"),
            ("table", ["Field", "Your answer"],
             [["Gate", "☐ None  ☐ Unlocked on service day  ☐ Code: ________  ☐ Padlock – key/combination: ________"],
              ["Key / lockbox", "☐ Not needed  ☐ Lockbox code: ________  ☐ Key provided (we tag keys by number only, never by address)"],
              ["Garage / door code", "________            Smart lock or app: ☐ Yes – details: ________"],
              ["Alarm", "☐ None  ☐ Code: ________   Panel location: ________   Alarm company / password: ________"],
              ["Parking instructions", ""], ["Equipment / utility location", "Pool equipment, irrigation controller, breaker panel, water shut-off: ________"]], [2.3, 4.2]),
            ("h2", "4. Pets"),
            ("table", ["Field", "Your answer"],
             [["Dogs or other animals", "☐ None  ☐ Yes – name(s) / breed(s): ________"],
              ["Friendly with strangers?", "☐ Yes  ☐ Unsure  ☐ No – please keep inside on service day"],
              ["Where will they be during service?", "☐ Inside  ☐ Separate yard  ☐ Crated  ☐ With me"],
              ["Other pets we should know about (aquarium, birds, chickens, reptiles)", ""]], [2.3, 4.2]),
            ("h2", "5. Hazards and special instructions"),
            ("checks", ["Invisible fence, buried wires, shallow cables or drip lines (where): ________",
                        "Bees, wasps or other nests we should know about: ________",
                        "Steep slopes, loose pavers, uneven ground, low-hanging lines or trees: ________",
                        "Surveillance cameras on the property (so our team knows they are recorded)",
                        "Someone in the home who is pregnant, asthmatic, chemically sensitive, or elderly / young children",
                        "Vegetable garden, pond, beehive or organic area to protect: ________",
                        "Anything fragile, irreplaceable or off-limits: ________"]),
            ("fill", "Anything else we should know", 60),
            ("h2", "6. Service-specific details (fill in what applies)"),
            ("table", ["Service", "Details"],
             [["Pool / spa", "Type: ☐ Chlorine ☐ Salt   Filter: ☐ Cartridge ☐ DE ☐ Sand   Cleaner: ________   Known issues: ________"],
              ["Lawn / landscape", "Clippings: ☐ Mulch ☐ Bag   Irrigation controller location: ________   Areas to skip: ________"],
              ["House cleaning", "Products we should avoid / allergies: ________   Rooms to skip: ________   Where to find supplies if using yours: ________"],
              ["Pest control", "Pests seen and where: ________   Last treatment (who / when): ________   Interior access OK? ☐ Yes ☐ Exterior only"],
              ["Pressure washing", "Water spigots: ☐ Front ☐ Back ☐ Side   Exterior outlets: ☐ Yes ☐ No   Known leaks / loose siding: ________"]], [1.7, 4.8]),
            ("h2", "7. Autopay authorization"),
            ("p", "I authorize **[COMPANY NAME]** to charge the payment method I set up through your secure link for invoices as they come due under my Service Agreement. "
                  "I will get an emailed receipt for each charge. I can update or cancel this authorization in writing at any time; cancelling autopay does not cancel service. "
                  "**Do not write card or bank numbers on this form.**"),
            ("checks", ["I authorize autopay as described above.", "I prefer to pay each invoice manually and understand a paper-billing fee of $[X] [may / does not] apply."]),
            ("h2", "8. Photos and communication"),
            ("checks", ["I agree to receive service texts (arrival notices, reports, invoices). Message and data rates may apply; reply STOP to opt out.",
                        "You may use photos of the work (not my name or address) for marketing.  ☐ No, service records only."]),
            ("fill", "Customer signature"), ("fill", "Printed name"), ("fill", "Date")]


# --------------------------------------------------------------- HOW-TO --
P_C = ParagraphStyle("c", parent=P_BODY, fontSize=9.5, leading=12.5, spaceAfter=3)
P_CH1 = ParagraphStyle("ch1", parent=P_H1, fontSize=13, spaceBefore=8, spaceAfter=3)
P_CH2 = ParagraphStyle("ch2", parent=P_H2, fontSize=10.5, spaceBefore=5, spaceAfter=2)


def _ul(items):
    return ListFlowable([ListItem(P(x, P_C), leftIndent=12) for x in items], bulletType="bullet", start="•", leftIndent=12, bulletFontSize=8)


def howto_story() -> list:
    s = [Paragraph("How to Use These Agreements", P_TITLE),
         Paragraph("A two-page guide for owners who would rather be on the route than at a desk", P_SUB),
         P(f"<i>{escape(LEGAL)}</i>", P_SMALL),
         P("Which document to use when", P_CH1)]
    P_T = ParagraphStyle("pt", parent=P_C, fontSize=8.5, leading=10.5, spaceAfter=0)
    s.append(pdf_table(["Situation", "Use this file", "What it settles"], [[P(c, P_T) for c in r] for r in [
        ["Weekly / biweekly pool cleaning", "Recurring-Service-Agreement-Pool", "Chemical options, filter cleans, $150 pre-approved repairs, green pool, water level"],
        ["Mowing and landscape maintenance", "Recurring-Service-Agreement-Lawn-Landscape", "Seasonal frequency, flat-rate true-up, unmarked sprinkler heads, dog waste, add-ons"],
        ["Recurring house cleaning", "Recurring-Service-Agreement-House-Cleaning", "Room-by-room scope, lockout and 48-hour fees, breakage, non-solicitation"],
        ["Quarterly pest control", "Recurring-Service-Agreement-Pest-Control", "Covered vs. not covered, free re-treat warranty, 12-month term, recapture"],
        ["Pressure washing or any one-off", "One-Time-Job-Agreement", "Scope table, deposit, change orders by text, surface-risk disclosures, photos"],
        ["Change, pause or cancel", "Service-Change-and-Cancellation-Form", "Request in writing with an effective date and a reason"],
        ["Every new customer, before visit 1", "Customer-Intake-and-Access-Form", "Gate codes, dogs, alarm, hazards, preferred day, autopay and text consent"],
    ]], [1.55 * inch, 2.25 * inch, 2.7 * inch], font_size=8.5))
    s += [Spacer(1, 4),
          P("Filling them in", P_CH1),
          _ul(["Open the .docx in Word or Google Docs. Every <font backColor='#FFF3A0'>[YELLOW BRACKET]</font> is a decision you make once: fees, notice periods, what is included. "
               "Use Find (Ctrl+F) for \"[\" to catch any you missed.",
               "Delete any bullet that does not fit how you run things. A short agreement you actually follow beats a long one you do not.",
               "Save a clean master as a template (File → Save as Template, or a locked copy in Drive) and make a fresh copy per customer.",
               "Bracketed numbers are common starting points, not rules: $150 pre-approved repairs, 30 days' notice on rate changes, 48-hour reschedule window, $25 late fee."]),
          P("Getting signatures electronically for free", P_CH1),
          P("You never need to print. Free options at the time of writing (free plans change, so check current limits):", P_C),
          _ul(["<b>Your field-service software.</b> Jobber, Housecall Pro, ServiceTitan, Skimmer and most others attach a PDF to a quote and collect a signature on the customer's phone.",
               "<b>Free e-sign plans.</b> Dropbox Sign, SignWell, PandaDoc and Jotform Sign each allow a few documents a month free. Upload the PDF, drop signature and date fields, text the link.",
               "<b>Shared Google Doc / Word link</b> for low-risk forms such as intake and change requests.",
               "<b>Text or email acceptance.</b> Send the PDF and ask for a reply: \"I agree to the attached agreement, [name], [date]\". In the U.S. that is generally a valid "
               "electronic signature under the E-SIGN Act; the agreements say so, and you keep the message."]),
          P("Whatever you use, store the signed copy with the customer's record and text them a copy the same day.", P_SMALL),
          P("What to check for your state before you rely on these", P_CH1),
          P("These templates avoid state-specific law on purpose. An hour with a local attorney on the following points is usually enough:", P_C),
          _ul(["<b>Governing law and venue:</b> fill in your state and county in the disputes section.",
               "<b>Late fees and interest:</b> many states cap them on consumer accounts; $25 / 1.5% is common, not universal.",
               "<b>Auto-renewal:</b> a growing number of states require clear disclosure, a reminder before a term renews (the pest 12-month term especially) and an easy cancellation path.",
               "<b>Right to cancel:</b> contracts signed in the customer's home may need a 3-day cancellation notice above a set amount.",
               "<b>License numbers:</b> pest control and some lawn chemical work must show the applicator license on the agreement; some states require contractor license numbers on any home-improvement contract, which can include pressure washing or sealing.",
               "<b>Card surcharges, paper-billing fees, non-solicitation and early-cancellation fees:</b> allowed and enforceable in some states, not others. Keep them modest or drop them.",
               "<b>Sales tax on services</b> and <b>insurance limits:</b> match the placeholders to your state and your actual policy."]),
          P("Introducing agreements to existing customers", P_CH1),
          P("Operators who add agreements late get less pushback than they expect, as long as it does not feel like a surprise or a hidden price increase.", P_C),
          _ul(["<b>Give a reason customers like:</b> \"We're putting our service in writing so you always know exactly what's included and what you'll be charged.\"",
               "<b>Send it 30 days ahead</b> with the effective date, paired with something small: a free filter clean, a rate locked for the year, a clearer service report.",
               "<b>Do it in waves.</b> Your easiest 10 customers first; fix anything confusing before the rest go out.",
               "<b>Keep pricing identical.</b> If you are raising rates, send the rate letter first and the agreement 30 days later.",
               "<b>Make it two taps:</b> a link that opens on their phone. Follow up once by text after a week, then let it go. Continued service after the effective date is acceptance under the general terms, but a signature is always stronger.",
               "<b>Use the intake form as the excuse:</b> \"We're updating access and dog details for every customer\" gets the autopay authorization signed at the same time."]),
          P("Sample text message", P_CH2),
          P("<i>Hi [NAME], this is [YOUR NAME] with [COMPANY]. Starting [DATE] we're putting every customer's service in writing so there are no surprises about what's included, "
            "pricing, or what happens when it rains. Nothing about your price or day is changing. Here's the link to review and sign on your phone: [LINK]. "
            "It takes about two minutes. Thank you for being with us!</i>", P_C),
          ]
    return s


# ==================================================================== main ==
DOCS = [
    ("Recurring-Service-Agreement-Pool", "Recurring Pool Service Agreement", "Weekly or every-other-week pool cleaning and chemical service", pool_agreement),
    ("Recurring-Service-Agreement-Lawn-Landscape", "Recurring Lawn and Landscape Maintenance Agreement", "Mowing, trimming, edging and seasonal add-ons", lawn_agreement),
    ("Recurring-Service-Agreement-House-Cleaning", "Recurring House Cleaning Agreement", "Weekly, every-other-week or monthly residential cleaning", cleaning_agreement),
    ("Recurring-Service-Agreement-Pest-Control", "Recurring Pest Control Service Agreement", "Initial service plus quarterly visits with a re-treat warranty", pest_agreement),
    ("One-Time-Job-Agreement", "One-Time Job Agreement", "Pressure washing, soft washing and one-off projects", one_time_agreement),
    ("Service-Change-and-Cancellation-Form", "Service Change and Cancellation Form", "Change frequency, add or remove services, pause, or cancel", change_form),
    ("Customer-Intake-and-Access-Form", "Customer Intake and Access Form", "Everything our technicians need before the first visit", intake_form),
]


def main():
    if OUT.exists():
        shutil.rmtree(OUT)
    OUT.mkdir(parents=True)
    docx_paths = []
    for slug, title, subtitle, fn in DOCS:
        p = OUT / f"{slug}.docx"
        render_docx(p, title, subtitle, fn())
        docx_paths.append(p)
        print(f"   wrote {p.name}")
    converted = soffice_convert(docx_paths)
    for slug, title, subtitle, fn in DOCS:
        p = OUT / f"{slug}.docx"
        if p in converted:
            print(f"   pdf   {slug}.pdf (LibreOffice)")
        else:
            render_pdf(p.with_suffix(".pdf"), title, subtitle, fn())
            print(f"   pdf   {slug}.pdf (reportlab)")
    howto = OUT / "How-to-Use-These-Agreements.pdf"
    build_pdf(pdf_doc(howto, "How to Use These Agreements"), howto_story())
    print(f"   wrote {howto.name} (reportlab)")


if __name__ == "__main__":
    main()
