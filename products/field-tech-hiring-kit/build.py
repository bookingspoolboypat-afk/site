"""Builds the "Field Tech Hiring Kit" into files/.

Documents are written once as lists of blocks, rendered to .docx with python-docx and to .pdf by
LibreOffice (exact copy) or, if LibreOffice is unavailable, from the same blocks with reportlab.
The one-page Hiring Checklist is reportlab only; the Applicant Tracker is openpyxl.
"""
from __future__ import annotations
import sys, pathlib, re, os, shutil, subprocess, time, datetime
from xml.sax.saxutils import escape

HERE = pathlib.Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parents[0] / "_build"))
from helpers import *  # noqa: E402,F401

OUT = HERE / "files"
LEGAL = "Template for your own use. Not legal advice; employment rules vary by state, so have a local attorney or HR professional review before relying on it."
HL = "#FFF3A0"

# ============================================================== block model ==
_INLINE = re.compile(r"(\*\*.+?\*\*|\[[^\]]+\])")
_PH = re.compile(r"(\[[^\]]+\])")


def _add_runs(p, text: str):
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
            r = p.add_run(part); r.font.highlight_color = 7
        else:
            p.add_run(part)


def _rl(text: str) -> str:
    t = escape(text)
    t = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", t)
    t = re.sub(r"(\[[^\]]+\])", rf'<font backColor="{HL}">\1</font>', t)
    return t


def _docx_table(d, headers, rows, widths):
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
    return t


def render_docx(path, title, subtitle, blocks):
    d = new_doc(title, subtitle)
    for b in blocks:
        k = b[0]
        if k == "legal":
            p = d.add_paragraph(); r = p.add_run(LEGAL); r.italic = True; r.font.size = Pt(9); r.font.color.rgb = RGBColor.from_string("6B7280")
        elif k == "h1":
            d.add_heading(b[1], 1)
        elif k == "h2":
            d.add_heading(b[1], 2)
        elif k == "p":
            _add_runs(d.add_paragraph(), b[1])
        elif k == "quote":  # script line the interviewer says out loud
            p = d.add_paragraph(); p.paragraph_format.left_indent = Inches(0.3)
            _add_runs(p, b[1])
            for r in p.runs:
                r.italic = True; r.font.color.rgb = RGBColor.from_string(NAVY)
        elif k == "small":
            p = d.add_paragraph(); _add_runs(p, b[1])
            for r in p.runs:
                r.font.size = Pt(9); r.font.color.rgb = RGBColor.from_string("6B7280"); r.italic = True
        elif k == "bullets":
            for it in b[1]:
                _add_runs(bullet(d, ""), it)
        elif k == "numbers":
            for it in b[1]:
                _add_runs(bullet(d, "", style="List Number"), it)
        elif k == "checks":
            for it in b[1]:
                p = d.add_paragraph(); p.add_run("☐  ").font.size = Pt(12); _add_runs(p, it)
        elif k == "table":
            _docx_table(d, b[1], b[2], b[3] if len(b) > 3 else None)
        elif k == "fill":
            fill_line(d, b[1], b[2] if len(b) > 2 else 40)
        elif k == "pagebreak":
            d.add_page_break()
        else:
            raise ValueError(k)
    d.save(path)


def render_pdf(path, title, subtitle, blocks):
    TH = ParagraphStyle("th", parent=P_BODY, textColor=colors.white, fontSize=9.5)
    P_Q = ParagraphStyle("q", parent=P_BODY, leftIndent=18, textColor=colors.HexColor("#" + NAVY))
    story = [Paragraph(escape(title), P_TITLE)]
    if subtitle:
        story.append(Paragraph(escape(subtitle), P_SUB))
    for b in blocks:
        k = b[0]
        if k == "legal":
            story.append(P(f"<i>{escape(LEGAL)}</i>", P_SMALL))
        elif k == "h1":
            story.append(P(_rl(b[1]), P_H1))
        elif k == "h2":
            story.append(P(_rl(b[1]), P_H2))
        elif k == "p":
            story.append(P(_rl(b[1])))
        elif k == "quote":
            story.append(P(f"<i>{_rl(b[1])}</i>", P_Q))
        elif k == "small":
            story.append(P(f"<i>{_rl(b[1])}</i>", P_SMALL))
        elif k in ("bullets", "numbers"):
            items = [ListItem(P(_rl(i)), leftIndent=14) for i in b[1]]
            story.append(ListFlowable(items, bulletType="bullet" if k == "bullets" else "1", start="•" if k == "bullets" else None, leftIndent=14, bulletFontSize=9))
        elif k == "checks":
            story.extend(checks([_rl(i) for i in b[1]]))
        elif k == "table":
            headers, rows, widths = b[1], b[2], (b[3] if len(b) > 3 else None)
            data = [[P(_rl(c).replace("\n", "<br/>")) for c in r] for r in rows]
            story.append(pdf_table([P(f"<b>{_rl(h)}</b>", TH) for h in headers], data, [w * inch for w in widths] if widths else None))
            story.append(Spacer(1, 8))
        elif k == "fill":
            story.append(P(f"<b>{_rl(b[1])}:</b> " + "_" * (b[2] if len(b) > 2 else 40)))
        elif k == "pagebreak":
            story.append(PageBreak())
        else:
            raise ValueError(k)
    build_pdf(pdf_doc(path, title), story)


def soffice_convert(docx_paths):
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe or not docx_paths:
        return set()
    profile = pathlib.Path(os.environ.get("TMPDIR", "/tmp")) / f"lo_profile_{os.getpid()}"
    done = set()
    for attempt in range(2):
        try:
            r = subprocess.run([exe, f"-env:UserInstallation=file://{profile}", "--headless", "--convert-to", "pdf", "--outdir", str(OUT), *map(str, docx_paths)],
                               capture_output=True, text=True, timeout=900)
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
HEADER_TABLE = ("table", ["Candidate", "Position", "Date", "Interviewer / evaluator"], [["", "", "", ""]], [1.9, 1.7, 1.2, 1.7])


def job_ads() -> list:
    def ad(title, pay, why, day, do, need, offer, word):
        return [("h1", title),
                ("p", f"**Pay:** {pay}"),
                ("p", why),
                ("h2", "A real day"), ("p", day),
                ("h2", "What you'll do"), ("bullets", do),
                ("h2", "What we need"), ("bullets", need),
                ("h2", "What we offer"), ("bullets", offer),
                ("h2", "How to apply"),
                ("p", f"**Text the word {word} and your first name to [PHONE NUMBER].** We'll text back within one business day with three quick questions. "
                      "No resume needed. If you'd rather email, [EMAIL] works too, but text is faster."),
                ("pagebreak",)]

    b = [("p", "Five ads you can post as-is after filling in the highlighted parts. They are written to attract people who will actually show up, which means they are "
               "honest about early starts, heat, dogs and lifting. Ads that hide the hard parts get more applicants and more no-shows."),
         ("bullets", ["**Post the pay range.** Ads with pay get two to three times the applicants, and it is required by law in a growing number of states and cities.",
                      "**Keep the \"real day\" section.** It filters out people who will quit in week two, which is the most expensive kind of hire.",
                      "**Text-to-apply** gets you replies in minutes instead of days, and following a one-line instruction is your first screen.",
                      "**Do not** mention age, gender, \"recent grads,\" \"young and energetic\" or similar. Describe the work, not the person.",
                      "**Where to post:** Indeed (free basic listing), Facebook Jobs and local groups, Craigslist, your trucks, a sign at the shop, and a $[250] referral bonus for current techs paid after the new hire's [90th] day."]),
         ("pagebreak",)]

    b += ad("Pool Service Technician – [CITY] – $[18]–$[24]/hr + company truck",
            "$[18]–$[24] per hour depending on experience, paid [weekly]. [Overtime available in summer.] [Raise review at 90 days.]",
            "You'll run your own route in a company truck. No office, no one looking over your shoulder: just you, [12–16] pools a day, and customers who notice when their water is clear and their baskets are empty.",
            "You start at [6:30 AM] at the shop, load chemicals, check your route on your phone, and go. At each stop you test the water, add chemicals, empty the skimmer and pump "
            "baskets, brush, skim, check the equipment, take a photo and move on. You'll be in the sun and in and out of the truck 60+ times a day. Summer is hot; you'll drink a gallon "
            "of water. Most days finish by [3 PM]. [Fridays are filter cleans and catch-up.] You'll meet friendly dogs, not-so-friendly dogs, and the occasional locked gate.",
            ["Service [12–16] residential pools a day on a set route, same customers every week.",
             "Test and balance water, clean baskets and filters, brush and vacuum, keep the equipment pad clean.",
             "Spot problems early (pump noises, leaks, a cleaner that stopped moving) and report them in the app with a photo.",
             "Keep the truck stocked, clean and safe; secure chemicals properly.",
             "Talk to customers when they come out, and leave a service report at every stop."],
            ["A valid driver's license and a driving record we can insure. We run a motor-vehicle record check.",
             "Able to lift [50] lb (chlorine buckets, filter cartridges, DE grids) and be on your feet outdoors all day in [CITY] heat.",
             "Reliable. Customers expect you every [Tuesday]; a route falls apart when someone doesn't show.",
             "Comfortable using a phone app for your route, photos and notes.",
             "Pool experience is [preferred but not required; we train]. CPO certification is a plus.",
             "Must be legally authorized to work in the U.S."],
            ["Company truck, gas and phone [take-home truck after 90 days].",
             "Uniform shirts, hat, sunscreen and water on us.",
             "Paid training, [X] days PTO after [90] days, [paid holidays], [health stipend / retirement plan].",
             "A clear path to lead tech and repair tech, with pay to match."],
            "POOL")

    b += ad("Lawn Crew Lead – [CITY] – $[20]–$[26]/hr, year-round",
            "$[20]–$[26] per hour depending on experience, paid [weekly]. [Seasonal bonus based on quality and damage record.]",
            "You'll drive the truck, run a crew of [2], and be the person who says \"we're not leaving until it's right.\" If you've mowed commercially for a couple of years and are "
            "ready to be in charge of the quality, this is the step up.",
            "You're at the yard at [5:45 AM] to load the trailer, check the mowers and make sure your crew is here. You'll hit [8–12] properties a day: mow, trim, edge, blow, gates closed, "
            "photo, next. You drive the truck and trailer all day. It's loud, hot and physical; there's grass and dust in everything you own. The season runs [March–November]; "
            "winter weeks are shorter and filled with [cleanups, mulch and hardscape / equipment maintenance]. When something breaks or a customer is unhappy, you're the one who handles it on site.",
            ["Lead a [2]-person crew through a daily route of [8–12] residential and small commercial properties.",
             "Mow, trim, edge and blow to our standard, and check every property before you leave.",
             "Drive a truck and [16-ft] trailer safely; do the daily equipment and trailer checks.",
             "Handle customer conversations on site; report damage, issues and upsell opportunities in the app.",
             "Train new crew members and keep the crew safe (ear protection, eye protection, no shortcuts)."],
            ["A valid driver's license and an insurable driving record; you'll tow a trailer daily.",
             "[2]+ years of commercial mowing experience, including zero-turn and walk-behind mowers.",
             "Able to lift [50]+ lb repeatedly and work outdoors in heat all day.",
             "Reliable and steady; the crew follows your lead on how the day goes.",
             "[Spanish/English bilingual is a plus.]",
             "Must be legally authorized to work in the U.S."],
            ["Year-round work with [40]+ hours in season and [30]+ in winter.",
             "Well-maintained equipment; we fix things, we don't make you fight them.",
             "Uniform, PPE, phone/app, [X] days PTO after [90] days, [paid holidays], [health stipend].",
             "A seasonal bonus tied to quality checks and damage record, paid in [November]."],
            "CREW")

    b += ad("Residential House Cleaner – [CITY] – $[17]–$[22]/hr + tips",
            "$[17]–$[22] per hour depending on experience, paid [weekly]. Tips are 100% yours. [Mileage reimbursed at the IRS rate.]",
            "You'll clean [2–3] homes a day on a set weekday schedule, the same customers every week or two. If you take pride in a bathroom that shines and you'd rather move than "
            "sit at a desk, this is a good fit.",
            "You [meet at the office at 8 AM / drive straight to your first home by 8:30]. Each home takes about [2–3] hours and you follow the same room-by-room checklist every time so "
            "nothing gets missed. You'll be on your knees, on a step stool, and carrying a vacuum up stairs. Most homes have pets; some have kids home. Some customers are chatty, most "
            "aren't there. You take a photo of each finished room and text the office when you're done. Home by [3–4 PM]. No nights, no Sundays.",
            ["Clean kitchens, bathrooms, bedrooms and living areas to our checklist, alone or with a partner.",
             "Bring in and manage supplies and equipment from your vehicle.",
             "Note anything unusual (damage, low supplies, a customer request) in the app with a photo.",
             "Lock up, set alarms and follow each customer's access notes exactly.",
             "Be friendly, discreet and trustworthy; you're in people's homes."],
            ["A valid driver's license and [a reliable vehicle / ability to drive a company car].",
             "Able to pass a background check. We're in people's homes and they need to trust us.",
             "Able to lift [30] lb, climb stairs with equipment, and stay on your feet for [6]+ hours.",
             "Attention to detail: you notice the streak on the mirror before the customer does.",
             "Cleaning experience [preferred but not required; we train on our system].",
             "Must be legally authorized to work in the U.S."],
            ["Weekday, daytime schedule you can plan your life around.",
             "All supplies and equipment provided; [mileage reimbursed].",
             "Paid training, [X] days PTO after [90] days, [paid holidays].",
             "Steady hours, not on-call."],
            "CLEAN")

    b += ad("Pressure Washing Technician – [CITY] – $[18]–$[25]/hr + per-job bonus",
            "$[18]–$[25] per hour depending on experience, paid [weekly], plus $[X] per completed job [after 90 days].",
            "You'll turn green, black and grey into clean at [2–4] jobs a day: driveways, houses, roofs, decks, fences. The before-and-after is instant and customers love it. "
            "It's physical, wet work with real skill in it.",
            "You start at [7 AM] at the shop: hook up the trailer, check the water tank, chemicals, hoses and pumps. Then [2–4] jobs, mostly residential. Setting up and breaking down is "
            "half the job. You'll be wet for most of the day, on a ladder for some of it, and handling sodium hypochlorite and surfactants with gloves and eye protection every day. "
            "You take before, during and after photos at every job and walk the customer through the result. Summer is brutal; winter is slower and [we shift to gutter cleaning, "
            "Christmas lights / hours drop to about [30] a week].",
            ["Pressure wash and soft wash driveways, house exteriors, roofs, decks, fences and commercial flatwork.",
             "Choose the right method and pressure for each surface; protect plants, windows and outlets.",
             "Maintain the rig: pumps, unloaders, hoses, surface cleaners, water tank, chemical mix.",
             "Take photos before, during and after every job; get the customer's sign-off.",
             "Drive a truck and [trailer] safely between jobs."],
            ["A valid driver's license and an insurable record; you'll tow a trailer.",
             "Able to lift [75] lb (hose reels, surface cleaners, chemical jugs) and be comfortable on ladders and roofs with fall protection.",
             "Comfortable working with cleaning chemicals using PPE, and reading labels.",
             "Mechanically inclined: you notice when a pump sounds wrong.",
             "Experience [preferred; we train the right person].",
             "Must be legally authorized to work in the U.S."],
            ["Per-job bonus on top of hourly pay.",
             "Modern equipment that gets maintained; PPE, uniform and phone provided.",
             "Paid training, [X] days PTO after [90] days, [paid holidays].",
             "Path to crew lead or estimator."],
            "WASH")

    b += ad("Pest Control Technician – [CITY] – $[18]–$[24]/hr, licensing paid",
            "$[18]–$[24] per hour depending on experience, paid [weekly], plus [X]% commission on add-on services you sell. We pay for your state license and training.",
            "You'll run a route of [10–15] stops a day, mostly homes, keeping bugs and rodents out and customers happy. If you like solving problems, talking to people, and a job that "
            "isn't the same house twice, this is a good one. No experience needed; we train and license you.",
            "You start at [7 AM]: load the truck, check product levels, review your route. Most stops are exterior: perimeter treatment, knocking down webs and wasp nests, checking bait "
            "stations, looking for entry points. A couple of interiors a day. Sometimes a crawlspace or attic. You'll talk to customers at almost every stop because they want to know "
            "what you found; you'll write a service ticket on your phone before you leave. Rain and heat are part of it. Done by [3:30 PM] most days.",
            ["Service [10–15] residential and light-commercial stops a day on a set route.",
             "Inspect, identify pests and conditions, treat per label, and document everything with photos and a ticket.",
             "Handle re-treat calls between regular visits.",
             "Talk with customers about what you found and what they can do; offer add-on services when they fit.",
             "Keep the truck, products and PPE in order; follow label and safety rules without exception."],
            ["A valid driver's license and an insurable driving record.",
             "Able to obtain a [STATE] pesticide applicator license within [90] days (we pay for study materials, the exam and your time).",
             "Able to lift [50] lb, climb ladders, and work in crawlspaces and attics. Not squeamish.",
             "Good with people and comfortable explaining things simply.",
             "Able to pass a background check [and drug screen, where required by licensing].",
             "Must be legally authorized to work in the U.S."],
            ["Licensing, training and continuing education paid.",
             "Company truck, phone, uniform and PPE.",
             "Commission on add-on sales; [X] days PTO after [90] days; [paid holidays]; [health stipend].",
             "Steady year-round work; pests don't take winters off here."],
            "PEST")
    return b[:-1]  # drop trailing page break


def phone_screen() -> list:
    return [("legal",),
            ("p", "Ten minutes on the phone before you spend an hour in person. The goal is not to sell the job; it is to find the four or five things that would end the conversation "
                  "anyway, and to hear how the person talks when they are not rehearsed. Ask everyone the same questions and write down what they said."),
            HEADER_TABLE,
            ("table", ["Minute", "What happens"],
             [["0–1", "Intro and the 30-second honest version of the job"],
              ["1–6", "Knock-out questions (stop the call politely if any fail)"],
              ["6–9", "Four quick questions"],
              ["9–10", "Close: next step or a clear \"no\""]], [1.0, 5.5]),
            ("h2", "Intro (say this)"),
            ("quote", "\"Hi [NAME], this is [YOUR NAME] with [COMPANY]. Thanks for texting about the [POSITION] job. I've got about ten minutes. I'll tell you what the job is really like, "
                      "ask a few quick questions, and if it looks like a fit we'll set up a time to meet. Sound good?\""),
            ("quote", "\"Here's the real version: you start at [6:30 AM], you're outside all day in the heat, you're lifting [50] lb regularly, and you're on your own most of the day with "
                      "an app for your route. Pay is $[X] to $[Y] an hour depending on experience. Does that still sound like something you want?\""),
            ("small", "If they hesitate here, let them talk. A polite \"probably not for me\" now saves everyone a wasted afternoon."),
            ("h2", "Knock-out questions"),
            ("p", "Ask them in this order. A \"stop\" means thank them and end the call; do not keep interviewing someone you cannot hire."),
            ("table", ["#", "Ask", "What you need to hear", "Result"],
             [["1", "\"Do you have a valid driver's license right now?\"", "Yes, current, not suspended. Ask which state.", "☐ Pass  ☐ Stop"],
              ["2", "\"You'd be driving our truck, so we run a motor-vehicle record check. Is there anything on your record in the last [3] years: tickets, at-fault accidents, a DUI, a suspension?\"",
               "A minor ticket or two is normally fine. A DUI, reckless driving or suspension in the last [3] years usually makes someone uninsurable on a commercial policy; check with your insurer before proceeding.", "☐ Pass  ☐ Stop"],
              ["3", "\"The job means lifting [50] lb regularly, things like chlorine buckets and equipment, and being on your feet outdoors all day. Can you do that, with or without an accommodation?\"",
               "A clear yes. Ask about the essential functions of the job, never about health, injuries or medical history.", "☐ Pass  ☐ Stop"],
              ["4", "\"Summer here is [95]+ degrees with no shade. Have you worked outside in heat like that before? How did it go?\"",
               "A specific previous job outdoors, or a realistic answer about how they'd handle it. \"I'll be fine\" with no example is a yellow flag.", "☐ Pass  ☐ Stop"],
              ["5", "\"Start time is [6:30 AM], Monday to Friday, with some Saturdays in [season]. Can you do that every day? Is there anything that would make it hard?\"",
               "Yes without qualifiers. Listen for reliable transportation to the shop and childcare or second-job conflicts they volunteer.", "☐ Pass  ☐ Stop"],
              ["6", "\"The range is $[X]–$[Y] an hour based on experience. Does that work for you, and what are you looking for?\"",
               "Inside the range. If they want more than the top of the range, say so now rather than at the offer.", "☐ Pass  ☐ Stop"],
              ["7", "\"When could you start?\"", "Within [2] weeks. Longer is fine if you can wait; write it down.", "☐ Pass  ☐ Stop"],
              ["8", "\"Are you legally authorized to work in the U.S.?\"", "Yes. Ask this exactly; do not ask about citizenship or where they are from.", "☐ Pass  ☐ Stop"]],
             [0.3, 2.4, 2.9, 0.9]),
            ("h2", "Four quick questions"),
            ("bullets", ["\"Tell me about your last job. What did a normal day look like?\"  → Do they describe real work, and do they sound like they were good at it?",
                         "\"Why did you leave, or why are you looking?\"  → One bad boss is normal; every boss being bad is a pattern.",
                         "\"You'd be on your own most of the day with a phone app for your route and photos. How does that sound?\"  → Listen for people who like it, not people who tolerate it.",
                         "\"Tell me about a time a customer was upset with you. What happened?\"  → You want ownership and a calm tone, not a story about how the customer was wrong."]),
            ("h2", "Close"),
            ("quote", "**If advancing:** \"I'd like you to meet [me / our lead tech]. Can you come to [ADDRESS] on [DAY] at [TIME]? Bring your driver's license. If we both like it after that, "
                      "the last step is a paid ride-along day at $[X] an hour so you can see the job for real.\""),
            ("quote", "**If not:** \"Thanks for your time, [NAME]. We're talking with several people this week and we'll text you either way by [DAY].\"  Then actually text them."),
            ("h2", "Decision"),
            ("checks", ["**Advance** to in-person interview on __________", "**Hold** – decent, but wait to see other candidates", "**Pass** – reason: ______________________________"]),
            ("p", "**Red flags noticed:** ☐ vague about license or record   ☐ blamed every previous employer   ☐ can't commit to the start time   ☐ wants pay above the range   "
                  "☐ took more than a day to reply to the first text   ☐ talked over you / didn't listen"),
            ("fill", "Notes", 60),
            ("h2", "Do not ask"),
            ("small", "Age or birth date, graduation year, marital status or children, religion, national origin or citizenship (only work authorization), disability or medical history, "
                      "workers' comp claims, or arrest record. Ask about ability to do the job's tasks, not about the person's health or life. Convictions may be asked about only where and when "
                      "your state allows; many require waiting until after a conditional offer. [Have a local attorney confirm what applies to you.]")]


def scorecard() -> list:
    q = [("Reliability", "Tell me about a time you had to be somewhere early every day for months. How did you make sure you showed up?",
          "A system (alarm, routine, backup ride), not luck. Owns the one time they didn't.", 3),
         ("Working alone", "Describe a job where nobody checked on you for most of the day. How did you keep yourself on track?",
          "Likes it; has their own way of keeping pace and standards without a boss present.", 2),
         ("Following a process", "Tell me about a checklist or procedure you had to follow exactly. When was it tempting to skip a step, and what did you do?",
          "Understands why the steps exist; admits the temptation and did it anyway.", 2),
         ("Honesty and ownership", "Tell me about a mistake you made at work that your boss didn't see. What did you do?",
          "Told someone. A person who has never made a mistake is not being straight with you.", 3),
         ("Customer communication", "Tell me about a time a customer was unhappy with you or your company. What did you say?",
          "Stayed calm, listened, apologized for the experience, got help. Didn't argue or badmouth.", 2),
         ("Problem solving in the field", "Describe a time equipment broke or something went wrong on site and you had to figure it out without help.",
          "Thought it through, tried something reasonable, knew when to call. Didn't just leave.", 2),
         ("Physical work and heat", "What's the hardest physical work you've done? Tell me about the worst day of it.",
          "Real example; managed water, pace and heat; didn't quit that day.", 1),
         ("Learning", "Tell me about something you learned to do well on the job. How did you get good at it?",
          "Asked questions, practiced, took correction. Cares about being good at things.", 1),
         ("Safety", "Tell me about a time you saw something unsafe at work. What did you do?",
          "Said something or fixed it. Recognizes shortcuts as unsafe, not as efficient.", 2),
         ("Driving", "You'd drive a company truck all day. Tell me about a driving mistake or close call you've had and what you changed afterward.",
          "Honest example and a real change. Nobody who drives has a perfect record; listen for judgement.", 2)]
    rows = [[str(i + 1), f"**{t}**\n\"{qq}\"", ok, str(w), "", ""] for i, (t, qq, ok, w) in enumerate(q)]
    rows.append(["", "**Total** (weights add to 20, so the maximum is 100)", "", "20", "", "____ / 100"])
    return [("legal",),
            ("p", "Ten behavioral questions built for solo field work. Behavioral means you ask for a specific time it happened, not what they would do. If the answer is hypothetical, "
                  "say \"give me a real example\" and wait. Score after the interview, not during. If two of you interview, score separately, then compare."),
            HEADER_TABLE,
            ("h2", "Scoring"),
            ("table", ["Score", "What it looks like"],
             [["1", "No real example, or the example is a red flag (blamed others, lied, quit, unsafe)."],
              ["2", "Vague example; little ownership or detail."],
              ["3", "A real example with some ownership; outcome unclear or average."],
              ["4", "Specific example, clear ownership, sensible actions, decent result."],
              ["5", "Specific, honest, shows judgement, learned something, and you'd tell the story to your team."]], [0.7, 5.8]),
            ("p", "**Weighted score = score × weight.** Reliability and honesty carry the most weight because they are the two things you cannot train."),
            ("table", ["#", "Question and what to listen for", "A good answer", "Weight", "Score 1–5", "Weighted"], rows, [0.42, 2.5, 1.95, 0.55, 0.55, 0.68]),
            ("h2", "Reading the total"),
            ("bullets", ["**80–100:** strong. Schedule the paid ride-along and check references this week before someone else hires them.",
                         "**65–79:** possible. Ride-along if the role is urgent or the low scores are in trainable areas (learning, problem solving), not in reliability or honesty.",
                         "**Below 65:** pass, and text them a polite no within two days.",
                         "**Any 1 on reliability, honesty or safety** is a no regardless of the total."]),
            ("h2", "After the interview"),
            ("checks", ["References: two former supervisors, asked \"Would you hire them again?\" and \"Did they show up on time?\"   1. ______________  2. ______________",
                        "Concerns to test during the ride-along: ____________________________________________",
                        "Gut check:  ☐ I would put this person in front of my best customer   ☐ Not yet   ☐ No",
                        "Decision:  ☐ Ride-along on __________   ☐ Second interview   ☐ Pass (reason: ______________)"]),
            ("fill", "Notes", 60)]


def ride_along() -> list:
    def section(title, items):
        return [("h2", title), ("table", ["Item", "1 Not yet", "2 Getting there", "3 Ready", "Notes"], [[i, "☐", "☐", "☐", ""] for i in items], [3.2, 0.75, 0.95, 0.7, 0.9])]
    b = [("legal",),
         ("p", "A paid trial day tells you more than three interviews. Use this sheet to score what you see, not how you feel, and fill it in during the day while it is fresh. "
               "Score each item 1–3; add them up at the end."),
         ("table", ["Candidate", "Evaluator", "Date", "Route / jobs", "Hours worked", "Rate paid"], [["", "", "", "", "", "$[X]/hr"]], [1.3, 1.2, 0.9, 1.3, 0.9, 0.9]),
         ("h2", "Before they touch anything"),
         ("checks", ["The trial day is **paid** at $[X] per hour. Set it up through payroll [as a one-day hire / day rate] the way your payroll provider and state allow. Unpaid \"working interviews\" create wage and insurance problems.",
                     "Candidate signed the ride-along acknowledgment (they will follow the trainer's instructions, wear PPE, and are covered as described).",
                     "Safety briefing given: chemicals and PPE, lifting, heat and water, dogs and gates, what to do in an accident. [Confirm with your insurance how a trial-day worker is covered.]",
                     "Driver's license seen. Candidate drives only if your insurer has cleared them; otherwise they ride."])]
    b += section("A. Showing up", ["On time or early", "Dressed right: closed-toe shoes, long pants, no loose jewelry", "Phone charged and put away; not scrolling between stops",
                                   "Asked what to bring or what to expect before the day"])
    b += section("B. Safety and driving", ["Seatbelt every time; no phone in hand while the truck is moving", "Walk-around and mirror check before backing; backs slowly",
                                           "Secures gear, chemicals and gates without being reminded", "Puts on gloves and eye protection when handling chemicals",
                                           "Lifts with legs, asks for help on heavy items, doesn't rush ladders"])
    b += section("C. Attitude and work habits", ["Jumps in to help without being asked", "Asks good questions and remembers the answers",
                                                  "Takes correction without sulking or arguing", "Keeps a steady pace; doesn't disappear between stops",
                                                  "No complaining about heat, pace or customers", "Closes gates, wipes feet, treats property like their own"])
    b += section("D. Customer interaction", ["Greets customers, introduces self, professional language", "Listens instead of talking over the customer",
                                             "Doesn't discuss pricing, other customers or company problems", "Refers questions to the trainer or office instead of guessing"])
    b += [("h2", "E. Trade skills (score the block for your trade)"),
          ("table", ["Trade", "What to watch for (score each 1–3 in the boxes)"],
           [["Pool", "☐ Reads a test kit correctly after being shown once   ☐ Handles chemicals carefully and in the right order   ☐ Brushes and nets thoroughly, not for show   ☐ Notices equipment sounds and pressure readings"],
            ["Lawn", "☐ Straight lines and consistent height   ☐ Clean edges and trimming, no scalping   ☐ Blows off hard surfaces without blasting beds   ☐ Mower and trailer safety habits"],
            ["Cleaning", "☐ Follows the room order and checklist   ☐ Doesn't rush bathrooms   ☐ Careful with customer items and surfaces   ☐ Sees what was missed before being told"],
            ["Pressure washing", "☐ Sets up and breaks down efficiently   ☐ Watches distance, angle and pressure on fragile surfaces   ☐ Protects plants, windows and outlets   ☐ Rinses thoroughly and checks work"],
            ["Pest control", "☐ Reads the label before applying   ☐ Precise, not heavy, application   ☐ De-webs and inspects thoroughly   ☐ Notes conditions and entry points for the ticket"]], [1.2, 5.3]),
          ("h2", "F. Detail and follow-through"),
          ("table", ["Item", "1 Not yet", "2 Getting there", "3 Ready", "Notes"],
           [[i, "☐", "☐", "☐", ""] for i in ["Photos are usable: in focus, show the work, right angle", "Finishes each stop completely before moving on",
                                              "Noticed things the trainer pointed out earlier, without repeating", "Left each site cleaner and more secure than found"]], [3.2, 0.75, 0.95, 0.7, 0.9]),
          ("h2", "Red flags (any one is a no-hire)"),
          ("checks", ["Used a phone while driving", "Ignored a safety instruction after being corrected once", "Rude or dismissive to a customer",
                      "Dishonest about something small (a missed step, a scratch, a time)", "Left early or asked to leave early without a real reason"]),
          ("h2", "End-of-day debrief (ask the candidate)"),
          ("bullets", ["\"What surprised you today?\"", "\"What was the hardest part?\"", "\"Would you take this job at $[X] an hour? What would make you say no?\"", "\"When could you start?\""]),
          ("h2", "Summary"),
          ("table", ["Section", "Score", "Out of"],
           [["A. Showing up", "", "12"], ["B. Safety and driving", "", "15"], ["C. Attitude and work habits", "", "18"], ["D. Customer interaction", "", "12"],
            ["E. Trade skills", "", "12"], ["F. Detail and follow-through", "", "12"], ["**Total**", "", "**81**"]], [3.5, 1.5, 1.5]),
          ("p", "As a rule of thumb: **68+ (about 85%)** hire; **55–67** hire only if the low scores are trainable and there are no red flags; **below 55** pass. Enter the percentage in the Applicant Tracker."),
          ("checks", ["**Hire**", "**Hire with reservations** – what to watch in the first 30 days: __________________________", "**No hire**"]),
          ("fill", "Evaluator signature"), ("fill", "Date")]
    return b


def offer_letter() -> list:
    return [("legal",),
            ("p", "[COMPANY NAME]\n[COMPANY ADDRESS]\n[PHONE]  ·  [EMAIL]"),
            ("p", "[DATE]"),
            ("p", "Dear [CANDIDATE NAME],"),
            ("p", "We enjoyed meeting you and watching you work on your ride-along, and we would like to offer you the position of **[POSITION]** with [COMPANY NAME]. "
                  "Here are the details:"),
            ("table", ["Item", "Details"],
             [["Position", "[POSITION], reporting to [OWNER / LEAD NAME]"],
              ["Start date", "[START DATE], [6:30 AM] at [SHOP ADDRESS]"],
              ["Pay", "$[X] per hour, paid [weekly / every two weeks] on [DAY] by [direct deposit]. Overtime is paid as required by law. [Per-job bonus / commission: describe.]"],
              ["Schedule", "[Monday–Friday, about 6:30 AM to 3:30 PM, with some Saturdays in season]. Hours vary with weather and season."],
              ["Training period", "Your first [30] days follow our onboarding plan (shadow, supervised, then solo with check-ins) at the same pay rate. We review together at 30 and [90] days; [raises are considered at 90 days]."],
              ["Provided", "Company [truck / vehicle for work use], phone with route app, uniform shirts, PPE, and all tools and supplies."],
              ["Time off", "[X] days of paid time off per year after [90] days, plus these paid holidays: [LIST]. [Sick leave as required by state or local law.]"],
              ["Benefits", "[Health stipend of $X/month after 90 days / retirement plan with X% match / none at this time]"],
              ["Classification", "[Full-time / part-time], [hourly, non-exempt] employee."]], [1.5, 5.0]),
            ("p", "**This offer depends on:** (1) a satisfactory motor-vehicle record and being insurable on our commercial auto policy; (2) a satisfactory background check, "
                  "which we run only with your separate written consent; [(3) a drug screen;] and (4) proof that you are eligible to work in the U.S., which we complete "
                  "together on Form I-9 within three business days of your start. On your first day please bring the documents listed on the I-9 instructions we will send you."),
            ("p", "**At-will employment.** [U.S.: Employment with [COMPANY NAME] is at-will, which means either you or the company can end it at any time, with or without cause or notice. "
                  "Nothing in this letter, the handbook, or any conversation creates a contract for a set period of employment. Only the owner, in a signed document, can change this.]"),
            ("p", "You will also receive our Field Tech Handbook and the onboarding plan on your first day and be asked to sign that you have read them. "
                  "[Some states require a separate written notice of pay rate and payday at hire; attach it here if yours does.]"),
            ("p", "Please sign below and return this letter by **[REPLY-BY DATE]** by text photo or email. If you have questions before then, call or text me directly at [OWNER PHONE]. "
                  "We are looking forward to having you on the team."),
            ("p", "Sincerely,\n\n\n______________________________\n[OWNER NAME], [TITLE]\n[COMPANY NAME]"),
            ("h2", "Acceptance"),
            ("p", "I accept this offer of employment on the terms described above."),
            ("fill", "Signature"), ("fill", "Printed name"), ("fill", "Date"), ("fill", "Personal phone and email for onboarding paperwork", 45)]


def onboarding() -> list:
    return [("legal",),
            ("p", "Most field techs who quit do it in the first month, and most of the time it is because nobody told them what good looks like. This plan takes a new hire from paperwork "
                  "to a solo route in four weeks with a clear owner for every step. Print it, fill in the names, and keep it on the clipboard."),
            ("table", ["New hire", "Position", "Start date", "Trainer", "Owner / manager"], [["", "", "", "", ""]], [1.4, 1.3, 1.1, 1.3, 1.4]),
            ("h2", "Week 1 – Day 1: paperwork, truck, safety"),
            ("checks", ["**Paperwork** (before any work starts): Form I-9 with ID documents [U.S.; section 2 within 3 business days], W-4 and [state withholding form], direct deposit form, emergency contact, "
                        "handbook acknowledgment, [MVR and background-check consent if not already done], photo for ID badge or app profile.",
                        "**Truck and phone:** walk-around inspection together, keys, fuel card and its rules, app login, how to start and complete a stop, how to take photos that are actually useful.",
                        "**Safety briefing** (sign the sheet): chemical handling and PPE, where the SDS binder or app is, lifting, heat and water, dogs and gates, ladders, what to do in an accident or spill.",
                        "**Uniform** issued; explain appearance rules in two sentences.",
                        "**Meet the team** and ride the trainer's route for the rest of the day. Watch only."]),
            ("h2", "Week 1 – Days 2–5: shadow"),
            ("bullets", ["Trainer does the work; new hire watches, then takes over one part of each stop (for example baskets and skimming on day 2, water testing on day 3, equipment check on day 4).",
                         "Learn the **every-stop checklist** until it is automatic. Learn the customer notes: gate codes, dogs, where the equipment is.",
                         "New hire drives [from day 3] with the trainer in the passenger seat.",
                         "**10-minute debrief** at the end of each day: what went well, what was confusing, one thing to work on tomorrow."]),
            ("h2", "Week 2: supervised"),
            ("bullets", ["New hire does the **full stop** start to finish; trainer watches, corrects, and does not touch the work unless it is a safety issue.",
                         "Trainer scores [3] stops a day against the checklist and shows the new hire the score.",
                         "By Thursday the new hire runs **half a day** with the trainer only observing. Friday: full day, trainer observing.",
                         "Review the week's photos together on Friday. Photos are the fastest way to see what they are missing."]),
            ("h2", "Week 3: solo with check-ins"),
            ("bullets", ["New hire runs a **reduced route** alone ([60–70]% of a full day's stops) so there is time to do things right.",
                         "Owner or trainer **calls at [10 AM] and [2 PM]** every day. Two minutes each: any problems, any customer questions, anything they are unsure of.",
                         "Trainer **spot-checks [2] stops a day** after the new hire has left, and reviews every photo that evening.",
                         "Any customer complaint is handled by the trainer with the new hire on the phone listening. This is how they learn the script."]),
            ("h2", "Week 4: full route"),
            ("bullets", ["Full stop count. Check-in call drops to once a day at [2 PM].",
                         "Trainer reviews photos and reports [twice] this week and rides along for [half a day] mid-week.",
                         "**30-day review** on the last day (form below): what is working, what to fix, and what the plan is for the [90]-day raise review."]),
            ("h2", "Daily check-in (weeks 3–4)"),
            ("p", "Ask the same four things every call so they know what is coming: **What went well?  Where did you get stuck?  Any customer issues?  Anything wrong with the truck or equipment?**"),
            ("pagebreak",),
            ("h1", "Sign-off sheet"),
            ("p", "Initial each line when the skill has been trained and again when the new hire has demonstrated it without help. Nobody runs solo until every line has two sets of initials."),
            ("table", ["Skill or item", "Trained (date)", "Demonstrated (date)", "Trainer initials", "Tech initials"],
             [[s, "", "", "", ""] for s in
              ["All Day-1 paperwork complete and filed", "Truck walk-around, fuel card, and reporting damage", "Route app: start/complete stop, notes, photos", "Photo standard: before, after, problems",
               "Chemical safety, PPE and SDS location", "Lifting, heat and hydration rules", "Every-stop checklist, start to finish", "Customer greeting and what not to discuss",
               "Complaint script: listen, apologize, photo, call office", "Gate, dog and lockout procedure", "Equipment check and how to report an issue", "Accident, injury and spill procedure",
               "[Trade skill 1, e.g. water testing and dosing]", "[Trade skill 2, e.g. filter clean / edging / bathroom checklist]", "[Trade skill 3, e.g. cleaner troubleshooting / trailer hookup]"]],
             [2.45, 0.95, 1.4, 0.85, 0.85]),
            ("h1", "30-day review"),
            ("table", ["Area", "Doing well", "Needs work", "Comments"],
             [[a, "☐", "☐", ""] for a in ["Reliability and punctuality", "Quality of work at each stop", "Speed and route pace", "Safety and driving", "Customer communication",
                                          "Photos and reports", "Attitude and taking feedback", "Truck and equipment care"]], [2.2, 0.9, 0.9, 2.5]),
            ("p", "**What we agreed to work on before day 90:** ____________________________________________________________"),
            ("p", "**Pay review:** current $[X]/hr; next review on [DATE]; target $[Y]/hr if the items above are met."),
            ("table", ["Trainer / owner signature", "Tech signature", "Date"], [["", "", ""]], [2.5, 2.5, 1.5])]


def handbook() -> list:
    return [("legal",),
            ("p", "This is a starter handbook: the policies a small field crew actually needs, in language a tech will read. It is not a complete HR handbook. Fill in the brackets, "
                  "cut what does not apply, and have someone who knows your state's employment rules look at it before you hand it out."),
            ("h2", "1. How we work"),
            ("p", "Customers notice two things: whether we show up when we said we would, and whether the work is right. Everything in here comes back to those two. "
                  "If you are ever unsure what to do, call [OWNER NAME] at [PHONE]. Asking is never the wrong answer."),
            ("h2", "2. Hours, timekeeping and pay"),
            ("bullets", ["Start time is [6:30 AM] at the shop unless your route says otherwise. Clock in and out in [the app] every day; unpaid breaks and meal periods follow [state] rules: [describe].",
                         "Overtime must be approved by [OWNER] before you work it. Pay day is [FRIDAY], [weekly], by direct deposit.",
                         "Tell the office the same day if your time looks wrong. We fix it on the next check."]),
            ("h2", "3. Company truck"),
            ("bullets", ["Do a walk-around every morning: tires, lights, fluids, trailer hitch, load secured. Report anything wrong in the app before you leave the lot.",
                         "**No phone in your hand while the truck is moving.** Set navigation before you drive. Hands-free calls only.",
                         "Seatbelt, always. No passengers except employees. Speed limit means speed limit; tickets are yours.",
                         "[No personal use / commuting only, if you have a take-home truck]. No smoking or vaping in the truck.",
                         "Fuel card is for company fuel only, this truck only. Keep receipts in [the app / the visor]. Personal purchases on the fuel card are treated as theft.",
                         "Keep it clean inside and out: cab cleaned out daily, washed [weekly]. Your truck is our billboard.",
                         "**If you have an accident:** stop, check for injuries, call 911 if anyone is hurt, take photos of everything, get the other driver's information, do not discuss fault, and call [OWNER] before you leave the scene. Report every scrape, dent or curb strike the same day, no matter how small."]),
            ("h2", "4. Company phone and app"),
            ("bullets", ["The phone is for routes, photos, customer messages through the app, and calling the office. Keep it charged; a charger stays in the truck.",
                         "No personal social media on the company phone. Never post customer property, addresses, gate codes or photos anywhere; it violates their privacy and our agreements.",
                         "Lost or broken phone: tell the office immediately so we can lock it."]),
            ("h2", "5. Uniform and appearance"),
            ("bullets", ["Company shirt, [khaki or dark] pants or shorts of reasonable length, closed-toe shoes. Company hat is fine. Sunscreen and water are provided; use them.",
                         "Clean and presentable. You walk into people's back yards and homes; they should be glad it is you."]),
            ("h2", "6. Customer communication"),
            ("bullets", ["Follow the customer's notes on arrival: some want a knock, some want a text, some want you to just go around back.",
                         "If you see the customer: greet them, say your name, be friendly and brief. \"Everything looks good today; I'll leave the report in the app\" is a whole conversation.",
                         "**Never discuss pricing, other customers, or company problems.** If they ask for extra work or a price, say \"Let me have the office get you a quote\" and note it in the app.",
                         "Never promise something you cannot guarantee. \"I'll make sure the office follows up today\" is a promise you can keep.",
                         "Close every gate. Keep dogs where the customer keeps them. If a dog is loose and you are not sure about it, do not enter; call the office."]),
            ("h2", "7. Photos at every stop"),
            ("bullets", ["**Before** (what you found), **after** (what you finished), and **any problem** (equipment, damage, hazard, something the customer needs to know).",
                         "Photos protect you. If a customer says the pool was green or the gate was left open, your photos answer the question in ten seconds.",
                         "Rule of thumb: if there is no photo, it did not happen."]),
            ("h2", "8. Chemical and equipment safety"),
            ("bullets", ["Gloves and eye protection whenever you handle chemicals. **Never mix chemicals**, and never put anything back in a container it did not come from.",
                         "Chemicals ride secured, upright, capped, and away from the cab. Muriatic acid and chlorine never share a bin. The truck is ventilated.",
                         "Know where the Safety Data Sheets are: [BINDER IN TRUCK / APP LINK]. Read the label before using any product you have not used before.",
                         "**Spill:** contain it if you can do so safely, keep people and pets away, call the office. Never wash a chemical spill into a storm drain.",
                         "Turn power off before opening equipment. Lift with your legs and ask for help over [50] lb. No ladder above [the second step] without fall protection.",
                         "**Heat:** drink water all day, not just when you are thirsty. Know the signs of heat illness (headache, dizziness, nausea, confusion, stopping sweating). If you feel any of them, get in the shade and call the office. Nobody gets in trouble for stopping work because of heat."]),
            ("h2", "9. Property care and honesty"),
            ("bullets", ["Treat every property like it belongs to someone you respect. Do not move customer belongings unless the job requires it.",
                         "**Report damage the same day, every time, even if it is small and even if you think no one saw.** We fix things and move on. Hiding damage is the fastest way to lose your job here."]),
            ("h2", "10. When a customer complains"),
            ("numbers", ["Stay calm and let them finish. Do not interrupt, argue, or explain why they are wrong.",
                         "Say: \"I'm sorry that happened. Let me get this taken care of.\" You are apologizing for their experience, not admitting fault.",
                         "Take photos of whatever they are pointing at.",
                         "Call the office from the driveway before you leave, with the customer if they want.",
                         "Log it in the app. The office follows up within [24 hours]. Never argue about money on site."]),
            ("h2", "11. Attendance and time off"),
            ("bullets", ["If you will be late or out, text [OWNER] by [5:30 AM]. A no-call/no-show is [a final written warning; two are separation].",
                         "Paid time off: [X] days per year after [90] days, requested at least [2 weeks] ahead through [the app / OWNER]. Approval depends on the route schedule.",
                         "Sick leave: [as required by state or local law; describe]. Paid holidays: [LIST].",
                         "Weather days: if we cancel the route, [you are paid for X hours / you can use PTO / you are not paid], and we try to make it up on Saturday."]),
            ("h2", "12. Drugs, alcohol and weapons"),
            ("p", "No alcohol, cannabis or illegal drugs on the job, in the truck, or in your system at work. [Describe your testing policy, if any, with your attorney's help.] No weapons in company vehicles or on customer property."),
            ("h2", "13. Respect"),
            ("p", "We do not tolerate harassment or discrimination of any kind toward coworkers, customers or anyone else, and we will not retaliate against anyone who reports it. Report concerns to [OWNER NAME] at [PHONE / EMAIL] or, if it involves them, to [SECOND PERSON]."),
            ("h2", "14. Discipline and separation"),
            ("bullets", ["For most issues: a conversation, then a written warning, then a final warning, then separation. We would rather fix a problem than replace a person.",
                         "Immediate separation for: dishonesty, theft, DUI or phone use while driving a company vehicle, ignoring a safety rule after a warning, or abuse toward a customer or coworker.",
                         "[U.S.: Employment is at-will. Either you or the company may end it at any time, with or without cause or notice.]",
                         "When you leave, return the truck, keys, phone, fuel card, uniforms and tools on your last day."]),
            ("h2", "Acknowledgment"),
            ("p", "I have received and read the [COMPANY NAME] Field Tech Handbook. I understand that it is not a contract, that the company may change it, and that I should ask if anything is unclear."),
            ("fill", "Employee signature"), ("fill", "Printed name"), ("fill", "Date")]


# ------------------------------------------------------------ CHECKLIST PDF --
def checklist_story() -> list:
    PC = ParagraphStyle("pc", parent=P_BODY, fontSize=8.6, leading=11, spaceAfter=0)
    PH = ParagraphStyle("ph", parent=P_H2, fontSize=10, spaceBefore=0, spaceAfter=2)
    PK = ParagraphStyle("pk", parent=PC, leftIndent=12, firstLineIndent=-12, spaceAfter=1.5)

    def col(sections):
        out = []
        for title, items in sections:
            out.append(Paragraph(title, PH))
            out += [Paragraph("☐&nbsp;&nbsp;" + _rl(i), PK) for i in items]
            out.append(Spacer(1, 4))
        return out

    left = [("1. Before you post", ["Decide the pay range and put it in the ad", "Write the ad (Job-Ad-Templates.docx); keep the honest \"real day\"",
                                     "Set up a text-to-apply number (Google Voice, your CRM, or a spare phone)", "Decide the paid trial-day rate and how payroll will run it",
                                     "Call your auto insurer: what driving record can they insure?", "List your must-haves: license, lifting, start time, work authorization"]),
            ("2. Sourcing", ["Post on Indeed, Facebook Jobs / local groups, Craigslist", "Tell current techs: $[250] referral bonus paid at the hire's [90th] day",
                             "Sign on the trucks and at the shop", "Log every applicant in Applicant-Tracker.xlsx the day they text"]),
            ("3. Screen (within 24 hours)", ["Reply to every applicant within one business day", "Phone screen using Phone-Screen-Script.docx: license, MVR, lifting, heat, start time, pay",
                                             "Record the result and next step in the tracker", "Text a decision to everyone, including the no's"]),
            ("4. Interview", ["Interview-Scorecard.docx; ask for real examples", "Two interviewers if you can; score separately, then compare",
                              "Call two references: \"Would you hire them again?\" and \"Did they show up?\"", "Any 1 on reliability, honesty or safety is a no"]),
            ("5. Paid ride-along", ["On payroll for the day at $[X]/hr; never unpaid", "Ride-along acknowledgment signed; safety briefing done",
                                    "Score with Ride-Along-Evaluation.docx during the day", "Ask them what they thought; listen for enthusiasm, not politeness"])]
    right = [("6. Offer and pre-start", ["Send Offer-Letter.docx with a reply-by date", "Written consent for the motor-vehicle record and background check [U.S.: FCRA disclosure and authorization on a stand-alone form]",
                                         "Review MVR and background results; [adverse-action steps if you decline based on them]", "[Drug screen, if that is your policy and your state allows]",
                                         "Add them to the commercial auto policy before they drive", "Order uniform, phone, keys, fuel card; set up app login"]),
             ("7. Day-1 paperwork [U.S. placeholders; confirm with your payroll provider]",
              ["Form I-9 with ID documents; employer section within 3 business days", "Federal W-4 and [state withholding form]", "Direct deposit and emergency contact",
               "Handbook acknowledgment (Field-Tech-Handbook-Starter.docx)", "New-hire report to [STATE] within [20] days", "Workers' comp coverage confirmed; required posters and notices up",
               "[Written pay-rate / payday notice if your state requires one]"]),
             ("8. First 30 days", ["Follow 30-Day-Onboarding-Plan.docx: shadow, supervised, solo with check-ins", "Daily 2-minute check-in calls in weeks 3–4",
                                   "Sign-off sheet complete before they run solo", "30-day review; set the 90-day raise target"]),
             ("Reminders", ["Ask everyone the same questions; write down the answers", "Do not ask about age, family, health, national origin or arrests",
                            "Keep applications and notes for [1 year] even for people you did not hire", "Update the tracker's stage as you go; the summary tab shows where candidates stall"])]
    story = [Paragraph("Hiring Checklist", P_TITLE),
             Paragraph("From \"we need help\" to a tech running solo, in the order it actually happens", P_SUB),
             P(f"<i>{escape(LEGAL)}</i>", P_SMALL)]
    t = Table([[col(left), col(right)]], colWidths=[3.3 * inch, 3.3 * inch])
    t.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (0, 0), 10), ("TOPPADDING", (0, 0), (-1, -1), 0)]))
    story.append(t)
    return story


# --------------------------------------------------------------- TRACKER XLSX --
STAGES = ["Applied", "Screened", "Interviewed", "Ride-along", "Offer", "Hired", "Rejected"]
SOURCES = ["Indeed", "Facebook", "Craigslist", "Referral", "Walk-in", "Truck / sign", "Other"]
POSITIONS = ["Pool Tech", "Lawn Crew Lead", "House Cleaner", "Pressure Washing Tech", "Pest Tech", "Other"]
SCREEN = ["Pass", "Maybe", "Fail"]
N_ROWS = 100
FIRST = 5
LAST = FIRST + N_ROWS - 1

EXAMPLES = [
    ["2026-09-01", "Marcus Bell", "555-0101", "Pool Tech", "Indeed", "Hired", "Pass", 84, 90, "Started 9/15", "CPO cert; strong on reliability"],
    ["2026-09-02", "Dana Ruiz", "555-0102", "Pool Tech", "Referral", "Ride-along", "Pass", 78, "", "Ride-along Thu", "Referred by Marcus"],
    ["2026-09-03", "Tyler Nguyen", "555-0103", "Lawn Crew Lead", "Facebook", "Rejected", "Fail", "", "", "", "Suspended license"],
    ["2026-09-04", "Keisha Grant", "555-0104", "House Cleaner", "Indeed", "Interviewed", "Pass", 71, "", "Decide by Fri", "Good examples; check references"],
    ["2026-09-08", "Luis Herrera", "555-0105", "Pressure Washing Tech", "Craigslist", "Screened", "Maybe", "", "", "Call back after 9/20", "Wants $26; top of range is $25"],
    ["2026-09-09", "Sam Okafor", "555-0106", "Pest Tech", "Indeed", "Offer", "Pass", 88, 93, "Offer sent 9/18", "Pending MVR"],
    ["2026-09-10", "Jordan Price", "555-0107", "Pool Tech", "Truck / sign", "Applied", "", "", "", "Screen call 9/12", ""],
    ["2026-09-11", "Ana Sousa", "555-0108", "House Cleaner", "Referral", "Rejected", "Pass", 52, "", "", "Weak on customer questions"],
]


def build_tracker(path):
    wb = Workbook()
    start_here_sheet(wb, "Applicant Tracker", [
        "Go to the Applicants tab and add a row for every person who texts or applies, the day they do it. Eight example rows show how; delete them when you start.",
        "Use the dropdowns for Position, Source, Stage and Screen result so the Summary tab can count them. Type over the example values.",
        "Enter the Interview score (0–100 from the Interview Scorecard) and the Ride-along score (percentage from the Ride-Along Evaluation) when you have them. The Avg score column fills itself.",
        "Move each person's Stage as they progress: Applied → Screened → Interviewed → Ride-along → Offer → Hired, or Rejected at any point. Put the next action and date in Next step.",
        "Check the Summary tab weekly: how many people are at each stage, which sources send applicants who actually get hired, and average scores by source.",
    ], tips=["The sheet has room for 100 applicants. To add more, insert rows above the last row so the formulas and dropdowns extend.",
             "Sort or filter the Applicants table by Stage to see who needs a call today.",
             "Keep rejected applicants in the sheet; you may need the record later, and Rejected rows still count in the source statistics."])

    ws = wb.create_sheet("Applicants")
    title_block(ws, "Applicants", "One row per person. Blue cells are yours; grey cells calculate.", 13)
    headers = ["No.", "Date applied", "Name", "Phone", "Position", "Source", "Stage", "Screen result", "Interview score (0–100)",
               "Ride-along score (0–100)", "Avg score", "Next step / date", "Notes"]
    header_row(ws, 4, headers)
    for i in range(N_ROWS):
        r = FIRST + i
        c = ws.cell(row=r, column=1, value=i + 1); c.font = F_NOTE; c.alignment = CENTER; c.border = BORDER
        for col in "BCDEFGHIJLM":
            input_cell(ws, f"{col}{r}", None)
        ws[f"B{r}"].number_format = "yyyy-mm-dd"
        calc_cell(ws, f"K{r}", f'=IF(COUNT(I{r}:J{r})=0,"",AVERAGE(I{r}:J{r}))', "0")
        ws[f"K{r}"].alignment = CENTER
    for i, ex in enumerate(EXAMPLES):
        r = FIRST + i
        vals = [datetime.date.fromisoformat(ex[0])] + ex[1:]
        for j, v in enumerate(vals):
            col = "BCDEFGHIJLM"[j]
            ws[f"{col}{r}"].value = v if v != "" else None
    dropdown(ws, f"E{FIRST}:E{LAST}", POSITIONS)
    dropdown(ws, f"F{FIRST}:F{LAST}", SOURCES)
    dropdown(ws, f"G{FIRST}:G{LAST}", STAGES)
    dropdown(ws, f"H{FIRST}:H{LAST}", SCREEN)
    dv = DataValidation(type="whole", operator="between", formula1="0", formula2="100", allow_blank=True,
                        error="Enter a score from 0 to 100", errorTitle="Score"); ws.add_data_validation(dv); dv.add(f"I{FIRST}:J{LAST}")
    ws.conditional_formatting.add(f"G{FIRST}:G{LAST}", CellIsRule(operator="equal", formula=['"Hired"'], fill=PatternFill("solid", fgColor="D1FAE5"), font=Font(bold=True, color="065F46")))
    ws.conditional_formatting.add(f"G{FIRST}:G{LAST}", CellIsRule(operator="equal", formula=['"Rejected"'], fill=PatternFill("solid", fgColor="E5E7EB"), font=Font(color="6B7280")))
    ws.conditional_formatting.add(f"G{FIRST}:G{LAST}", CellIsRule(operator="equal", formula=['"Offer"'], fill=PatternFill("solid", fgColor="CCFBF1")))
    ws.conditional_formatting.add(f"A{FIRST}:M{LAST}", FormulaRule(formula=[f'$G{FIRST}="Rejected"'], font=Font(color="9CA3AF")))
    legend(ws, 3, 12)
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:M{LAST}"
    set_widths(ws, {"A": 5, "B": 12, "C": 20, "D": 13, "E": 20, "F": 13, "G": 13, "H": 12, "I": 13, "J": 13, "K": 10, "L": 22, "M": 34})

    ss = wb.create_sheet("Summary")
    title_block(ss, "Summary", "Counts and averages update automatically from the Applicants tab.", 7)
    A = "Applicants"
    rng = lambda col: f"{A}!${col}${FIRST}:${col}${LAST}"
    label(ss, "A4", "Pipeline by stage", bold=True)
    header_row(ss, 5, ["Stage", "People", "% of all applicants"])
    for i, st in enumerate(STAGES):
        r = 6 + i
        label(ss, f"A{r}", st); ss[f"A{r}"].border = BORDER
        calc_cell(ss, f"B{r}", f'=COUNTIF({rng("G")},A{r})', "0")
        calc_cell(ss, f"C{r}", f'=IF($B$13=0,0,B{r}/$B$13)', PCT)
    r = 6 + len(STAGES)
    label(ss, f"A{r}", "Total applicants", bold=True); ss[f"A{r}"].border = BORDER
    calc_cell(ss, f"B{r}", f'=COUNTA({rng("C")})', "0", bold=True)
    calc_cell(ss, f"C{r}", "=IF(B13=0,0,1)", PCT, bold=True)
    tot = f"$B${r}"
    label(ss, "A15", "Funnel", bold=True)
    header_row(ss, 16, ["Step", "Rate", "How it is calculated"])
    funnel = [("Reached interview or later", f'=IF({tot}=0,0,(COUNTIF({rng("G")},"Interviewed")+COUNTIF({rng("G")},"Ride-along")+COUNTIF({rng("G")},"Offer")+COUNTIF({rng("G")},"Hired"))/{tot})', "Interviewed + Ride-along + Offer + Hired ÷ all applicants"),
              ("Hired", f'=IF({tot}=0,0,COUNTIF({rng("G")},"Hired")/{tot})', "Hired ÷ all applicants"),
              ("Still in process", f'=IF({tot}=0,0,({tot}-COUNTIF({rng("G")},"Hired")-COUNTIF({rng("G")},"Rejected"))/{tot})', "Everyone not yet Hired or Rejected ÷ all applicants")]
    for i, (name, f, how) in enumerate(funnel):
        r = 17 + i
        label(ss, f"A{r}", name); ss[f"A{r}"].border = BORDER
        calc_cell(ss, f"B{r}", f, PCT)
        note(ss, f"C{r}", how); ss.merge_cells(f"C{r}:G{r}")
    label(ss, "A22", "By source", bold=True)
    header_row(ss, 23, ["Source", "Applicants", "Hired", "Hire rate", "Avg interview score", "Avg ride-along score", "Avg score (all)"])
    for i, src in enumerate(SOURCES):
        r = 24 + i
        label(ss, f"A{r}", src); ss[f"A{r}"].border = BORDER
        calc_cell(ss, f"B{r}", f'=COUNTIF({rng("F")},A{r})', "0")
        calc_cell(ss, f"C{r}", f'=COUNTIFS({rng("F")},A{r},{rng("G")},"Hired")', "0")
        calc_cell(ss, f"D{r}", f'=IF(B{r}=0,0,C{r}/B{r})', PCT)
        calc_cell(ss, f"E{r}", f'=IFERROR(AVERAGEIFS({rng("I")},{rng("F")},A{r}),"–")', "0")
        calc_cell(ss, f"F{r}", f'=IFERROR(AVERAGEIFS({rng("J")},{rng("F")},A{r}),"–")', "0")
        calc_cell(ss, f"G{r}", f'=IFERROR(AVERAGEIFS({rng("K")},{rng("F")},A{r}),"–")', "0")
        for col in "EFG":
            ss[f"{col}{r}"].alignment = CENTER
    r = 24 + len(SOURCES)
    label(ss, f"A{r}", "All sources", bold=True); ss[f"A{r}"].border = BORDER
    calc_cell(ss, f"B{r}", f"=SUM(B24:B{r-1})", "0", bold=True)
    calc_cell(ss, f"C{r}", f"=SUM(C24:C{r-1})", "0", bold=True)
    calc_cell(ss, f"D{r}", f"=IF(B{r}=0,0,C{r}/B{r})", PCT, bold=True)
    calc_cell(ss, f"E{r}", f'=IFERROR(AVERAGE({rng("I")}),"–")', "0", bold=True)
    calc_cell(ss, f"F{r}", f'=IFERROR(AVERAGE({rng("J")}),"–")', "0", bold=True)
    calc_cell(ss, f"G{r}", f'=IFERROR(AVERAGE({rng("K")}),"–")', "0", bold=True)
    note(ss, f"A{r+2}", "A source with a high applicant count and a low hire rate is costing you screening time. A source with few applicants and a high hire rate (usually referrals) deserves a bigger bonus.")
    ss.merge_cells(f"A{r+2}:G{r+2}"); ss.row_dimensions[r + 2].height = 42
    set_widths(ss, {"A": 26, "B": 12, "C": 12, "D": 12, "E": 18, "F": 20, "G": 16})
    wb.save(path)


# ==================================================================== main ==
DOCS = [
    ("Job-Ad-Templates", "Job Ad Templates", "Five honest, copy-and-paste ads for field techs, with pay ranges and text-to-apply", job_ads),
    ("Phone-Screen-Script", "Phone Screen Script", "Ten minutes and eight knock-out questions before you spend an hour in person", phone_screen),
    ("Interview-Scorecard", "Interview Scorecard", "Ten behavioral questions for solo field work, scored 1–5 with a weighted total", scorecard),
    ("Ride-Along-Evaluation", "Ride-Along Evaluation", "Score a candidate during a paid trial day", ride_along),
    ("Offer-Letter", "Offer Letter", "Plain-English offer with pay, schedule, contingencies and acceptance", offer_letter),
    ("30-Day-Onboarding-Plan", "30-Day Onboarding Plan", "Week by week from paperwork to solo route, with a sign-off sheet", onboarding),
    ("Field-Tech-Handbook-Starter", "Field Tech Handbook (Starter)", "Short policies a small field crew will actually read", handbook),
]


def main():
    if OUT.exists():
        shutil.rmtree(OUT)
    OUT.mkdir(parents=True)
    docx_paths = []
    for slug, title, subtitle, fn in DOCS:
        p = OUT / f"{slug}.docx"; render_docx(p, title, subtitle, fn()); docx_paths.append(p); print(f"   wrote {p.name}")
    converted = soffice_convert(docx_paths)
    for slug, title, subtitle, fn in DOCS:
        p = OUT / f"{slug}.docx"
        if p in converted:
            print(f"   pdf   {slug}.pdf (LibreOffice)")
        else:
            render_pdf(p.with_suffix(".pdf"), title, subtitle, fn()); print(f"   pdf   {slug}.pdf (reportlab)")
    ck = OUT / "Hiring-Checklist.pdf"
    build_pdf(pdf_doc(ck, "Hiring Checklist"), checklist_story()); print(f"   wrote {ck.name} (reportlab)")
    build_tracker(OUT / "Applicant-Tracker.xlsx"); print("   wrote Applicant-Tracker.xlsx")


if __name__ == "__main__":
    main()
