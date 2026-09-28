"""Builds the free Home-Service Pricing Cheat Sheet (3-page PDF) into files/."""
from __future__ import annotations
import sys, pathlib
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1] / "_build"))
from helpers import *  # noqa

HERE = pathlib.Path(__file__).resolve().parent
OUT = HERE / "files"; OUT.mkdir(exist_ok=True)
P_BIG = ParagraphStyle("big", parent=P_BODY, fontName="Helvetica-Bold", fontSize=12.5, leading=17, textColor=colors.HexColor("#" + NAVY), alignment=1, spaceBefore=4, spaceAfter=8)

def box(paras, bg="#EAF2F8"):
    t = Table([[paras]], colWidths=[6.5 * inch])
    t.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#D1D5DB")), ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor(bg)), ("LEFTPADDING", (0, 0), (-1, -1), 10), ("RIGHTPADDING", (0, 0), (-1, -1), 10), ("TOPPADDING", (0, 0), (-1, -1), 8), ("BOTTOMPADDING", (0, 0), (-1, -1), 8)]))
    return t

P_B9 = ParagraphStyle("b9", parent=P_BODY, fontSize=9.5, leading=13, spaceAfter=4)
P_S8 = ParagraphStyle("s8", parent=P_SMALL, fontSize=8.5, leading=11)
P_HW = ParagraphStyle("hw", parent=P_S8, fontName="Helvetica-Bold", textColor=colors.white)

def tbl(headers, rows, widths, fs=9, pad=2.5, wrap=False):
    if wrap:
        rows = [[Paragraph(c, P_S8) for c in r] for r in rows]; headers = [Paragraph(h, P_HW) for h in headers]
    t = pdf_table(headers, rows, [w * inch for w in widths], font_size=fs)
    t.setStyle(TableStyle([("TOPPADDING", (0, 0), (-1, -1), pad), ("BOTTOMPADDING", (0, 0), (-1, -1), pad)]))
    return t

def build():
    pdf = OUT / "Home-Service-Pricing-Cheat-Sheet.pdf"
    doc = pdf_doc(pdf, "Home-Service Pricing Cheat Sheet")
    s = [Paragraph("Home-Service Pricing Cheat Sheet", P_TITLE),
         Paragraph("The formula, two worked examples, 2026 ballpark ranges, the seven mistakes and a rate-check worksheet. Price from your costs, not from the cheapest competitor.", P_SUB),
         Paragraph("The pricing formula", P_H1),
         box([Paragraph("Price = (Labor + Overhead + Materials) ÷ (1 − Target margin)", P_BIG),
              Paragraph("<b>1. Fully loaded labor per hour</b> = wage × 1.25 (payroll taxes, workers comp, paid downtime). Doing the work yourself? Use what you'd pay a replacement, never $0. Labor time always includes drive time.", P_B9),
              Paragraph("<b>2. Overhead per stop or job</b> = monthly overhead (truck, insurance, software, phone, licenses, marketing) ÷ stops or jobs per month.", P_B9),
              Paragraph("<b>3. Materials</b> = chemicals, consumables, equipment fuel and disposal, per visit or job.", P_B9),
              Paragraph("<b>4. Target margin</b> = what the business keeps after those three. Recurring route work 30–40%; project work 40–55%, because quoting, callbacks and rain days are unpaid.", P_B9)]),
         Spacer(1, 6),
         Paragraph("Worked example 1: weekly pool service (monthly rate)", P_H2),
         tbl(["Line", "Math", "Result"], [
             ["Labor per visit", "35 min incl. drive = 0.58 hr × $25/hr ($20 wage × 1.25)", "$14.58"],
             ["Overhead per stop", "$3,000 monthly overhead ÷ 500 stops per month", "$6.00"],
             ["Chemicals per visit", "Chlorine, acid, tabs, occasional shock", "$6.00"],
             ["Cost per visit", "14.58 + 6.00 + 6.00", "$26.58"],
             ["Cost per month", "× 4.33 visits per month (52 weeks ÷ 12)", "$115.10"],
             ["Price at 35% margin", "$115.10 ÷ (1 − 0.35)", "$177.08"],
             ["Rate card", "Round to a deliberate number", "$180 / month"],
         ], [1.6, 3.7, 1.2]),
         Paragraph("Cross-check: $180 ÷ 2.53 truck hours = <b>$71 per hour</b>. If your target is $75+, the price is $190 or the stop needs to be 5 minutes faster.", P_SMALL),
         Paragraph("Worked example 2: driveway pressure wash (one-off job)", P_H2),
         tbl(["Line", "Math", "Result"], [
             ["Labor", "2.0 hr incl. setup, drive and rinse-down × $30/hr fully loaded", "$60.00"],
             ["Overhead per job", "$3,000 monthly overhead ÷ 60 jobs per month", "$50.00"],
             ["Materials", "Surfactant, degreaser, washer fuel, wear on tips and hose", "$15.00"],
             ["Cost per job", "60 + 50 + 15", "$125.00"],
             ["Price at 45% margin", "$125 ÷ (1 − 0.45)", "$227.27"],
             ["Quote", "Round up; add $40–$60 for oil spots or a third-car width", "$235 (min. $175)"],
         ], [1.6, 3.7, 1.2]),
         Paragraph("Cross-check: $235 ÷ 2 hours = <b>$117 per hour</b>. Project work needs $100+ per hour because a third of the week goes to quoting, driving to look at jobs and weather.", P_SMALL),
         PageBreak(),
         Paragraph("Typical 2026 US price ranges by service", P_H1),
         box([Paragraph("<b>Ballpark ranges only.</b> Prices vary by market (coastal metros run 20–40% above these, rural markets below), by property size and by what's included. Use them to sanity-check your formula, never to replace it.", P_B9)], "#FFF7E6"),
         Spacer(1, 6),
         tbl(["Service", "Unit", "Ballpark range", "What moves it"], [
             ["Weekly pool service (residential, chemicals included)", "per month", "$150–$300", "Pool size, spa, screened vs. open, trees, salt system. Chem-only plans $100–$160."],
             ["Lawn mowing (mow, trim, edge, blow)", "per visit", "$45–$85 up to ¼ acre; $85–$150 for ½–1 acre", "Lot size, obstacles, gates, bagging, weekly vs. biweekly. Fertilizer and weed programs separate."],
             ["House cleaning, recurring standard clean (2–3 bed / 2 bath)", "per visit", "$120–$250", "Square footage, pets, frequency, add-ons. Initial deep clean $250–$500; move-out $300–$600; hourly $40–$75 per cleaner-hour."],
             ["Driveway pressure wash (2-car)", "per job", "$150–$350", "Square footage, oil and rust stains, sealing. Walks and patios $0.15–$0.40 per sq ft."],
             ["House wash (soft wash, siding)", "per job", "$250–$450 one-story; $350–$700 two-story", "Square footage, height, mildew load. Roof wash $400–$1,000+ as an add-on."],
             ["Quarterly pest control (general pests, exterior focus)", "per quarter", "$120–$225", "Square footage, interior service, initial visit $150–$350. Monthly plans $50–$90; rodent and termite separate."],
         ], [1.9, 0.75, 1.55, 2.3], wrap=True),
         Paragraph("Reading the table", P_H2),
         Paragraph("Formula puts you above the range? Look at time per stop and overhead before you cut margin. Below it? You're probably underpaying yourself or ignoring drive time. New operators should quote mid-range with a real minimum, then move up as reviews come in. Being cheapest only works with the lowest costs, and a one-truck operator never has them.", P_B9),
         Paragraph("Minimums that keep small jobs from losing money", P_H2),
         tbl(["Trade", "Suggested minimum"], [
             ["Pool service", "Minimum monthly rate (e.g. $150) even for small pools; one-time cleanups from $150"],
             ["Lawn care", "Minimum per visit (e.g. $45) regardless of lot size; no one-off mows under $75"],
             ["Cleaning", "Minimum per visit (e.g. $120) or a 3-hour minimum"],
             ["Pressure washing", "Trip minimum (e.g. $175); bundle driveway + walkway instead of quoting each"],
             ["Pest control", "Initial service at 1.5–2× the recurring rate; no single treatments under $125"],
         ], [1.6, 4.9]),
         PageBreak(),
         Paragraph("The 7 pricing mistakes new operators make", P_H1)]
    mistakes = [
        ("Pricing off the competitor's number.", "You don't know their costs, their route density or whether they're making money. Half of them aren't. Price from your formula, then compare."),
        ("Paying yourself $0 in the math.", "If labor is \"free\" every job looks profitable until you try to hire the first helper, and then nothing does. Put a real wage in from day one."),
        ("Ignoring drive time.", "Drive time is labor. A route with 12-minute gaps needs a higher rate than one with 4-minute gaps, or the same rate and a smaller service area."),
        ("No minimum charge.", "Small jobs cost the same to quote, schedule and drive to. A trip or monthly minimum is the easiest fix for a bad month."),
        ("Pricing recurring work by the visit.", "A month has 4.33 weeks, not 4. Charge a flat monthly rate: easier on autopay, no drop in short months, and the customer stops counting visits."),
        ("Discounting instead of reducing scope.", "When someone says it's too much, take something out (biweekly, fewer rooms, front yard only). A discount teaches them the price was made up."),
        ("Never raising rates.", "Costs go up every year; a rate that doesn't is a pay cut. Put an annual review date in the service agreement and send the notice 30 days out, every year."),
    ]
    for i, (h, t) in enumerate(mistakes, 1):
        s.append(Paragraph(f"<b>{i}. {h}</b> {t}", P_B9))
    s += [Paragraph("Quick rate-check worksheet", P_H1),
          Paragraph("Fill in one service. Ten minutes, and you'll know whether the rate on your card is a rate or a guess.", P_B9),
          tbl(["", "Your numbers"], [
              ["Service and unit (per visit / per month / per job)", "______________________________"],
              ["A. Wage per hour × 1.25 = fully loaded labor per hour", "$________ × 1.25 = $________"],
              ["B. Minutes per visit including drive ÷ 60 = hours", "________ min ÷ 60 = ________ hr"],
              ["C. Labor cost per visit = A × B", "$________"],
              ["D. Monthly overhead ÷ stops or jobs per month = overhead per stop", "$________ ÷ ________ = $________"],
              ["E. Materials per visit", "$________"],
              ["F. Cost per visit = C + D + E", "$________"],
              ["G. Visits per month (weekly 4.33, biweekly 2.17, one-off 1) × F = cost per month", "________ × F = $________"],
              ["H. Target margin (recurring 30–40%, project 40–55%)", "________ %"],
              ["I. Price = G ÷ (1 − H)", "$________"],
              ["J. Rounded rate card price", "$________"],
              ["K. Revenue per truck hour = J ÷ (B × visits per month)", "$________ / hr"],
          ], [4.2, 2.3], fs=8.5, pad=3),
          Paragraph("If K is under $60 for route work or under $100 for project work, go back to B (time per stop) and J (price), in that order. The full Rate Review Calculator, price-increase letters and startup planner are at routeready.co.", P_SMALL)]
    build_pdf(doc, s); print("   Home-Service-Pricing-Cheat-Sheet.pdf")
    import pymupdf
    n = len(pymupdf.open(str(pdf))); print(f"   pages: {n}" + ("" if n == 3 else "  <-- WARNING: expected 3"))

if __name__ == "__main__":
    for f in OUT.glob("*"): f.unlink()
    build()
