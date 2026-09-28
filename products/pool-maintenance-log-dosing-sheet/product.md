---
name: Pool Maintenance Log & Chemical Dosing Sheet
tagline: Log every visit, dose by the gallon, and catch bad water before it turns green.
price: 14
category: operations
formats: [Excel, Google Sheets, PDF]
industries: [pool]
features:
  - Dosing calculator sized to the pool's gallons for liquid chlorine, cal-hypo, muriatic acid, baking soda, calcium chloride, stabilizer and salt
  - Pool volume calculator for rectangle, oval, round and kidney pools, with a known-volume override
  - Target ranges that switch automatically for chlorine vs salt and plaster vs vinyl
  - 52-week log that turns any out-of-range reading red and tracks chlorine and acid cost
  - LSI (Langelier) calculator with balanced / corrosive / scaling result and a "where each pH lands" table
  - Filter and equipment schedule that calculates next-due dates and flags overdue items
  - "Printable PDF: 12-week visit log, dosing cheat sheet and route-stop checklist, in chlorine and salt versions"
includes:
  - "Pool-Maintenance-Log-and-Dosing.xlsx — Pool Profile, Dosing Calculator, LSI Calculator, Weekly Log, Filter & Equipment"
  - "Pool-Service-Log-Printable.pdf — clipboard log sheet, cheat sheet and checklist for chlorine and salt pools (5 pages)"
faq:
  - q: Does it work in Google Sheets?
    a: Yes. Upload the .xlsx to Google Drive, open with Sheets and choose File → Save as Google Sheets. Formulas, dropdowns and the red out-of-range highlighting carry over.
  - q: Can I change the dosing factors?
    a: Yes. The factors (10 fl oz of 12.5% chlorine per ppm per 10,000 gal, 1.5 lb baking soda per 10 ppm TA, and so on) are blue cells on the Dosing Calculator sheet. Change one and every dose updates.
  - q: How accurate is the acid dose?
    a: It uses the standard approximation that acid demand scales with total alkalinity (8 fl oz of 31.45% acid lowers pH 0.1 per 10,000 gal at TA 100). Real pools vary, so it tells you to dose, wait four hours and retest.
  - q: One file per pool?
    a: Either keep one master and change the Pool Profile per stop, or Save As a copy for each customer so each one keeps its own 52-week log and equipment history.
keywords: [pool maintenance log, pool chemical dosing calculator, LSI calculator, pool service log sheet, chlorine dosing chart, salt pool log, pool water chemistry spreadsheet]
order: 8
active: true
previewSheet: Dosing Calculator

---
This is the sheet a pool tech actually needs at the truck: type the pool's gallons once, and every dose on every visit is sized for that pool. Enter the reading and the target for free chlorine, pH, alkalinity, calcium, stabilizer or salt, and it gives you the answer in fluid ounces, pounds, cups or 40-lb bags, with a one-line note on how to add it. When a parameter can only be lowered by draining, it says so instead of guessing.

The Pool Profile does the setup. Pick plaster, pebble, vinyl or fiberglass and chlorine or salt, and the target ranges for FC, CC, pH, TA, CH, CYA, salt and phosphates set themselves (FC 2–4 on chlorine, 3–5 on salt; CH 200–400 on plaster, 175–225 on vinyl, and so on). Those ranges drive the Weekly Log, where any reading outside the range turns red the moment you type it. The summary at the top of the log keeps season averages, how many weeks each parameter was out of range, total chlorine and acid used, and what it cost at your prices.

The LSI Calculator turns pH, temperature, calcium, alkalinity (corrected for CYA) and TDS into a saturation index and tells you whether the water is balanced, corrosive or scaling and what to adjust first. A small table under it shows where the index would land at each pH so you can see how much room you have before you touch the acid.

The Filter & Equipment sheet holds the pump, filter, cell and heater details, the clean-filter pressure and the PSI that triggers a clean, and a service schedule with intervals in days. Next-due dates, days remaining and an overdue flag calculate from today's date. A short service history sits underneath.

The PDF is for the clipboard: a 12-week handwritten log per pool with the target ranges printed under the headings, a one-page dosing cheat sheet, and a route-stop checklist (skim, baskets, brush, vacuum, test, dose, PSI check, equipment, gate, door hanger). Each comes in a chlorine version and a salt version.
