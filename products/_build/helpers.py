"""Shared styling helpers so every product looks like it came from the same shop.

Usage in a product build.py:
    import sys, pathlib
    sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1] / "_build"))
    from helpers import *
"""
from __future__ import annotations
import pathlib, datetime

BRAND = "Route Ready"
BRAND_URL = "routeready.co"
NAVY = "1F3A5F"       # headers
TEAL = "1E8A7A"       # accents
LIGHT = "EAF2F8"      # input cells
GREY = "F3F4F6"
WHITE = "FFFFFF"
DARK = "111827"

# ---------------------------------------------------------------- openpyxl --
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.comments import Comment

THIN = Side(style="thin", color="D1D5DB")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
F_TITLE = Font(name="Calibri", size=18, bold=True, color=NAVY)
F_SUB = Font(name="Calibri", size=11, italic=True, color="6B7280")
F_HEAD = Font(name="Calibri", size=11, bold=True, color=WHITE)
F_BOLD = Font(name="Calibri", size=11, bold=True, color=DARK)
F_BODY = Font(name="Calibri", size=11, color=DARK)
F_NOTE = Font(name="Calibri", size=10, italic=True, color="6B7280")
FILL_HEAD = PatternFill("solid", fgColor=NAVY)
FILL_INPUT = PatternFill("solid", fgColor=LIGHT)
FILL_CALC = PatternFill("solid", fgColor=GREY)
FILL_ACCENT = PatternFill("solid", fgColor=TEAL)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
MONEY = '"$"#,##0.00'
MONEY0 = '"$"#,##0'
PCT = '0.0%'
NUM1 = '0.0'

def title_block(ws, title: str, subtitle: str, width_cols: int = 8):
    ws["A1"] = title; ws["A1"].font = F_TITLE
    ws["A2"] = subtitle; ws["A2"].font = F_SUB
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=width_cols)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=width_cols)
    ws.row_dimensions[1].height = 28
    ws.sheet_view.showGridLines = False

def header_row(ws, row: int, headers: list[str], start_col: int = 1):
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + i, value=h)
        c.font = F_HEAD; c.fill = FILL_HEAD; c.alignment = CENTER; c.border = BORDER
    ws.row_dimensions[row].height = 30

def input_cell(ws, ref: str, value, fmt: str | None = None, note: str | None = None):
    c = ws[ref]; c.value = value; c.fill = FILL_INPUT; c.border = BORDER; c.font = F_BODY
    if fmt: c.number_format = fmt
    if note: c.comment = Comment(note, BRAND)
    return c

def calc_cell(ws, ref: str, formula: str, fmt: str | None = None, bold: bool = False):
    c = ws[ref]; c.value = formula; c.fill = FILL_CALC; c.border = BORDER
    c.font = F_BOLD if bold else F_BODY
    if fmt: c.number_format = fmt
    return c

def label(ws, ref: str, text: str, bold: bool = False):
    c = ws[ref]; c.value = text; c.font = F_BOLD if bold else F_BODY; c.alignment = LEFT
    return c

def note(ws, ref: str, text: str):
    c = ws[ref]; c.value = text; c.font = F_NOTE; c.alignment = LEFT
    return c

def set_widths(ws, widths: dict[str, float]):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

def legend(ws, row: int, col: int = 1):
    """Adds the blue=input / grey=calculated legend."""
    a = ws.cell(row=row, column=col, value="Blue cells = type here"); a.fill = FILL_INPUT; a.font = F_BODY; a.border = BORDER
    b = ws.cell(row=row, column=col + 1, value="Grey cells = calculated, don't edit"); b.fill = FILL_CALC; b.font = F_BODY; b.border = BORDER

def start_here_sheet(wb, product_name: str, steps: list[str], tips: list[str] | None = None):
    ws = wb.active; ws.title = "Start Here"
    title_block(ws, product_name, f"{BRAND} · {BRAND_URL} · licensed for use in your own business", 6)
    ws["A4"] = "How to use this tool"; ws["A4"].font = F_BOLD
    r = 5
    for i, s in enumerate(steps, 1):
        ws.cell(row=r, column=1, value=f"{i}.").font = F_BOLD
        c = ws.cell(row=r, column=2, value=s); c.font = F_BODY; c.alignment = LEFT
        r += 1
    r += 1
    legend(ws, r); r += 2
    if tips:
        ws.cell(row=r, column=1, value="Tips").font = F_BOLD; r += 1
        for t in tips:
            c = ws.cell(row=r, column=2, value=t); c.font = F_BODY; c.alignment = LEFT; r += 1
    r += 1
    ws.cell(row=r, column=1, value="Google Sheets: upload this file to Google Drive, open with Sheets, then File → Save as Google Sheets.").font = F_NOTE
    set_widths(ws, {"A": 5, "B": 95})
    return ws

def dropdown(ws, cell_range: str, options: list[str]):
    dv = DataValidation(type="list", formula1='"' + ",".join(options) + '"', allow_blank=True)
    ws.add_data_validation(dv); dv.add(cell_range)
    return dv

# ------------------------------------------------------------- python-docx --
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def new_doc(title: str, subtitle: str | None = None) -> Document:
    d = Document()
    for s in d.sections:
        s.top_margin = s.bottom_margin = Inches(1); s.left_margin = s.right_margin = Inches(1)
    st = d.styles["Normal"]; st.font.name = "Calibri"; st.font.size = Pt(11)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
    for lvl, size in ((1, 20), (2, 14), (3, 12)):
        h = d.styles[f"Heading {lvl}"]; h.font.name = "Calibri"; h.font.size = Pt(size); h.font.bold = True
        h.font.color.rgb = RGBColor.from_string(NAVY)
        h.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
    p = d.add_paragraph(); r = p.add_run(title); r.bold = True; r.font.size = Pt(22); r.font.color.rgb = RGBColor.from_string(NAVY)
    if subtitle:
        p2 = d.add_paragraph(); r2 = p2.add_run(subtitle); r2.italic = True; r2.font.color.rgb = RGBColor.from_string("6B7280")
    footer = d.sections[0].footer.paragraphs[0]
    footer.text = f"{title}  ·  Template by {BRAND} ({BRAND_URL}). Licensed for use in your own business."
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in footer.runs: run.font.size = Pt(8); run.font.color.rgb = RGBColor.from_string("9CA3AF")
    return d

def shade(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr(); shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hex_color); tcPr.append(shd)

def table(d: Document, headers: list[str], rows: list[list[str]], widths: list[float] | None = None):
    t = d.add_table(rows=1, cols=len(headers)); t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]; c.text = ""; run = c.paragraphs[0].add_run(h); run.bold = True
        run.font.color.rgb = RGBColor.from_string(WHITE); shade(c, NAVY)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row): cells[i].text = str(v)
    if widths:
        for row in t.rows:
            for i, w in enumerate(widths): row.cells[i].width = Inches(w)
    d.add_paragraph()
    return t

def fill_line(d: Document, label_text: str, width_chars: int = 40):
    p = d.add_paragraph(); r = p.add_run(f"{label_text}: "); r.bold = True; p.add_run("_" * width_chars)
    return p

def checkbox_list(d: Document, items: list[str]):
    for it in items:
        p = d.add_paragraph(); p.add_run("☐  ").font.size = Pt(12); p.add_run(it)

def bullet(d: Document, text: str, style: str = "List Bullet"):
    return d.add_paragraph(text, style=style)

def placeholder(d: Document, text: str):
    """Highlighted [BRACKETED] text the buyer replaces."""
    p = d.add_paragraph(); r = p.add_run(text); r.font.highlight_color = 7  # yellow
    return p

# -------------------------------------------------------------- reportlab --
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.lib import colors
from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
                                PageBreak, KeepTogether, ListFlowable, ListItem)

_ss = getSampleStyleSheet()
P_TITLE = ParagraphStyle("t", parent=_ss["Title"], fontName="Helvetica-Bold", fontSize=22, textColor=colors.HexColor("#" + NAVY), spaceAfter=6, alignment=0)
P_SUB = ParagraphStyle("s", parent=_ss["Normal"], fontName="Helvetica-Oblique", fontSize=10.5, textColor=colors.HexColor("#6B7280"), spaceAfter=14)
P_H1 = ParagraphStyle("h1", parent=_ss["Heading1"], fontName="Helvetica-Bold", fontSize=15, textColor=colors.HexColor("#" + NAVY), spaceBefore=14, spaceAfter=6)
P_H2 = ParagraphStyle("h2", parent=_ss["Heading2"], fontName="Helvetica-Bold", fontSize=12, textColor=colors.HexColor("#" + TEAL), spaceBefore=10, spaceAfter=4)
P_BODY = ParagraphStyle("b", parent=_ss["Normal"], fontName="Helvetica", fontSize=10.5, leading=15, spaceAfter=6)
P_SMALL = ParagraphStyle("sm", parent=P_BODY, fontSize=9, leading=12, textColor=colors.HexColor("#6B7280"))
P_CHECK = ParagraphStyle("ck", parent=P_BODY, leftIndent=18, firstLineIndent=-18, spaceAfter=3)

def _footer(canvas, doc):
    canvas.saveState(); canvas.setFont("Helvetica", 8); canvas.setFillColor(colors.HexColor("#9CA3AF"))
    canvas.drawString(inch, 0.6 * inch, f"{doc.title}  ·  {BRAND} ({BRAND_URL}). Licensed for use in your own business.")
    canvas.drawRightString(letter[0] - inch, 0.6 * inch, f"Page {doc.page}")
    canvas.restoreState()

def pdf_doc(path: str | pathlib.Path, title: str) -> SimpleDocTemplate:
    return SimpleDocTemplate(str(path), pagesize=letter, leftMargin=inch, rightMargin=inch,
                             topMargin=0.9 * inch, bottomMargin=0.9 * inch, title=title, author=BRAND)

def build_pdf(doc: SimpleDocTemplate, story: list):
    doc.build(story, onFirstPage=_footer, onLaterPages=_footer)

def pdf_table(headers: list[str], rows: list[list], col_widths=None, font_size=9.5):
    data = [headers] + rows
    t = Table(data, colWidths=col_widths, repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#" + NAVY)),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), font_size),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#D1D5DB")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F9FAFB")]),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 5), ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    return t

def checks(items: list[str]):
    return [Paragraph("☐&nbsp;&nbsp;" + i, P_CHECK) for i in items]

def P(text, style=P_BODY):
    return Paragraph(text, style)

def year() -> int:
    return datetime.date.today().year
