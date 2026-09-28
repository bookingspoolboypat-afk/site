"""Shared "content blocks" renderer: one list of blocks -> .docx (python-docx) and .pdf
(LibreOffice when available, otherwise reportlab from the same blocks).

Block types: ("h1"|"h2"|"h3", text), ("p", text), ("pb", bold text), ("small", text),
("center", text[, size]), ("bullets", [..]), ("nums", [..]), ("checks", [..]),
("table", headers, rows[, widths_in]), ("fill", label[, chars]), ("fill2", [(l, r), ..]),
("sig", [left, right]), ("box", [lines]), ("pagebreak",), ("spacer",).
[BRACKETED] placeholders are highlighted yellow in both outputs.
"""
from __future__ import annotations
import pathlib, re, shutil, subprocess, tempfile
from helpers import *  # noqa
from docx.enum.text import WD_COLOR_INDEX, WD_BREAK
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_ROW_HEIGHT_RULE

PH = re.compile(r"(\[[^\]]+\])")
YELLOW = "#FFF176"
PDF_METHOD: dict[str, str] = {}

# ------------------------------------------------------------------ helpers --
def rich(par, text: str, bold=None, italic=None, size=None, color=None, align=None):
    """Adds text to a docx paragraph; every [PLACEHOLDER] is yellow-highlighted."""
    for part in PH.split(text):
        if not part:
            continue
        r = par.add_run(part)
        if bold is not None: r.bold = bold
        if italic is not None: r.italic = italic
        if size: r.font.size = Pt(size)
        if color: r.font.color.rgb = RGBColor.from_string(color)
        if PH.fullmatch(part): r.font.highlight_color = WD_COLOR_INDEX.YELLOW
    if align == "center": par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    return par

def rtable(d, headers, rows, widths=None, header=True):
    t = d.add_table(rows=1 if header else 0, cols=len(headers)); t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
    if header:
        for i, h in enumerate(headers):
            c = t.rows[0].cells[i]; c.text = ""
            run = c.paragraphs[0].add_run(h); run.bold = True; run.font.color.rgb = RGBColor.from_string(WHITE)
            shade(c, NAVY)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ""; rich(cells[i].paragraphs[0], str(v))
    if widths:
        for i, w in enumerate(widths): t.columns[i].width = Inches(w)  # grid widths (LibreOffice)
        for row in t.rows:
            for i, w in enumerate(widths): row.cells[i].width = Inches(w)
    if len(t.rows) <= 10:  # keep short tables on one page
        for row in t.rows[:-1]:
            for c in row.cells:
                for para in c.paragraphs: para.paragraph_format.keep_with_next = True
    d.add_paragraph()
    return t

def render_docx(title, subtitle, blocks, path):
    d = new_doc(title, subtitle)
    pf = d.styles["Normal"].paragraph_format; pf.space_after = Pt(6); pf.line_spacing = 1.05
    for b in blocks:
        k = b[0]
        if k in ("h1", "h2", "h3"):
            rich(d.add_heading("", int(k[1])), b[1])
        elif k == "p":
            rich(d.add_paragraph(), b[1])
        elif k == "pb":
            rich(d.add_paragraph(), b[1], bold=True)
        elif k == "small":
            rich(d.add_paragraph(), b[1], italic=True, size=9, color="6B7280")
        elif k == "center":
            rich(d.add_paragraph(), b[1], bold=True, size=b[2] if len(b) > 2 else 14, color=NAVY, align="center")
        elif k == "bullets":
            for it in b[1]: rich(d.add_paragraph(style="List Bullet"), it).paragraph_format.space_after = Pt(2)
        elif k == "nums":
            for it in b[1]: rich(d.add_paragraph(style="List Number"), it).paragraph_format.space_after = Pt(2)
        elif k == "checks":
            for it in b[1]:
                p = d.add_paragraph(); p.add_run("☐  ").font.size = Pt(12); rich(p, it); p.paragraph_format.space_after = Pt(2)
        elif k == "table":
            for para in d.paragraphs[-2:]: para.paragraph_format.keep_with_next = True
            rtable(d, b[1], b[2], b[3] if len(b) > 3 else None)
        elif k == "fill":
            p = d.add_paragraph(); rich(p, f"{b[1]}: ", bold=True); p.add_run("_" * (b[2] if len(b) > 2 else 45))
        elif k == "fill2":
            t = d.add_table(rows=0, cols=2); t.autofit = False
            for a, c in b[1]:
                cells = t.add_row().cells
                for cell, lab in ((cells[0], a), (cells[1], c)):
                    cell.width = Inches(3.25); cell.text = ""
                    if lab: rich(cell.paragraphs[0], f"{lab}: ", bold=True); cell.paragraphs[0].add_run("_" * 22)
            d.add_paragraph()
        elif k == "sig":
            t = d.add_table(rows=1, cols=2); t.autofit = False
            for i, lab in enumerate(b[1]):
                c = t.rows[0].cells[i]; c.width = Inches(3.25); c.text = ""
                c.paragraphs[0].add_run("\n" + "_" * 30 + "\n"); rich(c.paragraphs[0], lab, size=9, color="6B7280")
            d.add_paragraph()
        elif k == "box":
            t = d.add_table(rows=1, cols=1); t.style = "Table Grid"; c = t.rows[0].cells[0]; shade(c, LIGHT); c.text = ""
            for i, line in enumerate(b[1]):
                p = c.paragraphs[0] if i == 0 else c.add_paragraph()
                rich(p, line, bold=(i == 0))
            d.add_paragraph()
        elif k == "pagebreak":
            d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        elif k == "spacer":
            d.add_paragraph()
        else:
            raise ValueError(k)
    d.save(path)
    return d

def esc(t: str) -> str:
    return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

def rl(text: str) -> str:
    return PH.sub(lambda m: f'<font backColor="{YELLOW}">{m.group(1)}</font>', esc(text))

P_HEADW = ParagraphStyle("hw", parent=P_BODY, fontName="Helvetica-Bold", textColor=colors.white, fontSize=9.5, leading=12, spaceAfter=0)
P_CELL = ParagraphStyle("cell", parent=P_BODY, fontSize=9.5, leading=12, spaceAfter=0)
P_BUL = ParagraphStyle("bul", parent=P_BODY, leftIndent=16, bulletIndent=4, spaceAfter=3)
P_CENTER = ParagraphStyle("ctr", parent=P_BODY, alignment=1, fontName="Helvetica-Bold", textColor=colors.HexColor("#" + NAVY))

P_HEADW_S = ParagraphStyle("hws", parent=P_HEADW, fontSize=8.5, leading=10.5)
P_CELL_S = ParagraphStyle("cells", parent=P_CELL, fontSize=8.5, leading=10.5)
def rl_table(headers, rows, widths=None, header=True, small=False):
    data = []; hs, cs = (P_HEADW_S, P_CELL_S) if small else (P_HEADW, P_CELL)
    if header: data.append([Paragraph(rl(h), hs) for h in headers])
    for r in rows: data.append([Paragraph(rl(str(v)), cs) for v in r])
    cw = [w * inch for w in widths] if widths else None
    t = Table(data, colWidths=cw, repeatRows=1 if header else 0)
    style = [("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#D1D5DB")), ("VALIGN", (0, 0), (-1, -1), "TOP"),
             ("LEFTPADDING", (0, 0), (-1, -1), 5), ("RIGHTPADDING", (0, 0), (-1, -1), 5),
             ("TOPPADDING", (0, 0), (-1, -1), 3 if small else 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 3 if small else 4)]
    if header: style.append(("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#" + NAVY)))
    t.setStyle(TableStyle(style))
    return t

def blocks_to_story(title, subtitle, blocks):
    s = [Paragraph(rl(title), P_TITLE)]
    if subtitle: s.append(Paragraph(rl(subtitle), P_SUB))
    for b in blocks:
        k = b[0]
        if k == "h1": s.append(Paragraph(rl(b[1]), P_H1))
        elif k in ("h2", "h3"): s.append(Paragraph(rl(b[1]), P_H2))
        elif k == "p": s.append(Paragraph(rl(b[1]), P_BODY))
        elif k == "pb": s.append(Paragraph("<b>" + rl(b[1]) + "</b>", P_BODY))
        elif k == "small": s.append(Paragraph(rl(b[1]), P_SMALL))
        elif k == "center": s.append(Paragraph(f'<font size="{b[2] if len(b) > 2 else 14}">' + rl(b[1]) + "</font>", P_CENTER))
        elif k == "bullets": s += [Paragraph(rl(i), P_BUL, bulletText="•") for i in b[1]]
        elif k == "nums": s += [Paragraph(rl(i), P_BUL, bulletText=f"{n}.") for n, i in enumerate(b[1], 1)]
        elif k == "checks": s += [Paragraph("☐&nbsp;&nbsp;" + rl(i), P_CHECK) for i in b[1]]
        elif k == "table": s.append(rl_table(b[1], b[2], b[3] if len(b) > 3 else None)); s.append(Spacer(1, 8))
        elif k == "fill": s.append(Paragraph("<b>" + rl(b[1]) + ":</b> " + "_" * (b[2] if len(b) > 2 else 45), P_BODY))
        elif k == "fill2":
            rows = [[Paragraph(("<b>" + rl(a) + ":</b> " + "_" * 22) if a else "", P_CELL), Paragraph(("<b>" + rl(c) + ":</b> " + "_" * 22) if c else "", P_CELL)] for a, c in b[1]]
            t = Table(rows, colWidths=[3.25 * inch, 3.25 * inch]); t.setStyle(TableStyle([("BOTTOMPADDING", (0, 0), (-1, -1), 8)])); s.append(t)
        elif k == "sig":
            t = Table([[Paragraph("<br/>" + "_" * 30 + "<br/>" + rl(l), P_SMALL) for l in b[1]]], colWidths=[3.25 * inch, 3.25 * inch]); s.append(t)
        elif k == "box":
            paras = [Paragraph(("<b>" + rl(l) + "</b>") if i == 0 else rl(l), P_CELL) for i, l in enumerate(b[1])]
            t = Table([[paras]], colWidths=[6.5 * inch]); t.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#D1D5DB")), ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#" + LIGHT)), ("LEFTPADDING", (0, 0), (-1, -1), 8), ("TOPPADDING", (0, 0), (-1, -1), 6), ("BOTTOMPADDING", (0, 0), (-1, -1), 6)]))
            s.append(t); s.append(Spacer(1, 8))
        elif k == "pagebreak": s.append(PageBreak())
        elif k == "spacer": s.append(Spacer(1, 10))
    return s

_SOFFICE_OK: bool | None = None
def soffice_ok() -> bool:
    global _SOFFICE_OK
    if _SOFFICE_OK is None:
        _SOFFICE_OK = False
        if shutil.which("soffice"):
            with tempfile.TemporaryDirectory() as td:
                probe = pathlib.Path(td) / "probe.docx"; Document().save(probe)
                try:
                    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", td, str(probe)], capture_output=True, timeout=180)
                    _SOFFICE_OK = (pathlib.Path(td) / "probe.pdf").exists()
                except Exception:
                    _SOFFICE_OK = False
        print(f"   LibreOffice available: {_SOFFICE_OK}")
    return _SOFFICE_OK

def docx_to_pdf(docx_path: pathlib.Path, fallback) -> None:
    pdf = docx_path.with_suffix(".pdf")
    if soffice_ok():
        subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(docx_path.parent), str(docx_path)], capture_output=True, timeout=240)
        if pdf.exists():
            PDF_METHOD[pdf.name] = "libreoffice"; return
    fallback(pdf); PDF_METHOD[pdf.name] = "reportlab"

def build_doc(name: str, title: str, subtitle: str, blocks: list, out_dir: pathlib.Path):
    path = out_dir / f"{name}.docx"
    render_docx(title, subtitle, blocks, path)
    def fb(pdf):
        build_pdf(pdf_doc(pdf, title), blocks_to_story(title, subtitle, blocks))
    docx_to_pdf(path, fb)
    print(f"   {name}.docx / .pdf")

