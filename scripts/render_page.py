"""Renders the first interesting page of a product file to PNG.

usage: python3 scripts/render_page.py <input.(xlsx|docx|pdf)> <out.png> [--sheet NAME] [--zoom 2.0]
For .xlsx, every sheet except the chosen one (default: the second sheet) is hidden before
LibreOffice exports to PDF, so the preview shows the tool rather than the Start Here page.
"""
import os, pathlib, shutil, subprocess, sys, tempfile

src = pathlib.Path(sys.argv[1]); out = pathlib.Path(sys.argv[2])
sheet = sys.argv[sys.argv.index("--sheet") + 1] if "--sheet" in sys.argv else None
zoom = float(sys.argv[sys.argv.index("--zoom") + 1]) if "--zoom" in sys.argv else 2.0
tmp = pathlib.Path(tempfile.mkdtemp())
env = dict(os.environ, HOME=str(tmp / "home"))

def to_pdf(path: pathlib.Path) -> pathlib.Path:
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(tmp), str(path)],
                   check=True, env=env, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
    pdf = tmp / (path.stem + ".pdf")
    if not pdf.exists(): raise SystemExit(f"LibreOffice did not produce {pdf}")
    return pdf

if src.suffix.lower() == ".xlsx":
    import openpyxl
    wb = openpyxl.load_workbook(src)
    names = wb.sheetnames
    target = sheet if sheet in names else (names[1] if len(names) > 1 else names[0])
    for ws in wb.worksheets:
        ws.sheet_state = "visible" if ws.title == target else "hidden"
        if ws.title == target:
            ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
            ws.sheet_properties.pageSetUpPr.fitToPage = True
            ws.page_setup.orientation = "landscape"
    wb.active = names.index(target)
    work = tmp / src.name; wb.save(work)
    pdf = to_pdf(work)
elif src.suffix.lower() == ".docx":
    pdf = to_pdf(src)
elif src.suffix.lower() == ".pdf":
    pdf = src
else:
    raise SystemExit(f"Unsupported file type: {src.suffix}")

import fitz  # PyMuPDF
doc = fitz.open(pdf)
page = doc[0]
pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
out.parent.mkdir(parents=True, exist_ok=True)
pix.save(str(out))
print(f"{src.name} → {out} ({pix.width}x{pix.height}, page 1 of {doc.page_count})")
shutil.rmtree(tmp, ignore_errors=True)
