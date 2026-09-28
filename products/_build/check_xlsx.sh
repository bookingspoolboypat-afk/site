#!/usr/bin/env bash
# Recalculates an .xlsx with LibreOffice and prints any cells containing errors.
# Usage: products/_build/check_xlsx.sh path/to/file.xlsx
set -euo pipefail
f="$1"; tmp=$(mktemp -d)
soffice --headless --calc --convert-to xlsx --outdir "$tmp" "$f" >/dev/null 2>&1
python3 - "$tmp/$(basename "$f")" <<'PY'
import sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
bad = []
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("#"):
                bad.append(f"{ws.title}!{c.coordinate}={c.value}")
print("ERRORS:", bad if bad else "none")
PY
rm -rf "$tmp"
