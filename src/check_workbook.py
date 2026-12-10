"""Recalculate the workbook with LibreOffice (headless) and check it.

1. Every formula cell is scanned for Excel errors (#REF!, #DIV/0!, #N/A, #NAME?, #VALUE!).
2. Key figures are compared with the headline figures PSC publishes on its pay gaps page.

Run from the project root after build_workbook.py:
    python src/check_workbook.py
Needs LibreOffice (the `soffice` command) installed.
"""

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
BOOK = ROOT / "outputs" / "NZ_Public_Service_Pay_Gaps.xlsx"

# Published on https://www.publicservice.govt.nz/data/workforce-data/remuneration-pay/pay-gaps (accessed 10 Dec 2026).
# PSC rounds to one decimal place, so a match means equal after rounding.
PUBLISHED = {
    "Public Service gender pay gap, mean, 2026": ("Trends", "B31", 0.052),
    "Public Service gender pay gap, mean, 2025": ("Trends", "B30", 0.059),
    "Public Service gender pay gap, median, 2026": ("Trends", "D31", 0.026),
    "Public Service gender pay gap, median, 2025": ("Trends", "D30", 0.039),
    "Public Service gender pay gap, median, 2000": ("Trends", "D5", 0.167),
    "NZ workforce gender pay gap, median, 2026": ("Trends", "E31", 0.053),
    "Māori pay gap, 2026": ("Trends", "F31", 0.048),
    "Pacific pay gap, 2026": ("Trends", "G31", 0.166),
    "Asian pay gap, 2026": ("Trends", "H31", 0.127),
    "Highest agency gap, 2026 (Crown Law)": ("Agency_Gaps", "C6", 0.203),
    "Lowest agency gap, 2026 (Social Investment Agency)": ("Agency_Gaps", "C40", -0.055),
}

soffice = shutil.which("soffice") or shutil.which("libreoffice")
if not soffice:
    sys.exit("LibreOffice not found: install it to recalculate the workbook.")

with tempfile.TemporaryDirectory() as tmp:
    subprocess.run([soffice, "--headless", "--calc", "--convert-to", "xlsx", "--outdir", tmp, str(BOOK)],
                   check=True, capture_output=True)
    wb = load_workbook(Path(tmp) / BOOK.name, data_only=True)

    errors = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws.iter_rows() for c in row
              if isinstance(c.value, str) and c.value.startswith("#")]
    print(f"Formula errors after recalculation: {len(errors)}")
    for e in errors[:20]:
        print("  ", e)

    print("\nComparison with PSC published figures")
    mismatches = 0
    for label, (sheet, cell, published) in PUBLISHED.items():
        value = wb[sheet][cell].value
        ok = isinstance(value, (int, float)) and round(value, 3) == published
        mismatches += not ok
        shown = f"{value:.2%}" if isinstance(value, (int, float)) else value
        print(f"  {'OK ' if ok else 'DIFF'} {label}: workbook {shown}, PSC {published:.1%}")
    print(f"\n{mismatches} mismatch(es). See README for the explanation of any difference.")

sys.exit(1 if errors else 0)
