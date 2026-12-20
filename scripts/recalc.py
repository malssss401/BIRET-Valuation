"""Recalculate the model with headless LibreOffice and fail loudly on any formula error.

The committed workbook (model/) is written by openpyxl and recalculates when opened in Excel.
This script makes a calculated copy in build/ that the memo and README generators read.
"""
import shutil
import subprocess
import sys
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "model" / "BIRET_Valuation_Model.xlsx"
OUT_DIR = ROOT / "build"
ERRORS = ("#VALUE!", "#DIV/0!", "#REF!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "Err:")


def main() -> int:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        print("[recalc] LibreOffice (soffice) not found", file=sys.stderr)
        return 1
    OUT_DIR.mkdir(exist_ok=True)
    subprocess.run([soffice, "--headless", "--calc", "--convert-to", "xlsx", "--outdir", str(OUT_DIR), str(SRC)],
                   check=True, capture_output=True, timeout=180)
    out = OUT_DIR / SRC.name
    wb = load_workbook(out, data_only=True)
    bad = [f"{ws.title}!{c.coordinate}={c.value}" for ws in wb.worksheets for row in ws.iter_rows() for c in row
           if isinstance(c.value, str) and c.value.startswith(ERRORS)]
    if bad:
        print(f"[recalc] {len(bad)} formula errors, e.g. {bad[:10]}", file=sys.stderr)
        return 1
    if wb["Dashboard"]["D15"].value is None:
        print("[recalc] Dashboard target is empty — recalculation did not run", file=sys.stderr)
        return 1
    print(f"[recalc] OK — target ₹{wb['Dashboard']['D15'].value:,.2f}, no formula errors")
    return 0


if __name__ == "__main__":
    sys.exit(main())
