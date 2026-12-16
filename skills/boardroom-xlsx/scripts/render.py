#!/usr/bin/env python3
"""
Boardroom XLSX - render each sheet of a workbook to PNG for a visual check.

Usage:
    python render.py workbook.xlsx [--out DIR] [--dpi 110]

Needs LibreOffice (soffice) and poppler (pdftoppm). Prints the PNG paths.
LibreOffice honours the print setup, so this is also a print preview.
"""
import argparse
import glob
import os
import shutil
import subprocess
import sys
import tempfile


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("path")
    ap.add_argument("--out", default=None)
    ap.add_argument("--dpi", type=int, default=110)
    a = ap.parse_args()

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice or not shutil.which("pdftoppm"):
        sys.exit("Needs LibreOffice (soffice) and pdftoppm on PATH.")
    out = a.out or os.path.splitext(a.path)[0] + "_png"
    os.makedirs(out, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp, a.path],
                       check=True, capture_output=True, timeout=180)
        pdf = glob.glob(os.path.join(tmp, "*.pdf"))[0]
        stem = os.path.join(out, os.path.splitext(os.path.basename(a.path))[0])
        subprocess.run(["pdftoppm", "-png", "-r", str(a.dpi), pdf, stem], check=True, timeout=180)
    for p in sorted(glob.glob(os.path.join(out, "*.png"))):
        print(p)


if __name__ == "__main__":
    main()
