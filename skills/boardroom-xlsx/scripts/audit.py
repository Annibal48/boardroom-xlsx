#!/usr/bin/env python3
"""
Boardroom XLSX - audit a workbook for spreadsheet "slop".

Usage:
    python audit.py workbook.xlsx            # markdown report
    python audit.py workbook.xlsx --json     # machine-readable

Read-only: never modifies the file. See ../references/anti-patterns.md.
"""
from __future__ import annotations

import argparse
import colorsys
import json
import os
import re
import sys
import zipfile
from collections import Counter, defaultdict

from openpyxl import load_workbook

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from corporate_style import has_emoji  # noqa: E402

PENALTY = {"high": 12, "medium": 6, "low": 2}
ACRONYMS = {"EBITDA", "EBIT", "VAT", "IVA", "EUR", "USD", "GBP", "FY", "YTD", "MTD", "KPI", "P&L", "CAPEX", "OPEX", "NIF", "CIF", "IBAN", "SII", "AEAT", "N43", "ID"}
TOTAL_RE = re.compile(r"^\s*(sub)?total|^\s*(net|closing|grand|saldo final|suma|tesorer[ií]a final)\b", re.I)


def _rgb(color) -> str | None:
    if color is None or color.type != "rgb" or not isinstance(color.rgb, str):
        return None
    v = color.rgb[-6:]
    return v.upper() if re.fullmatch(r"[0-9A-Fa-f]{6}", v) else None


def _hsv(hex6: str):
    r, g, b = (int(hex6[i:i + 2], 16) / 255 for i in (0, 2, 4))
    return colorsys.rgb_to_hsv(r, g, b)


def aggressive(hex6: str) -> bool:
    """
    Loud colours: vivid mid/bright tones (Excel's default blue, green, orange,
    red, purple) or strongly tinted pastels (yellow highlighter). Dark muted tones
    like navy #1F3A5F and soft tints like #E9EEF4 pass.
    """
    _, s, v = _hsv(hex6)
    return (s > 0.45 and v > 0.55) or (v > 0.85 and s > 0.30)


def _is_number(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def package_features(path: str) -> dict:
    """Things openpyxl cannot round-trip: charts, images, pivots, macros."""
    feats = {"charts": 0, "images": 0, "pivots": 0, "macros": False, "slicers": 0}
    try:
        with zipfile.ZipFile(path) as z:
            for n in z.namelist():
                if n.startswith("xl/charts/chart"):
                    feats["charts"] += 1
                elif n.startswith("xl/media/"):
                    feats["images"] += 1
                elif n.startswith("xl/pivotTables/"):
                    feats["pivots"] += 1
                elif n.startswith("xl/slicers/"):
                    feats["slicers"] += 1
                elif n.endswith("vbaProject.bin"):
                    feats["macros"] = True
    except zipfile.BadZipFile:
        pass
    return feats


def audit_sheet(ws) -> list[dict]:
    findings: list[dict] = []

    def add(sev, code, msg, n=None):
        findings.append({"severity": sev, "code": code, "message": msg, "count": n})

    cells = [c for row in ws.iter_rows() for c in row if c.value is not None]
    if not cells:
        return findings
    num_cells = [c for c in cells if _is_number(c.value)]
    txt_cells = [c for c in cells if isinstance(c.value, str) and not c.value.startswith("=")]

    # 3 gridlines
    if ws.sheet_view.showGridLines is not False:
        add("medium", "gridlines", "Gridlines are visible.")

    # 5 merged cells
    merges = list(ws.merged_cells.ranges)
    if merges:
        add("high", "merged", f"{len(merges)} merged range(s) (e.g. {merges[0].coord}).", len(merges))

    # 1/4 fills
    fills = Counter()
    saturated = Counter()
    filled_cells = 0
    for c in cells:
        if c.fill is not None and c.fill.fill_type == "solid":
            h = _rgb(c.fill.fgColor) or _rgb(c.fill.start_color)
            if h and h not in ("FFFFFF",):
                filled_cells += 1
                fills[h] += 1
                if aggressive(h):
                    saturated[h] += 1
    if saturated:
        top = ", ".join(f"#{h}" for h, _ in saturated.most_common(4))
        add("high", "saturated_fill", f"Loud fill colours in {sum(saturated.values())} cells ({top}).", sum(saturated.values()))
    if len(fills) > 2:
        add("high", "rainbow_fills", f"{len(fills)} distinct fill colours; corporate style allows two (header band + one highlight).", len(fills))
    elif filled_cells > 0.25 * len(cells) and len(cells) > 20:
        add("medium", "heavy_fills", f"{filled_cells} of {len(cells)} non-empty cells have a fill.", filled_cells)

    # 2 borders everywhere
    bordered = 0
    for c in cells:
        b = c.border
        sides = sum(1 for s in (b.left, b.right, b.top, b.bottom) if s is not None and s.style)
        if sides >= 3:
            bordered += 1
    if len(cells) > 12 and bordered > 0.5 * len(cells):
        add("high", "all_borders", f"{bordered} of {len(cells)} cells are boxed with borders.", bordered)

    # 12 fonts / sizes ; 21 bold everywhere
    names = Counter(c.font.name for c in cells if c.font is not None)
    sizes = Counter(c.font.sz for c in cells if c.font is not None and c.font.sz)
    bold = sum(1 for c in cells if c.font is not None and c.font.b)
    if len(names) > 1:
        add("medium", "fonts", f"{len(names)} font families: {', '.join(str(n) for n in names)}.", len(names))
    if len(sizes) > 4:
        add("medium", "sizes", f"{len(sizes)} font sizes in use.", len(sizes))
    # bold on detail figures (rows that are not totals) is the real smell
    row_label = {}
    for c in txt_cells:
        row_label.setdefault(c.row, c.value)
    detail_nums = [c for c in num_cells + [c for c in cells if isinstance(c.value, str) and c.value.startswith("=")]
                   if not TOTAL_RE.search(row_label.get(c.row, "")) and not re.search(r"\bnet\b|neto", row_label.get(c.row, ""), re.I)]
    bold_detail = sum(1 for c in detail_nums if c.font is not None and c.font.b)
    if len(detail_nums) > 12 and bold_detail > 0.3 * len(detail_nums):
        add("medium", "bold_everywhere", f"{bold_detail} of {len(detail_nums)} detail figures are bold.", bold_detail)
    font_colours = Counter()
    for c in cells:
        h = _rgb(c.font.color) if c.font is not None else None
        if h and aggressive(h):
            font_colours[h] += 1
    if font_colours:
        add("medium", "coloured_text", f"Loud coloured text in {sum(font_colours.values())} cells ({', '.join('#' + h for h, _ in font_colours.most_common(3))}).", sum(font_colours.values()))

    # 6 centred numbers
    centred = sum(1 for c in num_cells if c.alignment is not None and c.alignment.horizontal in ("center", "centerContinuous"))
    if centred:
        add("medium", "centred_numbers", f"{centred} numeric cells are centred.", centred)

    # 7 mixed formats per column ; 8 negatives ; 9 zeros ; 10 General decimals
    by_col = defaultdict(Counter)
    neg_bad = zero_bad = general_dec = 0
    for c in num_cells:
        f = c.number_format or "General"
        by_col[c.column][f] += 1
        if c.is_date:
            continue
        if f == "General" and isinstance(c.value, float) and abs(c.value - round(c.value)) > 1e-9:
            general_dec += 1
        if "%" not in f and f != "General" and ";" not in f and c.value < 0:
            neg_bad += 1
        if "[Red]" in f or "[RED]" in f:
            neg_bad += 1
        if c.value == 0 and f.count(";") < 2:
            zero_bad += 1
    mixed_cols = [col for col, cnt in by_col.items() if len([k for k in cnt if not k.startswith(("d", "m", "y"))]) > 1]
    if mixed_cols:
        add("high", "mixed_formats", f"{len(mixed_cols)} column(s) mix number formats.", len(mixed_cols))
    if neg_bad:
        add("medium", "negatives", f"{neg_bad} negative values not shown in parentheses (or shown in red).", neg_bad)
    if general_dec:
        add("medium", "general_decimals", f"{general_dec} numbers with decimals use the General format.", general_dec)
    if zero_bad:
        add("low", "zeros", f"{zero_bad} zeros displayed as 0 instead of a dash.", zero_bad)

    # 11 emojis ; 13 all caps
    emo = sum(1 for c in txt_cells if has_emoji(c.value))
    if emo:
        add("high", "emojis", f"{emo} cells contain emojis or icons.", emo)
    caps = 0
    for c in txt_cells:
        words = [w for w in re.findall(r"[A-Za-zÁÉÍÓÚÑáéíóúñ&]{3,}", c.value)]
        if len(words) >= 2 and all(w.isupper() and w not in ACRONYMS for w in words):
            caps += 1
    if caps:
        add("medium", "all_caps", f"{caps} text cells are in ALL CAPS.", caps)

    # 14 title/units ; 15 A1 start ; 16 freeze
    first = min(cells, key=lambda c: (c.row, c.column))
    if first.row == 1 and first.column == 1:
        add("low", "a1_start", "Content starts in A1 (no margin column/row).")
    first_text_row = min((c.row for c in txt_cells), default=None)
    first_row_cells = sum(1 for c in cells if c.row == first_text_row)
    if first_text_row is None or first_row_cells > 2:
        add("medium", "no_title", "No title block (title / entity / units) above the table.")
    if ws.max_row > 25 and not ws.freeze_panes:
        add("low", "no_freeze", "Long table without frozen header.")

    # 17 conditional formatting
    cf_kinds = Counter()
    for rng in ws.conditional_formatting:
        for rule in rng.rules:
            cf_kinds[rule.type] += 1
    loud = {k: v for k, v in cf_kinds.items() if k in ("colorScale", "dataBar", "iconSet")}
    if loud:
        add("medium", "cond_format", "Decorative conditional formatting: " + ", ".join(f"{k}×{v}" for k, v in loud.items()) + ".", sum(loud.values()))

    # 18 hard-coded totals
    hard_totals = 0
    for row in ws.iter_rows():
        labels = [c for c in row if isinstance(c.value, str) and not c.value.startswith("=")]
        if labels and TOTAL_RE.search(labels[0].value):
            nums = [c for c in row if _is_number(c.value)]
            if len(nums) >= 2:
                hard_totals += 1
    if hard_totals:
        add("high", "hardcoded_totals", f"{hard_totals} total row(s) contain typed numbers instead of formulas.", hard_totals)

    # 19 tab colour
    tc = ws.sheet_properties.tabColor
    if tc is not None and _rgb(tc) and aggressive(_rgb(tc)):
        add("low", "tab_colour", f"Loud sheet tab colour (#{_rgb(tc)}).")

    # 20 ragged widths (numeric columns)
    widths = []
    for col in sorted(by_col):
        from openpyxl.utils import get_column_letter
        w = ws.column_dimensions[get_column_letter(col)].width
        if w:
            widths.append(w)
    if len(widths) >= 3 and max(widths) - min(widths) > 10:
        add("low", "ragged_widths", f"Numeric column widths range from {min(widths):.0f} to {max(widths):.0f}.")

    return findings


def score(findings: list[dict]) -> int:
    return max(0, 100 - sum(PENALTY[f["severity"]] for f in findings))


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("path")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    wb = load_workbook(args.path)  # formulas as written
    report = {"file": os.path.basename(args.path), "package": package_features(args.path), "sheets": []}
    for ws in wb.worksheets:
        f = audit_sheet(ws)
        report["sheets"].append({"sheet": ws.title, "score": score(f), "findings": f})
    scores = [s["score"] for s in report["sheets"] if s["findings"] or True]
    report["score"] = round(sum(scores) / len(scores)) if scores else 100

    if args.json:
        print(json.dumps(report, indent=2, ensure_ascii=False))
        return

    order = {"high": 0, "medium": 1, "low": 2}
    print(f"# Boardroom XLSX audit — {report['file']}\n")
    print(f"**Overall score: {report['score']}/100**  (85+ presentable · <60 needs a full restyle)\n")
    p = report["package"]
    keep = [f"{v} {k}" for k, v in p.items() if k != "macros" and v] + (["macros"] if p["macros"] else [])
    if keep:
        print(f"> Contains {', '.join(keep)}. openpyxl does not preserve these: restyle a copy and re-add them, "
              f"or apply the style manually in Excel.\n")
    for s in report["sheets"]:
        print(f"## {s['sheet']} — {s['score']}/100\n")
        if not s["findings"]:
            print("No issues found.\n")
            continue
        for f in sorted(s["findings"], key=lambda x: order[x["severity"]]):
            print(f"- **{f['severity'].upper()}** `{f['code']}` — {f['message']}")
        print()


if __name__ == "__main__":
    main()
