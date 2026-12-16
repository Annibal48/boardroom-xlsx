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
import warnings
import zipfile
from collections import Counter, defaultdict

from openpyxl import load_workbook

# openpyxl warns that it drops x14 data validations; package_features() reports them instead.
warnings.filterwarnings("ignore", message="Data Validation extension is not supported")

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


FEATURE_LABELS = {
    "charts": "chart(s)", "images": "picture(s)", "pivots": "pivot table part(s)", "slicers": "slicer(s)",
    "ext_validations": "drop-down list(s) stored as Excel 2010 extensions",
    "ext_cond_formats": "conditional format(s) stored as Excel 2010 extensions",
    "sparklines": "sparkline group(s)",
    "shapes": "shape(s) or text box(es)",
    "dynamic_arrays": "dynamic array formula(s) (spilling ranges; openpyxl turns them into fixed arrays)",
}
# openpyxl drops these and restyle.py cannot rebuild them: it stops unless --force.
# Pictures (logos) are kept when Pillow is installed; shapes and text boxes never are.
LOST_FEATURES = ("charts", "images", "shapes", "pivots", "slicers", "ext_cond_formats", "sparklines", "dynamic_arrays")
_ANCHOR_RE = re.compile(r"<(?:\w+:)?(?:twoCellAnchor|oneCellAnchor|absoluteAnchor)\b.*?</(?:\w+:)?(?:twoCellAnchor|oneCellAnchor|absoluteAnchor)>", re.S)
_FIRST_RE = re.compile(r"<(?:\w+:)?(from|to|pos|ext|clientData|pic|graphicFrame|sp|grpSp|cxnSp|contentPart)\b")


def pictures_kept() -> bool:
    """openpyxl reads pictures back only through Pillow; without it they are dropped."""
    try:
        import PIL  # noqa: F401
        return True
    except ImportError:
        return False


def drawing_objects(xml: str) -> tuple[int, int]:
    """(pictures, shapes) anchored in one drawing part; charts are counted apart."""
    pics = shapes = 0
    for a in _ANCHOR_RE.finditer(xml):
        kinds = [m.group(1) for m in _FIRST_RE.finditer(a.group(0))]
        obj = next((k for k in kinds if k not in ("from", "to", "pos", "ext", "clientData")), None)
        if obj == "pic":
            pics += 1
        elif obj in ("sp", "grpSp", "cxnSp", "contentPart"):
            shapes += 1
    return pics, shapes


def lost_features(feats: dict) -> list[str]:
    return [f"{feats[k]} {FEATURE_LABELS[k]}" for k in LOST_FEATURES
            if feats.get(k) and not (k == "images" and pictures_kept())]


def package_features(path: str) -> dict:
    """
    Things openpyxl cannot round-trip: charts, images, pivots, slicers, macros and
    the Excel 2010 extensions inside sheet XML (drop-down lists that point to another
    sheet, extended conditional formats, sparklines). restyle.py rebuilds the
    drop-down lists; the rest would be lost.
    """
    feats = {"charts": 0, "images": 0, "shapes": 0, "pivots": 0, "macros": False, "slicers": 0,
             "ext_validations": 0, "ext_cond_formats": 0, "sparklines": 0, "dynamic_arrays": 0}
    try:
        with zipfile.ZipFile(path) as z:
            has_metadata = "xl/metadata.xml" in z.namelist()
            for n in z.namelist():
                if n.startswith("xl/charts/chart"):
                    feats["charts"] += 1
                elif n.startswith("xl/drawings/") and n.endswith(".xml") and "/_rels/" not in n:
                    pics, shapes = drawing_objects(z.read(n).decode("utf-8", "ignore"))
                    feats["images"] += pics
                    feats["shapes"] += shapes
                elif n.startswith("xl/pivotTables/"):
                    feats["pivots"] += 1
                elif n.startswith("xl/slicers/"):
                    feats["slicers"] += 1
                elif n.endswith("vbaProject.bin"):
                    feats["macros"] = True
                elif n.startswith("xl/worksheets/") and n.endswith(".xml"):
                    x = z.read(n).decode("utf-8", "ignore")
                    feats["ext_validations"] += x.count("<x14:dataValidation ")
                    feats["ext_cond_formats"] += x.count("<x14:conditionalFormatting")
                    feats["sparklines"] += x.count("<x14:sparklineGroup ")
                    if has_metadata:   # cm="…" points to the dynamic-array metadata part
                        feats["dynamic_arrays"] += len(re.findall(r'<c\b[^>]*\bcm="\d+"', x))
    except zipfile.BadZipFile:
        pass
    return feats


def ext_validations(path: str) -> dict[str, list[dict]]:
    """
    Data validations that Excel stores as x14 extensions (typically a drop-down list
    whose source is on another sheet). openpyxl drops them on load; restyle.py uses
    this to write them back as standard validations. Returns {sheet title: [rule]}.
    """
    out: dict[str, list[dict]] = {}
    try:
        z = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, FileNotFoundError):
        return out
    with z:
        wbx = z.read("xl/workbook.xml").decode("utf-8", "ignore")
        rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8", "ignore")
        targets = {}
        for m in re.finditer(r"<Relationship\b[^>]*>", rels):
            tag = m.group(0)
            rid = re.search(r'\bId="([^"]+)"', tag)
            tgt = re.search(r'\bTarget="([^"]+)"', tag)
            if rid and tgt:
                t = tgt.group(1).lstrip("/")
                targets[rid.group(1)] = t if t.startswith("xl/") else "xl/" + t
        for m in re.finditer(r"<sheet\b[^>]*>", wbx):
            tag = m.group(0)
            name = re.search(r'\bname="([^"]+)"', tag)
            rid = re.search(r'\br:id="([^"]+)"', tag)
            if not (name and rid) or rid.group(1) not in targets:
                continue
            try:
                x = z.read(targets[rid.group(1)]).decode("utf-8", "ignore")
            except KeyError:
                continue
            rules = []
            for dv in re.finditer(r"<x14:dataValidation\b([^>]*)>(.*?)</x14:dataValidation>", x, re.S):
                attrs = dict(re.findall(r'(\w+)="([^"]*)"', dv.group(1)))
                body = dv.group(2)
                f1 = re.search(r"<x14:formula1>\s*<xm:f>(.*?)</xm:f>", body, re.S)
                f2 = re.search(r"<x14:formula2>\s*<xm:f>(.*?)</xm:f>", body, re.S)
                sq = re.search(r"<xm:sqref>(.*?)</xm:sqref>", body, re.S)
                if not sq:
                    continue
                unesc = lambda s: s.replace("&quot;", '"').replace("&apos;", "'").replace("&lt;", "<") \
                    .replace("&gt;", ">").replace("&amp;", "&")  # noqa: E731
                rules.append({"attrs": {k: unesc(v) for k, v in attrs.items()},
                              "formula1": unesc(f1.group(1)) if f1 else None,
                              "formula2": unesc(f2.group(1)) if f2 else None,
                              "sqref": sq.group(1).strip()})
            if rules:
                out[unesc_name(name.group(1))] = rules
    return out


def unesc_name(s: str) -> str:
    return s.replace("&amp;", "&").replace("&apos;", "'").replace("&quot;", '"').replace("&lt;", "<").replace("&gt;", ">")


_NUMERIC_TEXT = re.compile(r"^\s*\(?-?[\d.,\s]*\d[\d.,\s]*\)?\s*%?\s*$|^\s*[-–]\s*$")
# on a cover or form only what restyle.py changes there is judged: its layout is the content
FORM_CODES = {"gridlines", "fonts", "saturated_fill", "coloured_text", "emojis", "cond_format", "tab_colour"}


def is_form_sheet(ws) -> bool:
    """
    A cover or a form (title page with a revision box and a document block): many merged
    cells, few figures (typed as text too), little content. Its layout is the content.
    """
    vals = [c for c in ws._cells.values() if c.value is not None and str(c.value).strip() != ""]
    if not vals or len(vals) > 300:
        return False
    figures = sum(1 for c in vals if (isinstance(c.value, (int, float)) and not isinstance(c.value, bool))
                  or (isinstance(c.value, str) and (c.value.startswith("=") or _NUMERIC_TEXT.match(c.value))))
    return len(ws.merged_cells.ranges) >= 8 and figures <= max(3, 0.1 * len(vals))


def audit_sheet(ws) -> list[dict]:
    findings = _audit_sheet(ws)
    if is_form_sheet(ws):
        findings = [f for f in findings if f["code"] in FORM_CODES]
    return findings


def _audit_sheet(ws) -> list[dict]:
    findings: list[dict] = []

    def add(sev, code, msg, n=None):
        findings.append({"severity": sev, "code": code, "message": msg, "count": n})

    # stored cells only: iter_rows() would create every cell of a row formatted out to XFD
    cells = [ws._cells[k] for k in sorted(ws._cells) if ws._cells[k].value is not None]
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
    fill_cols = defaultdict(set)      # colour -> columns where it appears
    row_fills = defaultdict(Counter)  # row -> colour counts
    row_cells = Counter(c.row for c in cells)
    for c in cells:
        if c.fill is not None and c.fill.fill_type == "solid":
            h = _rgb(c.fill.fgColor) or _rgb(c.fill.start_color)
            if h and h not in ("FFFFFF",):
                filled_cells += 1
                fills[h] += 1
                fill_cols[h].add(c.column)
                row_fills[c.row][h] += 1
                if aggressive(h):
                    saturated[h] += 1
    if saturated:
        top = ", ".join(f"#{h}" for h, _ in saturated.most_common(4))
        add("high", "saturated_fill", f"Loud fill colours in {sum(saturated.values())} cells ({top}).", sum(saturated.values()))
    # Excel tables with a built-in Medium/Dark style: the same loud header band (pattern 1)
    loud_tables = [t.name for t in ws.tables.values()
                   if t.tableStyleInfo is not None and t.tableStyleInfo.name
                   and re.match(r"TableStyle(Medium|Dark)", t.tableStyleInfo.name)]
    if loud_tables:
        add("high", "table_style", f"{len(loud_tables)} Excel table(s) use a loud built-in style "
            f"({', '.join(loud_tables[:3])}{'…' if len(loud_tables) > 3 else ''}).", len(loud_tables))

    def status_mark(h: str) -> bool:
        # A muted tint on single cells of one or two columns (e.g. "to review"), never a row band.
        return (not aggressive(h) and len(fill_cols[h]) <= 2 and
                all(cnt[h] < max(2, 0.5 * row_cells[r]) for r, cnt in row_fills.items() if h in cnt))
    structural = [h for h in fills if not status_mark(h)]
    if len(structural) > 2:
        add("high", "rainbow_fills", f"{len(structural)} distinct fill colours; corporate style allows two (header band + one highlight).", len(structural))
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
    # symbol fonts (Wingdings faces, ticks) are pictures, not a second type family
    names = Counter(c.font.name for c in cells if c.font is not None and
                    (c.font.name or "").lower() not in {"wingdings", "wingdings 2", "wingdings 3", "webdings", "symbol", "marlett"})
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
    # Only structural text counts: title block, the first wide row (the header) and bold
    # labels (sections, totals). Data in capitals (bank or company names, codes) is content.
    first_wide = min((r for r, n in row_cells.items() if n >= 2), default=0)
    caps = 0
    for c in txt_cells:
        if not (c.row <= first_wide or (c.font is not None and c.font.b)):
            continue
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
    loud_rules = 0
    for rng in ws.conditional_formatting:
        for rule in rng.rules:
            dxf = rule.dxf
            if dxf is None:
                continue
            cols = []
            if dxf.fill is not None:
                cols += [_rgb(dxf.fill.bgColor), _rgb(dxf.fill.fgColor)]
            if dxf.font is not None:
                cols.append(_rgb(dxf.font.color))
            if any(h and aggressive(h) for h in cols):
                loud_rules += 1
    if loud or loud_rules:
        parts = [f"{k}×{v}" for k, v in loud.items()] + ([f"{loud_rules} rule(s) with loud colours"] if loud_rules else [])
        add("medium", "cond_format", "Decorative or loud conditional formatting: " + ", ".join(parts) + ".",
            sum(loud.values()) + loud_rules)

    # 18 hard-coded totals
    hard_totals = 0
    by_row = {}
    for c in cells:
        by_row.setdefault(c.row, []).append(c)
    for row in by_row.values():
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
    if hasattr(sys.stdout, "reconfigure"):   # em dashes and arrows on a Windows console
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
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
    lost = lost_features(p)
    if lost:
        print(f"> Contains {', '.join(lost)}. openpyxl does not preserve these, so restyle.py stops: "
              f"restyle a copy without them (--force) and re-add them, or apply the style manually in Excel.\n")
    if p.get("ext_validations"):
        print(f"> Contains {p['ext_validations']} {FEATURE_LABELS['ext_validations']}. "
              f"restyle.py writes them back as standard validations.\n")
    if p.get("macros"):
        print("> Contains macros. restyle.py keeps them and saves the copy as .xlsm.\n")
    forms = {ws.title for ws in wb.worksheets if is_form_sheet(ws)}
    for s in report["sheets"]:
        print(f"## {s['sheet']} — {s['score']}/100\n")
        if s["sheet"] in forms:
            print("Cover or form: layout (merged cells, frames, sizes) is not scored; fonts and colours are.\n")
        if not s["findings"]:
            print("No issues found.\n")
            continue
        for f in sorted(s["findings"], key=lambda x: order[x["severity"]]):
            print(f"- **{f['severity'].upper()}** `{f['code']}` — {f['message']}")
        print()


if __name__ == "__main__":
    main()
