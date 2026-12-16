#!/usr/bin/env python3
"""
Boardroom XLSX - restyle an existing workbook in the corporate style (muted colour or greyscale).

Usage:
    python restyle.py input.xlsx [-o output.xlsx] [--spec spec.json] [--force]
                      [--theme slate|mono] [--no-shift] [--no-case] [--decimals auto|0|2]

Always writes a NEW file (default: <input>_boardroom.xlsx). Values and formulas are
kept; only formatting (and, unless --no-case / emoji stripping, cosmetic text)
changes.

The detector handles the common case: an optional title block, one header row,
label column(s) on the left, numeric columns to the right, optional section,
subtotal and total rows. When it guesses wrong, pass a spec (JSON) per sheet:

{
  "Cash flow": {
    "title": "Cash flow forecast", "subtitle": "Northwind Energy S.L.", "units": "EUR · Monthly",
    "header_row": 3,              # in the ORIGINAL file
    "label_cols": 1,              # number of label columns at the left of the table
    "section_rows": [5, 12],      # original row numbers
    "subtotal_rows": [10, 18],
    "grand_rows": [22],
    "total_cols": ["N"],          # original column letters
    "note_rows": [24],
    "decimals": 0,
    "skip": false                 # true = leave this sheet untouched
  }
}

openpyxl does not keep charts, images, pivot tables or slicers. If the file has
any, the script stops unless --force is given (they would be lost in the copy).
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import re
import sys

from openpyxl import load_workbook
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import column_index_from_string, get_column_letter

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import corporate_style as cs  # noqa: E402
from audit import package_features  # noqa: E402

TOTAL_RE = re.compile(r"^\s*(sub\s*-?\s*total|total|suma)\b", re.I)
GRAND_RE = re.compile(
    r"(grand total|total general|net cash|net change|closing|saldo final|tesorer[ií]a final|"
    r"cash at end|ending balance|resultado neto|net income|net profit|^\s*net\b|^\s*total\s*$)", re.I)
NOTE_RE = re.compile(r"^\s*(source|note|notes|fuente|nota|notas|\*|\(\d\))", re.I)
TOTAL_COL_RE = re.compile(r"^\s*(total|fy|ytd|año|year|acumulado|full year)\b", re.I)
ACRONYMS = {"EBITDA", "EBIT", "VAT", "IVA", "EUR", "USD", "GBP", "FY", "YTD", "MTD", "KPI", "P&L",
            "CAPEX", "OPEX", "NIF", "CIF", "IBAN", "SII", "AEAT", "N43", "ID", "S.L.", "S.A.", "SL", "SA",
            "S.L", "S.A", "S.L.U.", "BBVA", "CEO", "CFO", "IT", "HR", "Q1", "Q2", "Q3", "Q4", "H1", "H2", "UK", "US", "EU"}


# ------------------------------------------------------------ helpers -----
def is_num(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def is_formula(v) -> bool:
    return isinstance(v, str) and v.startswith("=")


def is_text(v) -> bool:
    return isinstance(v, str) and not v.startswith("=") and v.strip() != ""


def sentence_case(text: str) -> str:
    words = re.findall(r"[A-Za-zÁÉÍÓÚÜÑáéíóúüñ&.]+", text)
    letters = [w for w in words if len(w) >= 3 and w.upper() not in ACRONYMS]
    if len(letters) < 1 or not all(w.isupper() for w in letters):
        return text
    out, first = [], True
    for tok in re.split(r"(\s+)", text.lower()):
        if tok.strip() and tok.upper().strip(".,:;()") in ACRONYMS:
            tok = tok.upper()
        elif first and tok.strip():
            tok = tok[:1].upper() + tok[1:]
        if tok.strip():
            first = False
        out.append(tok)
    return "".join(out)


def clean_text(v, do_case: bool):
    if not is_text(v):
        return v
    v2 = cs.strip_emoji(v)
    return sentence_case(v2) if do_case else v2


def shift_blockers(wb, ws) -> str | None:
    """
    Moving a table is only safe when no reference can break. Returns the reason
    it is unsafe, or None when it is safe.
    """
    name = ws.title
    pat = re.compile(r"(^|[^A-Za-z0-9_])('?%s'?)!" % re.escape(name), re.I)
    for other in wb.worksheets:
        if other is ws:
            continue
        for row in other.iter_rows():
            for c in row:
                if is_formula(c.value) and pat.search(c.value):
                    return f"referenced from sheet '{other.title}'"
    try:
        for dn in wb.defined_names.values():
            if dn.attr_text and name in dn.attr_text:
                return "referenced by a defined name"
    except Exception:
        pass
    if getattr(ws, "defined_names", None) and len(ws.defined_names):
        return "has sheet-level defined names"
    if ws.data_validations.dataValidation:
        return "has data validation"
    for row in ws.iter_rows():
        for c in row:
            if is_formula(c.value) and ("!" in c.value or "$" in c.value or "[" in c.value):
                return "has absolute or cross-sheet references"
    return None


# ------------------------------------------------------------ detection ---
def detect(ws, spec: dict) -> dict | None:
    cells = {(c.row, c.column): c for row in ws.iter_rows() for c in row if c.value is not None and str(c.value).strip() != ""}
    if not cells:
        return None
    min_r = min(r for r, _ in cells)
    max_r = max(r for r, _ in cells)
    min_c = min(c for _, c in cells)
    max_c = max(c for _, c in cells)
    row_cells = {r: [c for (rr, c) in cells if rr == r] for r in range(min_r, max_r + 1)}
    width = max(len(v) for v in row_cells.values())

    header = spec.get("header_row")
    if header is None:
        for r in range(min_r, max_r + 1):
            cols = row_cells[r]
            if len(cols) < max(2, 0.6 * width):
                continue
            vals = [cells[(r, c)].value for c in cols]
            textish = sum(1 for v in vals if is_text(v) or isinstance(v, (dt.date, dt.datetime)) or
                          (is_num(v) and 1990 <= v <= 2100 and float(v).is_integer()))
            below = [cells[(rr, c)].value for rr in range(r + 1, min(r + 6, max_r) + 1) for c in row_cells.get(rr, [])]
            if textish >= 0.6 * len(vals) and any(is_num(v) or is_formula(v) for v in below):
                header = r
                break
    if header is None:
        return {"table": False, "min_r": min_r, "max_r": max_r, "min_c": min_c, "max_c": max_c}

    t_min_c = min(row_cells[header])
    t_max_c = max(max(row_cells[r]) for r in range(header, max_r + 1) if row_cells[r])
    t_min_c = min([t_min_c] + [min(row_cells[r]) for r in range(header + 1, max_r + 1) if row_cells[r]])

    # label columns: mostly text below the header
    if "label_cols" in spec:
        label_cols = list(range(t_min_c, t_min_c + int(spec["label_cols"])))
    else:
        label_cols = []
        for c in range(t_min_c, t_max_c + 1):
            vals = [cells[(r, c)].value for r in range(header + 1, max_r + 1) if (r, c) in cells]
            if vals and sum(1 for v in vals if is_text(v)) >= 0.6 * len(vals):
                label_cols.append(c)
            else:
                break
        if not label_cols:
            label_cols = [t_min_c]
    num_cols = [c for c in range(label_cols[-1] + 1, t_max_c + 1)]

    # last row of the table = last row with a number/formula in a numeric column
    last_data = header
    for r in range(header + 1, max_r + 1):
        if any((r, c) in cells and (is_num(cells[(r, c)].value) or is_formula(cells[(r, c)].value)) for c in num_cols):
            last_data = r
    lab = label_cols[0]

    def label(r):
        for c in label_cols:
            v = cells.get((r, c))
            if v is not None and is_text(v.value):
                return v.value
        return ""

    def has_figures(r):
        return any((r, c) in cells for c in num_cols)

    roles = {}
    to_orig = lambda key: set(spec.get(key, []))  # noqa: E731
    sec_s, sub_s, grand_s = to_orig("section_rows"), to_orig("subtotal_rows"), to_orig("grand_rows")
    explicit = bool(sec_s or sub_s or grand_s)
    total_rows = []
    for r in range(header + 1, last_data + 1):
        if not row_cells.get(r):
            roles[r] = "spacer"
            continue
        if explicit:
            roles[r] = "section" if r in sec_s else "subtotal" if r in sub_s else "grand" if r in grand_s else "detail"
            continue
        lb = label(r)
        if lb and TOTAL_RE.search(lb) or (lb and GRAND_RE.search(lb) and has_figures(r)):
            roles[r] = "subtotal"
            total_rows.append(r)
        elif lb and not has_figures(r):
            roles[r] = "section"
        else:
            roles[r] = "detail"
    if not explicit and total_rows:
        grand = [r for r in total_rows if GRAND_RE.search(label(r))][-1:]
        if not grand:
            nonempty_after = [r for r in range(total_rows[-1] + 1, last_data + 1) if row_cells.get(r)]
            if not nonempty_after:
                grand = [total_rows[-1]]
        for r in grand:
            roles[r] = "grand"
    # a "section" immediately followed by another section or nothing is just a label
    for r, role in list(roles.items()):
        if role == "section":
            nxt = next((rr for rr in range(r + 1, last_data + 1) if roles.get(rr) != "spacer"), None)
            if nxt is None or roles.get(nxt) in ("subtotal", "grand"):
                roles[r] = "detail"

    # title block / super-headers above the header
    title_lines, super_rows = [], []
    for r in range(min_r, header):
        cols = row_cells.get(r, [])
        if not cols:
            continue
        if any(c in num_cols for c in cols) and len(cols) >= 1 and min(cols) > lab:
            super_rows.append(r)
        elif any(c in num_cols for c in cols) and len(cols) > 1:
            super_rows.append(r)
        else:
            txt = " ".join(str(cells[(r, c)].value) for c in sorted(cols) if cells[(r, c)].value is not None)
            title_lines.append((r, txt))

    note_rows = set(spec.get("note_rows", []))
    for r in range(last_data + 1, max_r + 1):
        if row_cells.get(r) and not has_figures(r):
            note_rows.add(r)

    total_cols = []
    if "total_cols" in spec:
        total_cols = [column_index_from_string(x) if isinstance(x, str) else int(x) for x in spec["total_cols"]]
    else:
        for c in num_cols[-2:]:
            hv = cells.get((header, c))
            if hv is not None and is_text(hv.value) and TOTAL_COL_RE.search(hv.value) and len(num_cols) >= 3:
                total_cols.append(c)

    return {
        "table": True, "min_r": min_r, "max_r": max_r, "min_c": t_min_c, "max_c": t_max_c,
        "header": header, "label_cols": label_cols, "num_cols": num_cols, "last_data": last_data,
        "roles": roles, "title_lines": title_lines, "super_rows": super_rows,
        "note_rows": sorted(note_rows), "total_cols": total_cols,
    }


# ------------------------------------------------------------ restyle -----
def restyle_sheet(wb, ws, spec: dict, opts) -> list[str]:
    log = []
    if spec.get("skip"):
        return ["skipped (spec)"]

    # 1. unmerge, remembering horizontal spans
    spans = []
    for rng in list(ws.merged_cells.ranges):
        spans.append((rng.min_row, rng.min_col, rng.max_row, rng.max_col))
        ws.unmerge_cells(str(rng))
    if spans:
        log.append(f"unmerged {len(spans)} range(s)")

    # 2. snapshot original formats (needed to choose number kinds)
    orig_fmt = {}
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None:
                orig_fmt[(c.row, c.column)] = (c.number_format or "General", c.is_date)

    for row in ws.iter_rows():
        for c in row:
            if is_text(c.value) and cs.has_emoji(c.value):
                c.value = cs.strip_emoji(c.value)

    d = detect(ws, spec)
    if d is None:
        cs.set_canvas(ws)
        return log + ["empty sheet: canvas only"]

    # 3. wipe styles, conditional formatting, tab colour
    if len(ws.conditional_formatting):
        log.append("removed conditional formatting")
    ws.conditional_formatting = ConditionalFormattingList()
    case_changes = []
    for row in ws.iter_rows(min_row=1, max_row=d["max_r"], min_col=1, max_col=max(d["max_c"], ws.max_column)):
        for c in row:
            c.font = cs.font("body")
            c.fill = cs.NO_FILL
            c.border = cs.NO_BORDER
            c.alignment = Alignment()
            if c.value is not None and c.row >= d.get("header", 1):
                new = clean_text(c.value, opts.case)
                if new != c.value:
                    case_changes.append(f"{c.coordinate}: {c.value!r} → {new!r}")
                    c.value = new
    for r in range(1, d["max_r"] + 1):
        if ws.row_dimensions[r].height:
            ws.row_dimensions[r].height = None
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 100
    ws.sheet_properties.tabColor = None

    if not d["table"]:
        return log + ["no table detected: fonts and canvas only"]

    header = d["header"]
    title_lines = d["title_lines"]
    title = spec.get("title") or (title_lines[0][1] if title_lines else None)
    subtitle = spec.get("subtitle") or (title_lines[1][1] if len(title_lines) > 1 else None)
    units = spec.get("units") or (title_lines[2][1] if len(title_lines) > 2 else None)
    title = clean_text(title, opts.case) if title and not spec.get("title") else title
    subtitle = cs.strip_emoji(subtitle) if subtitle else subtitle
    units = cs.strip_emoji(units) if units else units
    if subtitle and subtitle.isupper() and not spec.get("subtitle"):
        log.append("subtitle is ALL CAPS and was left as is (may contain names): review it")
    if not title:
        log.append("no title block: add title/subtitle/units through --spec")

    # 4. move the table to B6 when it is safe
    first_table_row = min([header] + d["super_rows"])
    n_title = sum(1 for x in (title, subtitle, units) if x)
    target_first = 6 if n_title else 3
    dr = target_first - first_table_row
    dc = 2 - d["min_c"] if d["min_c"] < 2 else 0
    blocker = None if opts.shift else "--no-shift"
    blocker = blocker or shift_blockers(wb, ws)
    can_shift = blocker is None
    for r, _ in title_lines:
        for c in range(1, d["max_c"] + 1):
            ws.cell(r, c).value = None
    if (dr or dc) and can_shift:
        ws.move_range(f"{get_column_letter(d['min_c'])}{first_table_row}:{get_column_letter(d['max_c'])}{d['max_r']}",
                      rows=dr, cols=dc, translate=True)
        log.append(f"moved table by {dr:+d} rows, {dc:+d} cols (formulas translated)")
    elif dr or dc:
        log.append(f"table left in place ({blocker})")
        dr = dc = 0
    if not (dr or dc) and not can_shift:
        if all(ws.cell(r, 1).value is None for r in range(1, d["max_r"] + 1)):
            ws.column_dimensions["A"].width = 2

    R = lambda r: r + dr  # noqa: E731
    C = lambda c: c + dc  # noqa: E731
    first_col = C(d["min_c"])
    last_col = C(d["max_c"])
    label_cols = [C(c) for c in d["label_cols"]]
    num_cols = [C(c) for c in d["num_cols"]]
    hdr = R(header)

    # title block
    tcol = first_col if not can_shift else 2
    trow = 2 if can_shift else max(1, hdr - n_title - 1)
    for i, (txt, role) in enumerate([(title, "title"), (subtitle, "subtitle"), (units, "units")]):
        if txt and trow + i < R(first_table_row):
            cell = ws.cell(trow + i, tcol, txt)
            cell.font = cs.font(role)
            cell.alignment = cs.ALIGN_LEFT
    if can_shift:
        ws.row_dimensions[1].height = 8
        ws.column_dimensions["A"].width = 2
        if title:
            ws.row_dimensions[2].height = 20

    # 5. number kinds: percent per cell, decimals per table
    dec_votes = [0, 0]
    mags = []
    for r in range(header + 1, d["last_data"] + 1):
        for c in d["num_cols"]:
            f, is_date = orig_fmt.get((r, c), ("General", False))
            v = ws.cell(R(r), C(c)).value
            if is_date or "%" in f or not (is_num(v) or is_formula(v)):
                continue
            has_dec = bool(re.search(r"0\.0", f)) or (f == "General" and is_num(v) and not float(v).is_integer())
            dec_votes[1 if has_dec else 0] += 1
            if is_num(v) and v != 0:
                mags.append(abs(v))
    if opts.decimals == "auto":
        median = sorted(mags)[len(mags) // 2] if mags else 0
        amount_kind = "amount2" if (dec_votes[1] > 0.3 * max(1, sum(dec_votes)) and median < 10000) else "amount"
    else:
        amount_kind = "amount2" if opts.decimals == "2" else "amount"
    if "decimals" in spec:
        amount_kind = "amount2" if int(spec["decimals"]) == 2 else "amount"

    pct_cols = {c for c in d["num_cols"] if "%" in str(ws.cell(R(header), C(c)).value or "")}

    def kind_for(r_orig, c_orig, row_label):
        f, is_date = orig_fmt.get((r_orig, c_orig), ("General", False))
        if is_date:
            return "date"
        if "%" in f or (row_label and "%" in row_label) or c_orig in pct_cols:
            return "percent"
        if re.fullmatch(r'0\.0"?x"?', f.split(";")[0] or ""):
            return "multiple"
        return amount_kind

    # 6. header row (+ super-headers)
    numeric_set = set(num_cols)
    for c in range(first_col, last_col + 1):
        v = ws.cell(hdr, c).value
        if isinstance(v, (dt.date, dt.datetime)):
            ws.cell(hdr, c).number_format = cs.FMT["month"]
    cs.style_header_row(ws, hdr, first_col, last_col, numeric_set)
    for sr in d["super_rows"]:
        r = R(sr)
        for c in range(first_col, last_col + 1):
            cell = ws.cell(r, c)
            cell.font = cs.font("header")
        for (r1, c1, r2, c2) in spans:
            if r1 == sr and c2 > c1:
                for c in range(C(c1), C(c2) + 1):
                    ws.cell(r, c).alignment = cs.ALIGN_CENTER_ACROSS
                    ws.cell(r, c).border = Border(bottom=Side(style="thin", color=cs.RULE))

    # 7. body
    roles = d["roles"]
    in_section = False
    for r_orig in range(header + 1, d["last_data"] + 1):
        r = R(r_orig)
        role = roles.get(r_orig, "detail")
        row_label = next((ws.cell(r, c).value for c in label_cols if is_text(ws.cell(r, c).value)), "")
        if role == "spacer":
            continue
        for c_orig in range(d["min_c"], d["max_c"] + 1):
            c = C(c_orig)
            cell = ws.cell(r, c)
            if c in numeric_set:
                k = kind_for(r_orig, c_orig, row_label)
                cs.style_body_cell(cell, k)
            else:
                lvl = 1 if (in_section and role == "detail" and c == label_cols[0]) else 0
                cs.style_body_cell(cell, "label", indent_level=lvl)
        if role == "section":
            cs.style_section_row(ws, r, first_col, last_col, first=(r_orig == header + 1))
            in_section = True
        elif role == "subtotal":
            cs.style_subtotal_row(ws, r, first_col, last_col, label_cols=len(label_cols))
            in_section = False
        elif role == "grand":
            cs.style_grand_total_row(ws, r, first_col, last_col, label_cols=len(label_cols))
            in_section = False

    for c in d["total_cols"]:
        cs.style_total_column(ws, C(c), hdr + 1, R(d["last_data"]))
        h = ws.cell(hdr, C(c))
        h.border = Border(left=Side(style="thin", color=cs.RULE), bottom=h.border.bottom)

    for nr in d["note_rows"]:
        for c in range(first_col, last_col + 1):
            if ws.cell(R(nr), c).value is not None:
                ws.cell(R(nr), c).font = cs.font("note")
                ws.cell(R(nr), c).alignment = cs.ALIGN_LEFT

    # 8. widths, freeze, print
    cs.fit_columns(ws, hdr, R(d["last_data"]), first_col, last_col, set(label_cols), header_row=hdr)
    ws.freeze_panes = ws.cell(hdr + 1, label_cols[-1] + 1)
    cs.set_print(ws, hdr, last_col - first_col + 1)

    if case_changes:
        log.append(f"ALL CAPS → sentence case in {len(case_changes)} cell(s) (check proper names): "
                   + "; ".join(case_changes[:6]) + (" …" if len(case_changes) > 6 else ""))
    n = {k: sum(1 for v in roles.values() if v == k) for k in ("section", "subtotal", "grand")}
    log.append(f"header row {hdr}, {len(label_cols)} label col(s), {len(num_cols)} numeric col(s), "
               f"{n['section']} section(s), {n['subtotal']} subtotal(s), {n['grand']} grand total(s), format {amount_kind}")
    return log


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("path")
    ap.add_argument("-o", "--output")
    ap.add_argument("--spec", help="JSON file with per-sheet overrides")
    ap.add_argument("--force", action="store_true", help="proceed even if charts/images/pivots would be lost")
    ap.add_argument("--no-shift", dest="shift", action="store_false", help="never move tables to B6")
    ap.add_argument("--no-case", dest="case", action="store_false", help="keep ALL CAPS text as is")
    ap.add_argument("--decimals", choices=["auto", "0", "2"], default="auto")
    ap.add_argument("--theme", choices=sorted(cs.THEMES), default="slate",
                    help="slate = muted corporate colour (default), mono = greyscale")
    opts = ap.parse_args()

    cs.use_theme(opts.theme)
    feats = package_features(opts.path)
    lost = [f"{v} {k}" for k, v in feats.items() if k in ("charts", "images", "pivots", "slicers") and v]
    if lost and not opts.force:
        sys.exit(f"Stopped: the file contains {', '.join(lost)}, which openpyxl would drop. "
                 f"Re-run with --force to restyle a copy without them, or style it manually.")

    base, ext = os.path.splitext(opts.path)
    out = opts.output or f"{base}_boardroom{'.xlsm' if feats['macros'] else '.xlsx'}"
    if os.path.abspath(out) == os.path.abspath(opts.path):
        sys.exit("Refusing to overwrite the input file. Choose another --output.")

    spec_all = json.load(open(opts.spec, encoding="utf-8")) if opts.spec else {}
    wb = load_workbook(opts.path, keep_vba=feats["macros"])
    print(f"Restyling {os.path.basename(opts.path)} → {os.path.basename(out)} (theme: {opts.theme})")
    for ws in wb.worksheets:
        for line in restyle_sheet(wb, ws, spec_all.get(ws.title, {}), opts):
            print(f"  [{ws.title}] {line}")
    wb.save(out)
    print(f"Saved {out}")


if __name__ == "__main__":
    main()
