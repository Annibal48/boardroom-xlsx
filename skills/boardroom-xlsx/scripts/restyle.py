#!/usr/bin/env python3
"""
Boardroom XLSX - restyle an existing workbook in the corporate style (muted colour or greyscale).

Usage:
    python restyle.py input.xlsx [-o output.xlsx] [--spec spec.json] [--force]
                      [--theme slate|mono] [--no-shift] [--case] [--drop-status-fills]
                      [--decimals auto|0|2]

Always writes a NEW file (default: <input>_boardroom.xlsx). Values and formulas are
kept: only formatting changes. Two exceptions, both logged: emojis are removed from
the cells that have them, and --case turns ALL CAPS headers and section/total labels
into sentence case (data cells are never re-cased).

Things that carry meaning are kept: cell-level status colours ("to review",
"unassigned") become muted tints of the same hue, and drop-down lists that Excel
stores as 2010 extensions (which openpyxl drops) are written back as standard ones.
Conditional formats that flag a state keep their rules with muted colours, tab
colours that group sheets become dark muted tones, and when a table cannot move
its title lines are styled where they are. Excel tables lose their built-in style
and are styled one by one.

The detector handles the common case: an optional title block, one header row,
label column(s) on the left, optional section, subtotal and total rows. Every
other column is typed by what it holds: text (left), dates, integers such as
document numbers or periods (no separators), rates (4 decimals) and amounts.
Further tables stacked below the main one (empty row, optional title, text-only
header) get their own header band and column kinds. A "Total …" row built with
the same formulas as its neighbours is a line item, not a subtotal.
When it guesses wrong, pass a spec (JSON) per sheet:

{
  "Cash flow": {
    "title": "Cash flow forecast", "subtitle": "Northwind Energy S.L.", "units": "EUR · Monthly",
    "header_row": 3,              # in the ORIGINAL file
    "label_cols": 1,              # number of label columns at the left of the table
    "section_rows": [5, 12],      # original row numbers
    "subtotal_rows": [10, 18],
    "grand_rows": [22],
    "total_cols": ["N"],          # original column letters
    "column_kinds": {"E": "integer", "G": "text"},  # text|date|integer|quantity|rate|amount|mixed
    "note_rows": [24],
    "single_table": false,        # true = do not look for further tables below the main one
    "decimals": 0,
    "skip": false                 # true = leave this sheet untouched
  }
}

openpyxl does not keep charts, shapes and text boxes, pivot tables, slicers, sparklines,
extended conditional formats or dynamic arrays (spilling ranges become fixed). If the
file has any, the script stops unless --force is given (they would be lost in the copy).
Pictures (logos) are kept: Pillow comes with the pinned dependencies (uv.lock).
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import re
import sys
import warnings
from collections import Counter

from openpyxl import load_workbook
from openpyxl.formatting.formatting import ConditionalFormattingList
from copy import copy

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import TableStyleInfo

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import corporate_style as cs  # noqa: E402
from audit import (FEATURE_LABELS, LOST_FEATURES, aggressive, drawing_objects, ext_validations,  # noqa: E402,F401
                   is_form_sheet, lost_features, package_features, pictures_kept)

# openpyxl writes numbers with "%.16g", which drops the 17th digit some doubles need
# (21889612.099999998 is saved as 21889612.1). repr() round-trips exactly.
import openpyxl.cell._writer as _cell_writer  # noqa: E402
from openpyxl.compat import safe_string as _safe_string  # noqa: E402


def _exact_string(value):
    if isinstance(value, float) and value == value and value not in (float("inf"), float("-inf")):
        return repr(value)
    return _safe_string(value)


_cell_writer.safe_string = _exact_string

# openpyxl numbers sheet-local names (print titles, print area, autofilter, local names) by
# the sheet's position among worksheets only, but Excel counts chart sheets too. With a
# chart sheet in front, a print title lands on the chart sheet and Excel refuses the file.
from openpyxl.workbook._writer import WorkbookWriter as _WorkbookWriter  # noqa: E402

_write_names = _WorkbookWriter.write_names


def _write_names_by_position(self):
    _write_names(self)
    position = {i: self.wb._sheets.index(ws) for i, ws in enumerate(self.wb.worksheets)}
    for name in self.package.definedNames.definedName:
        if name.localSheetId is not None:
            name.localSheetId = position.get(name.localSheetId, name.localSheetId)


_WorkbookWriter.write_names = _write_names_by_position

# openpyxl drops x14 data validations on load; main() writes them back (see ext_validations()).
warnings.filterwarnings("ignore", message="Data Validation extension is not supported")

TOTAL_RE = re.compile(r"^\s*(sub\s*-?\s*total|total|suma)\b", re.I)
GRAND_RE = re.compile(
    r"(grand total|total general|net cash|net change|closing|saldo final|tesorer[ií]a final|"
    r"cash at end|ending balance|resultado neto|net income|net profit|^\s*net\b|^\s*total\s*$)", re.I)
NOTE_RE = re.compile(r"^\s*(source|note|notes|fuente|nota|notas|\*|\(\d\))", re.I)
TOTAL_COL_RE = re.compile(r"^\s*(total|fy|ytd|año|year|acumulado|full year)\b", re.I)
# Integer columns that are identifiers, not quantities: no thousands separator, no decimals.
CODE_RE = re.compile(r"(^|[^A-Za-z])(n[ºo°]|num|número|numero|number|id|code|c[oó]digo|ref|periodo|period|"
                     r"año|year|mes|month|ejercicio|línea|linea|line)([^A-Za-z]|$)", re.I)
# quantities: whole numbers of units, never shown with decimals ("1,00 ud")
QTY_RE = re.compile(r"(^|[^A-Za-z])(cantidad|cant|quantity|qty|uds?|unidades|units|pcs|pieces|piezas|"
                    r"headcount|plantilla|personas)([^A-Za-z.]|\.|$)", re.I)
RATE_RE = re.compile(r"(^|[^A-Za-z])(cambio|tipo de cambio|fx|rate|exchange|tasa|coef|coeficiente|factor)([^A-Za-z]|$)", re.I)
AMOUNT_RE = re.compile(r"importe|amount|saldo|balance|total|precio|price|coste|cost|valor|value|eur|usd|"
                       r"débito|debito|crédito|credito|debit|credit|neto|net", re.I)
ACRONYMS = {"EBITDA", "EBIT", "VAT", "IVA", "EUR", "USD", "GBP", "FY", "YTD", "MTD", "KPI", "P&L",
            "CAPEX", "OPEX", "NIF", "CIF", "IBAN", "SII", "AEAT", "N43", "ID", "S.L.", "S.A.", "SL", "SA",
            "S.L", "S.A", "S.L.U.", "BBVA", "CEO", "CFO", "IT", "HR", "Q1", "Q2", "Q3", "Q4", "H1", "H2", "UK", "US", "EU"}


# ------------------------------------------------------------ helpers -----
def is_num(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def is_formula(v) -> bool:
    return isinstance(v, str) and v.startswith("=")


def is_figure(v) -> bool:
    """A value a figure column holds: number, date or formula."""
    return is_num(v) or is_formula(v) or isinstance(v, (dt.date, dt.datetime, dt.time))


MARKS = {"x", "✓", "✔", "✗", "✘", "•", "●"}


def is_mark(v) -> bool:
    """A tick in a check-list grid ("X" under W1, W2 …)."""
    return isinstance(v, str) and v.strip().lower() in MARKS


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
    """Emojis out (only when there are any); sentence case only when asked. Nothing else changes."""
    if not is_text(v):
        return v
    v2 = cs.strip_emoji(v)
    return sentence_case(v2) if do_case else v2


def stored(ws) -> list:
    """The cells the sheet actually holds, in row order. ws.iter_rows() walks the whole
    used rectangle and creates every cell it visits: a row formatted out to column XFD
    turns a few hundred cells into a million."""
    return [ws._cells[k] for k in sorted(ws._cells)]


def last_value_col(ws) -> int:
    return max((c for (_, c), cell in ws._cells.items() if cell.value is not None), default=1)


# Fonts whose letters are pictures (Wingdings "J" is a smiley): never replace them.
SYMBOL_FONTS = {"wingdings", "wingdings 2", "wingdings 3", "webdings", "symbol", "marlett"}


def meaning_fonts(ws) -> tuple[dict, dict]:
    """
    Cells whose font carries meaning, to put back after the wipe:
    - symbol fonts (a "J/K/L" column in Wingdings shows faces, not letters);
    - loud text colours on part of a column's text cells ("done" tasks in green).
      A colour on (nearly) the whole column is decoration and goes; numbers are left out
      (red negatives are not a status).
    """
    symbols, inks = {}, {}
    per_col, coloured = Counter(), {}
    for c in stored(ws):
        if c.value is None:
            continue
        name = (c.font.name or "").lower() if c.font is not None else ""
        if name in SYMBOL_FONTS:
            symbols[(c.row, c.column)] = c.font.name
            continue
        if not is_text(c.value):
            continue
        per_col[c.column] += 1
        h = _hex(c.font.color) if c.font is not None else None
        if h and aggressive(h):
            coloured[(c.row, c.column)] = h
    by_col = Counter(c for (_, c) in coloured)
    for (r, c), h in coloured.items():
        if by_col[c] < 0.9 * per_col[c]:
            inks[(r, c)] = h
    return symbols, inks


def restore_meaning_fonts(ws, symbols: dict, inks: dict, R=lambda r: r, C=lambda c: c) -> list[str]:
    out = []
    for (r, c), name in symbols.items():
        cell = ws.cell(R(r), C(c))
        f = copy(cell.font)
        f.name = name
        cell.font = f
    ranks: dict[str, str] = {}
    for (r, c), h in inks.items():
        if h not in ranks:
            k, m = 0, cs.muted_ink(h, 0)
            while m in ranks.values() and k < 5:
                k += 1
                m = cs.muted_ink(h, k)
            ranks[h] = m
        cell = ws.cell(R(r), C(c))
        f = copy(cell.font)
        f.color = ranks[h]
        cell.font = f
    if symbols:
        out.append(f"kept symbol fonts in {len(symbols)} cell(s) ({', '.join(sorted(set(symbols.values())))})")
    if inks:
        out.append(f"kept coloured text as muted ink in {len(inks)} cell(s): " +
                   ", ".join(f"#{h}→#{m}" for h, m in ranks.items()))
    return out


_THEMES: dict[int, list[str]] = {}


def theme_colours(wb) -> list[str]:
    """The workbook's theme palette in Excel's index order (lt1, dk1, lt2, dk2, accent1–6…)."""
    key = id(wb)
    if key not in _THEMES:
        xml = getattr(wb, "loaded_theme", None) or b""
        xml = xml.decode("utf-8", "replace") if isinstance(xml, bytes) else str(xml)
        scheme = re.search(r"<a:clrScheme\b.*?</a:clrScheme>", xml, re.S)
        found = []
        if scheme:
            for name in ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4",
                         "accent5", "accent6", "hlink", "folHlink"):
                m = re.search(rf"<a:{name}>.*?(?:srgbClr val|lastClr)=\"([0-9A-Fa-f]{{6}})\"", scheme.group(0), re.S)
                found.append(m.group(1).upper() if m else None)
        if len(found) == 12:
            found[0], found[1], found[2], found[3] = found[1], found[0], found[3], found[2]
        _THEMES[key] = found or [None] * 12
    return _THEMES[key]


def _apply_tint(hex6: str, tint: float) -> str:
    import colorsys
    r, g, b = (int(hex6[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, l_, s = colorsys.rgb_to_hls(r, g, b)
    l_ = l_ * (1 + tint) if tint < 0 else l_ * (1 - tint) + tint
    r, g, b = colorsys.hls_to_rgb(h, max(0.0, min(1.0, l_)), s)
    return "".join(f"{round(x * 255):02X}" for x in (r, g, b))


def _colour_hex(col, wb) -> str | None:
    """A font or fill colour as RRGGBB (rgb or theme plus tint), None when unknown."""
    if col is None:
        return None
    if col.type == "rgb" and isinstance(col.rgb, str):
        return col.rgb[-6:].upper()
    if col.type == "theme" and wb is not None:
        pal = theme_colours(wb)
        if isinstance(col.theme, int) and col.theme < len(pal) and pal[col.theme]:
            return _apply_tint(pal[col.theme], col.tint or 0).upper()
    return None


def fill_hex(cell, theme: bool = False) -> str | None:
    """The cell's solid fill as RRGGBB (None for none or white). Theme colours only when
    asked: most rules were tuned on rgb fills, and themed header bands must stay structure."""
    f = cell.fill
    if f is None or f.fill_type != "solid" or f.fgColor is None:
        return None
    col = f.fgColor
    if col.type == "theme" and theme:          # a theme colour (grey bands, light accents) counts as its rgb
        pal = theme_colours(cell.parent.parent) if cell.parent is not None else []
        base = pal[col.theme] if isinstance(col.theme, int) and col.theme < len(pal) else None
        if base is None:
            return None
        v = _apply_tint(base, col.tint or 0.0)
        return v if v != "FFFFFF" else None
    if col.type != "rgb":
        return None
    v = str(col.rgb)[-6:].upper()
    return v if re.fullmatch(r"[0-9A-F]{6}", v) and v != "FFFFFF" else None


def formula_kind(f: str, header: str) -> str:
    """Best guess for a formula column when the file has no cached values."""
    up = f.upper()
    if re.match(r"=\s*(IFERROR\(\s*)?COUNT", up):
        return "integer"
    if re.search(r"\b(VLOOKUP|XLOOKUP|HLOOKUP|INDEX|CONCAT|CONCATENATE|TEXT|LEFT|RIGHT|MID|TRIM|UPPER|LOWER|PROPER)\(", up) \
            and not re.search(r"\b(SUM|SUMIF|SUMIFS|SUMPRODUCT|ROUND|AVERAGE)\(", up):
        return "amount" if AMOUNT_RE.search(header) else "text"
    return "amount"


def column_kinds(cells: dict, cached: dict, header: int, last_r: int, cols: list[int]) -> dict[int, str]:
    """
    What each column holds, judged by its body values (cached results for formulas
    when the file has them): text | date | integer (codes, periods, counts) | rate | amount.
    A column of document numbers or periods must not get the amount format, and a
    text column must stay left-aligned even if it sits right of the figures.
    """
    kinds = {}
    for c in cols:
        hv = cells.get((header, c))
        head = str(hv.value) if hv is not None and hv.value is not None else ""
        consts, guesses = [], []
        for r in range(header + 1, last_r + 1):
            cell = cells.get((r, c))
            if cell is None:
                continue
            v = cell.value
            if is_formula(v):
                cv = cached.get((r, c))
                if cv is not None and not (isinstance(cv, str) and cv.strip() == ""):
                    consts.append(cv)
                else:
                    guesses.append(formula_kind(v, head))
            elif isinstance(v, str) and v.strip() in ("-", "–", "—"):
                consts.append(0)          # a dash typed as zero in statements is a figure
            else:
                consts.append(v)
        if not consts and not guesses:
            kinds[c] = "text"
            continue
        if not consts:
            kinds[c] = Counter(guesses).most_common(1)[0][0]
            continue
        n = len(consts)
        text_n = sum(1 for v in consts if isinstance(v, str))
        date_n = sum(1 for v in consts if isinstance(v, (dt.date, dt.datetime, dt.time)))
        nums = [v for v in consts if is_num(v)]
        if text_n >= 0.6 * n:
            kinds[c] = "text"
        elif nums and (text_n >= 0.2 * n or (text_n >= 2 and text_n >= 0.1 * n)):
            # values of every sort ("Current value": a name, a year, an amount):
            # numbers keep the format they had, nothing is forced on them
            kinds[c] = "mixed"
        elif date_n >= 0.6 * n:
            kinds[c] = "date"
        elif nums and all(float(v).is_integer() for v in nums) and CODE_RE.search(head) \
                and not AMOUNT_RE.search(head):
            kinds[c] = "integer"
        elif nums and all(float(v).is_integer() for v in nums) and QTY_RE.search(head) \
                and not AMOUNT_RE.search(head):
            kinds[c] = "quantity"
        elif nums and RATE_RE.search(head) and max(abs(v) for v in nums) < 1000:
            kinds[c] = "rate"
        else:
            kinds[c] = "amount"
    return kinds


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
        for c in stored(other):
            if is_formula(c.value) and pat.search(c.value):
                return f"referenced from sheet '{other.title}'"
        for dv in other.data_validations.dataValidation:
            if any(f and pat.search("=" + f) for f in (dv.formula1, dv.formula2)):
                return f"source of a drop-down list in sheet '{other.title}'"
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
    if ws.tables:
        return "has Excel tables"
    for c in stored(ws):
        if is_formula(c.value) and ("!" in c.value or "$" in c.value or "[" in c.value):
            return "has absolute or cross-sheet references"
    return None


# ------------------------------------------------------------ detection ---
def formula_shape(v) -> str | None:
    """A formula with its row numbers blanked: rows built the same way share a shape."""
    return re.sub(r"\d+", "#", v) if is_formula(v) else None


def find_secondary_tables(cells: dict, row_cells: dict, header: int, max_r: int) -> list[dict]:
    """
    Further tables below the main one: an empty row, an optional one-cell title,
    then a header row of text only (2+ cells) followed by figures.
    """
    found = []

    def header_at(h):
        cols = row_cells.get(h, [])
        vals = [cells[(h, c)].value for c in cols]
        nxt = next((rr for rr in range(h + 1, max_r + 1) if row_cells.get(rr)), None)
        figures_below = nxt is not None and any(
            is_num(cells[(nxt, c)].value) or is_formula(cells[(nxt, c)].value) for c in row_cells[nxt])
        # a header stands over figures (a section label "INGRESOS | REVENUES" covers only the
        # label columns: the figures of the next row are all to its right)
        over = nxt is not None and any(
            c in cols for c in row_cells[nxt] if is_num(cells[(nxt, c)].value) or is_formula(cells[(nxt, c)].value))
        return len(vals) >= 2 and all(is_text(v) for v in vals) and figures_below and over

    r = header + 2
    while r <= max_r:
        if row_cells.get(r - 1):           # must come after an empty row
            r += 1
            continue
        cols = row_cells.get(r, [])
        # a caption: one cell of text or a date (the day of a block in a daily log), or a
        # short row of text over a wider header (a caption repeated over two tables)
        caption = cols and all(is_text(cells[(r, c)].value) or isinstance(cells[(r, c)].value, (dt.date, dt.datetime))
                               for c in cols) and (len(cols) == 1 or len(cols) * 2 <= len(row_cells.get(r + 1, [])))
        if caption and not header_at(r) and header_at(r + 1):
            found.append({"title_row": r, "header": r + 1})
            r += 3
        elif header_at(r):
            found.append({"title_row": None, "header": r})
            r += 2
        else:
            r += 1
    return found


# a sum of the rows right below: =SUBTOTAL(9,G5:G12), =SUM(G5:G12) (the start row is captured)
CHAPTER_RE = re.compile(r"^=\+?(?:SUBTOTAL\(\s*(?:9|109)\s*,|SUM\()\s*\$?[A-Z]{1,3}\$?(\d+)\s*:", re.I)


def analyze_block(cells: dict, row_cells: dict, header: int, end_r: int, cached: dict, spec: dict,
                  last_row: int | None = None) -> dict:
    """
    Columns, column kinds, last data row and row roles of one table (header..end_r).
    last_row: the table's known last row (Excel tables), even if it holds no figures.
    """
    rows = [r for r in range(header, end_r + 1) if row_cells.get(r)]
    t_min_c = min(min(row_cells[r]) for r in rows)
    t_max_c = max(max(row_cells[r]) for r in rows)

    # label columns: mostly text below the header
    if "label_cols" in spec:
        label_cols = list(range(t_min_c, t_min_c + int(spec["label_cols"])))
    else:
        label_cols = []
        for c in range(t_min_c, t_max_c + 1):
            vals = [cells[(r, c)].value for r in range(header + 1, end_r + 1) if (r, c) in cells]
            if vals and sum(1 for v in vals if is_text(v)) >= 0.6 * len(vals):
                label_cols.append(c)
            else:
                break
        if not label_cols:
            label_cols = [t_min_c]
    # every other column: typed by what it holds (a spec can override with "column_kinds")
    rest = list(range(label_cols[-1] + 1, t_max_c + 1))
    col_kind = column_kinds(cells, cached, header, end_r, rest)
    for letter, kind in spec.get("column_kinds", {}).items():
        col_kind[column_index_from_string(letter)] = kind
    num_cols = [c for c in rest if col_kind.get(c) != "text"]
    text_cols = [c for c in rest if col_kind.get(c) == "text"]

    # last row of the table = last row with a number/formula in a numeric column
    # (a mixed column counts any value; a table of text only runs to its last contiguous row)
    last_data = header
    for r in range(header + 1, end_r + 1):
        if any((r, c) in cells and (is_figure(cells[(r, c)].value) or col_kind.get(c) == "mixed")
               for c in num_cols):
            last_data = r
    if not num_cols:
        r = header + 1
        while r <= end_r:
            if row_cells.get(r):
                last_data = r
                r += 1
                continue
            # an empty row ends the list, unless a new section follows (a lone label on a
            # filled band, as in a check-list grouped by area)
            nr = next((rr for rr in range(r + 1, end_r + 1) if row_cells.get(rr)), None)
            if nr is None or len(row_cells[nr]) != 1 or cells[(nr, row_cells[nr][0])].fill.fill_type != "solid":
                break
            r = nr
    if last_row is not None:
        last_data = max(header, last_row)

    def label(r):
        for c in label_cols:
            v = cells.get((r, c))
            if v is not None and is_text(v.value):
                return v.value
        return ""

    def has_figures(r):
        return any((r, c) in cells for c in num_cols)

    def shapes(r):
        return [formula_shape(cells[(r, c)].value) if (r, c) in cells else None for c in num_cols]

    def built_like_neighbours(r):
        # "Total biomass expenses" in a list of categories: same formulas as the rows
        # around it, so it is a line item, not a subtotal (a subtotal sums the rows above).
        mine = shapes(r)
        if not any(mine):
            return False
        for nb in (r - 1, r + 1):
            if not row_cells.get(nb) or not (header < nb <= last_data):
                continue
            other = shapes(nb)
            same = sum(1 for a, b in zip(mine, other) if a and a == b)
            if same >= 0.7 * sum(1 for a in mine if a):
                return True
        return False

    def key_band(r):
        # a loud fill across the label and figures of a row of formulas marks a key result
        # (EBITDA, net profit): style it as a subtotal, not as a coloured line
        cols = row_cells.get(r, [])
        fills = [fill_hex(cells[(r, c)], theme=True) for c in cols]
        figs = [cells[(r, c)].value for c in cols if c in num_cols and is_figure(cells[(r, c)].value)]
        if len(cols) < 3 or not figs:
            return False
        h, n = Counter(f for f in fills if f).most_common(1)[0] if any(fills) else (None, 0)
        if not (h and n >= 0.6 * len(cols) and aggressive(h) and not _too_dark(h)):
            return False
        # results (formulas) under any loud band; typed figures only under a strong dark band
        # (a highlighter yellow over typed figures marks inputs, kept as a status colour)
        return sum(1 for v in figs if is_formula(v)) >= 0.8 * len(figs) or not _bright(h)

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
        if not num_cols:          # a list of text (controls, a log): no totals
            # a lone label on a filled band is a section ("ANÁLISIS DE VARIABLES")
            cols_r = row_cells[r]
            lone = len(cols_r) == 1 and cells[(r, cols_r[0])].fill.fill_type == "solid"   # theme greys too
            roles[r] = "section" if lone else "detail"
            continue
        lb = label(r)
        if (lb and TOTAL_RE.search(lb) or (lb and GRAND_RE.search(lb) and has_figures(r))) \
                and not built_like_neighbours(r):
            roles[r] = "subtotal"
            total_rows.append(r)
        elif lb and not has_figures(r):
            roles[r] = "section"
        elif key_band(r):
            roles[r] = "subtotal"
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
    # a chapter: a label whose figures total the rows right below it (=SUBTOTAL(9,G5:G12) on
    # "0 Studies and engineering" in a bill of quantities): a heading that carries its total
    if not explicit:
        for r, role in list(roles.items()):
            if role != "detail" or not label(r):
                continue
            figs = [cells[(r, c)].value for c in num_cols if (r, c) in cells and is_figure(cells[(r, c)].value)]
            if not figs or not all(is_formula(v) for v in figs):
                continue
            starts = [int(m.group(1)) for v in figs for m in [CHAPTER_RE.search(v)] if m]
            if len(starts) == len(figs) and all(r < s <= r + 2 for s in starts):
                roles[r] = "chapter"
    # a "section" immediately followed by another section or nothing is just a label
    for r, role in list(roles.items()):
        if role == "section":
            nxt = next((rr for rr in range(r + 1, last_data + 1) if roles.get(rr) != "spacer"), None)
            if nxt is None or roles.get(nxt) in ("subtotal", "grand"):
                roles[r] = "detail"
    return {"min_c": t_min_c, "max_c": t_max_c, "label_cols": label_cols, "col_kind": col_kind,
            "num_cols": num_cols, "text_cols": text_cols, "last_data": last_data, "roles": roles}


def excel_tables(ws) -> list[tuple[int, int, int, int]]:
    """Excel tables (ListObjects) as (min_row, min_col, max_row, max_col), left to right, top to bottom."""
    out = []
    for t in ws.tables.values():
        try:
            c1, r1, c2, r2 = range_boundaries(t.ref)
        except (ValueError, TypeError):
            continue
        out.append((r1, c1, r2, c2))
    return sorted(out, key=lambda x: (x[1], x[0]))


def side_by_side_groups(cells: dict, row_cells: dict, header: int, max_r: int) -> list[tuple[int, int, int, int]]:
    """
    Statements laid out side by side without Excel tables (assets | liabilities | P&L):
    the header repeats ("Notes | 2025 | 2024" three times). Each group ends where the
    header's last value appears again. Two or more values must repeat in every group,
    so a lone repeated "Total" does not split a monthly table.
    """
    cols = sorted(row_cells.get(header, []))
    if len(cols) < 4:
        return []
    norm = lambda v: str(int(v) if is_num(v) and float(v).is_integer() else v).strip().lower()  # noqa: E731
    vals = [norm(cells[(header, c)].value) for c in cols]
    ends = [c for c, v in zip(cols, vals) if v == vals[-1]]
    if len(ends) < 2:
        return []
    start, groups = min(c for _, c in cells), []
    for e in ends:
        groups.append((header, start, max_r, e))
        start = e + 1
    sets = [{v for c, v in zip(cols, vals) if g[1] <= c <= g[3]} for g in groups]
    if len(set.intersection(*sets)) < 2:
        return []
    for g in groups:
        if not any(r > header and g[1] <= c <= g[3] and is_figure(cells[(r, c)].value) for (r, c) in cells):
            return []
    # each statement has its own row labels; a wide table by months (Actual | Budget |
    # Comments for every month) shares the labels of its first column
    for g in groups[1:]:
        fig_rows = {r for (r, c) in cells if r > header and g[1] <= c <= g[3] and is_figure(cells[(r, c)].value)}
        labelled = 0
        for r in fig_rows:
            first = min(c for c in range(g[1], g[3] + 1) if (r, c) in cells and is_figure(cells[(r, c)].value))
            labelled += any((r, c) in cells and is_text(cells[(r, c)].value) for c in range(g[1], first))
        if labelled < 0.5 * len(fig_rows):
            return []
    return groups


def detect(ws, spec: dict, cached: dict | None = None, _groups: list | None = None) -> dict | None:
    cells = {(c.row, c.column): c for c in stored(ws) if c.value is not None and str(c.value).strip() != ""}
    if not cells:
        return None
    sheet_max_r = max(r for r, _ in cells)
    # Excel tables say exactly where each table is: the first is the main one, the rest
    # are styled one by one (side by side or stacked). A spec header_row turns this off.
    tables = _groups if _groups is not None else ([] if "header_row" in spec else excel_tables(ws))
    if len(tables) > 1 and spec.get("single_table"):
        tables = tables[:1]
    all_cells = cells
    if tables:
        t0 = tables[0]
        cells = {(r, c): v for (r, c), v in cells.items()
                 if r <= t0[2] and (t0[1] <= c <= t0[3] or (len(tables) == 1 and r < t0[0]))}
        if len(tables) > 1:   # sheet title / captions above, in the first table's columns or column A
            cells.update({(r, c): v for (r, c), v in all_cells.items() if r < t0[0] and c < t0[1]})
        spec = dict(spec, header_row=t0[0])
    min_r = min(r for r, _ in cells)
    max_r = max(r for r, _ in cells)
    min_c = min(c for _, c in cells)
    max_c = max(c for _, c in cells)
    row_cells = {r: [c for (rr, c) in cells if rr == r] for r in range(min_r, max_r + 1)}
    width = max(len(v) for v in row_cells.values())

    # a header repeated 3+ times (a daily log: date, header, positions, total… every day)
    # marks the blocks, even when a wider table further down sets the sheet's width
    sigs = Counter(tuple(str(cells[(r, c)].value).strip() for c in sorted(cols))
                   for r, cols in row_cells.items()
                   if len(cols) >= 3 and all(is_text(cells[(r, c)].value) for c in cols))
    repeated = {s for s, n in sigs.items() if n >= 3}

    def is_repeated(r):
        cols = row_cells.get(r, [])
        return tuple(str(cells[(r, c)].value).strip() for c in sorted(cols)) in repeated

    header = spec.get("header_row")
    if header is None:
        for r in range(min_r, max_r + 1):
            cols = row_cells[r]
            if len(cols) < max(2, 0.6 * width) and not is_repeated(r):
                continue
            vals = [cells[(r, c)].value for c in cols]
            if any(is_formula(v) and re.search(r"\b(?:SUBTOTAL|SUM)\(", v, re.I) for v in vals):
                continue      # a total line above the table ("TOTAL 3 102 424"), not its header
            textish = sum(1 for v in vals if is_text(v) or isinstance(v, (dt.date, dt.datetime)) or
                          (is_num(v) and 1990 <= v <= 2100 and float(v).is_integer()))
            below = [cells[(rr, c)].value for rr in range(r + 1, min(r + 6, max_r) + 1) for c in row_cells.get(rr, [])]
            # figures below, or a grid of ticks (a check-list: "X" under W1, W2 …)
            data_below = any(is_num(v) or is_formula(v) for v in below) or \
                sum(1 for v in below if is_mark(v)) >= 3
            if textish >= 0.6 * len(vals) and data_below:
                header = r
                break
        # stacked headers (Q1 Q1 Q1 / Forecast… / 2027 / January…): a header whose values
        # repeat is a super-header; the real one is the next wide header-like row below it
        while header is not None:
            seen = Counter(str(cells[(header, c)].value) for c in row_cells[header])
            span = [c for c in row_cells[header]
                    if is_text(cells[(header, c)].value) and seen[str(cells[(header, c)].value)] > 1]
            if len(span) < 0.5 * len(row_cells[header]):
                break
            lo, hi = min(span), max(span)
            nxt = None
            for rr in range(header + 1, min(header + 4, max_r) + 1):
                cols = [c for c in row_cells.get(rr, []) if lo <= c <= hi]   # parameters at the left do not count
                if not cols:
                    continue
                vs = [cells[(rr, c)].value for c in cols]
                if any(is_num(v) and not (1990 <= v <= 2100) or is_formula(v) for v in vs):
                    break
                if len(cols) >= max(2, 0.6 * len(span)) and all(is_text(v) or is_num(v) for v in vs):
                    nxt = rr
                    break
            if nxt is None:
                break
            header = nxt
    if header is None:
        return {"table": False, "min_r": min_r, "max_r": max_r, "min_c": min_c, "max_c": max_c}

    # statements side by side (no Excel tables): style each one as its own block
    if not tables and _groups is None and not spec.get("single_table"):
        groups = side_by_side_groups(cells, row_cells, header, max_r)
        if groups:
            return detect(ws, spec, cached, _groups=groups)

    # other tables further down the sheet end the main one; each is analysed on its own
    secondary = [] if (spec.get("single_table") or tables) else find_secondary_tables(cells, row_cells, header, max_r)
    main_end = (secondary[0]["title_row"] or secondary[0]["header"]) - 1 if secondary else max_r

    b = analyze_block(cells, row_cells, header, main_end, cached or {}, spec,
                      last_row=tables[0][2] if tables else None)
    label_cols, col_kind, num_cols, text_cols = b["label_cols"], b["col_kind"], b["num_cols"], b["text_cols"]
    last_data, roles, t_min_c, t_max_c = b["last_data"], b["roles"], b["min_c"], b["max_c"]
    lab = label_cols[0]

    def has_figures(r):   # a number or formula in a figure column (text there is a note)
        return any((r, c) in cells and is_figure(cells[(r, c)].value) for c in num_cols)

    blocks = []
    for i, s in enumerate(secondary):
        end = ((secondary[i + 1]["title_row"] or secondary[i + 1]["header"]) - 1) if i + 1 < len(secondary) else max_r
        sb = analyze_block(cells, row_cells, s["header"], end, cached or {}, {})
        sb["title_row"] = s["title_row"]
        sb["header"] = s["header"]
        blocks.append(sb)
    for (r1, c1, r2, c2) in tables[1:]:
        sub = {(r, c): v for (r, c), v in all_cells.items() if c1 <= c <= c2 and r1 <= r <= r2}
        if not sub:
            continue
        sub_rows = {r: [c for (rr, c) in sub if rr == r] for r in range(r1, r2 + 1)}
        if not sub_rows.get(r1):
            continue
        sb = analyze_block(sub, sub_rows, r1, r2, cached or {}, {}, last_row=r2)
        # captions: up to 3 rows right above the table, in its columns (name, description)
        caps = []
        for r in range(r1 - 1, max(0, r1 - 4), -1):
            if any((r, c) in all_cells for c in range(c1, c2 + 1)):
                caps.insert(0, r)
            elif caps:
                break
        sb.update(title_row=None, header=r1, captions=caps, side=True,
                  min_c=min(sb["min_c"], c1), max_c=max(sb["max_c"], c2))
        blocks.append(sb)

    # title block / super-headers above the header
    title_lines, super_rows, header_above = [], [], None
    hdr_cols = set(row_cells.get(header, []))
    for r in range(min_r, header):
        cols = row_cells.get(r, [])
        if not cols:
            continue
        # a header on two rows: the row right above names the columns the header row leaves
        # empty ("CONTROL | PERIODICIDAD | RESPONSABLE" over "L-V | W1 | W2 …")
        if r == header - 1 and len(cols) >= 2 and all(is_text(cells[(r, c)].value) for c in cols) \
                and sum(1 for c in cols if c not in hdr_cols) >= 2:
            super_rows.append(r)
            header_above = r
            continue
        if any(c in num_cols for c in cols) and len(cols) >= 1 and min(cols) > lab:
            super_rows.append(r)
        elif any(c in num_cols for c in cols) and len(cols) > 1:
            super_rows.append(r)
        else:
            txt = " ".join(str(cells[(r, c)].value) for c in sorted(cols) if cells[(r, c)].value is not None)
            title_lines.append((r, txt))

    # a daily log: the date over the first block is that block's caption, like the dates
    # over the next ones, not a sheet title
    caption_row = None
    is_date = lambda r: len(row_cells.get(r, [])) == 1 and isinstance(  # noqa: E731
        cells[(r, row_cells[r][0])].value, (dt.date, dt.datetime))
    if len(title_lines) == 1 and is_date(title_lines[0][0]) and \
            any(b.get("title_row") and is_date(b["title_row"]) for b in blocks):
        caption_row = title_lines[0][0]
        title_lines = []

    note_rows = set(spec.get("note_rows", []))
    for r in range(last_data + 1, main_end + 1):
        if row_cells.get(r) and not has_figures(r):
            note_rows.add(r)

    total_cols = []
    if "total_cols" in spec:
        total_cols = [column_index_from_string(x) if isinstance(x, str) else int(x) for x in spec["total_cols"]]
    else:
        for c in [c for c in num_cols if col_kind.get(c) == "amount"][-2:]:
            hv = cells.get((header, c))
            if hv is not None and is_text(hv.value) and TOTAL_COL_RE.search(hv.value) and len(num_cols) >= 3:
                total_cols.append(c)

    return {
        "table": True, "min_r": min_r, "max_r": max(max_r, sheet_max_r), "min_c": t_min_c, "max_c": t_max_c,
        "header": header, "label_cols": label_cols, "num_cols": num_cols, "last_data": last_data,
        "text_cols": text_cols, "col_kind": col_kind,
        "roles": roles, "title_lines": title_lines, "super_rows": super_rows, "header_above": header_above,
        "note_rows": sorted(note_rows), "total_cols": total_cols, "blocks": blocks,
        "caption_row": caption_row,
    }


# ------------------------------------------------------------ restyle -----
REF_RE = re.compile(r"(?<![A-Za-z0-9_.$])(?:(?:'([^']+)'|([A-Za-z0-9_.]+))!)?\$?([A-Z]{1,3})\$?(\d+)(?![\d(])")
RANGE_RE = re.compile(r"(?:'[^']+'!|[A-Za-z0-9_.]+!)?\$?[A-Z]{1,3}\$?\d*:\$?[A-Z]{1,3}\$?\d*")


def referenced_cells(wb, ws) -> set[str]:
    """Single cells of `ws` that some formula points to (current coordinates, e.g. 'F4')."""
    refs = set()
    for other in wb.worksheets:
        for row in [stored(other)]:
            for c in row:
                if not is_formula(c.value):
                    continue
                singles = RANGE_RE.sub(" ", re.sub(r'"[^"]*"', "", c.value))  # ranges and strings out
                for quoted, plain, col, rownum in REF_RE.findall(singles):
                    sheet = quoted or plain
                    if (sheet and sheet == ws.title) or (not sheet and other is ws):
                        refs.add(f"{col}{rownum}")
    return refs


def find_status_fills(ws, d: dict) -> dict[tuple[int, int], str]:
    """
    Fills that carry meaning on single cells ("to review", "unassigned", a key
    column marked in the header), as opposed to decoration on whole rows (header
    bands, zebra stripes, section bands). A row is a band when one colour covers
    60 %+ of its non-empty cells (2 or more); inside a band, a cell of another
    colour is a mark. Only the header row and detail rows are searched: fills on
    section, subtotal and total rows are structure, which the style replaces.
    """
    if not d.get("table"):
        return {}
    marks = {}
    for t in [d] + d.get("blocks", []):
        found = _status_fills_in(ws, t, above=t is d)
        # a highlighted item: its title row (a section role) goes with the rows it heads
        for r, role in t["roles"].items():
            if role != "section":
                continue
            if r + 1 not in t.get("soft_rows", set()):
                continue
            below = {h for (rr, _), h in found.items() if rr == r + 1}
            for c in range(t["min_c"], t["max_c"] + 1):
                h = fill_hex(ws.cell(r, c), theme=True)
                if h and h in below:
                    found[(r, c)] = h
        marks.update(found)
    return marks


def _near(a: str, b: str, tol: int = 8) -> bool:
    return all(abs(int(a[i:i + 2], 16) - int(b[i:i + 2], 16)) <= tol for i in (0, 2, 4))


def _status_fills_in(ws, d: dict, above: bool = True) -> dict[tuple[int, int], str]:
    marks = {}
    # a colour behind most of the table is its background, not a mark; nor are shades a
    # few units off it (E7E9F5 next to E7E9F6: one colour picked twice)
    share = Counter()
    n_cells = 0
    for (r, c), cell in ws._cells.items():
        if d["header"] < r <= (d.get("last_data") or 10 ** 9) and d["min_c"] <= c <= d["max_c"] \
                and cell.value is not None:
            n_cells += 1
            if (h := fill_hex(cell)):
                share[h] += 1
    # most of the table: 70 %+ of its filled cells, near shades together (half the rows in
    # a colour is a highlight, not a background)
    background = [h for h in share if sum(n for g, n in share.items() if _near(g, h)) >= 0.7 * max(n_cells, 1)]

    def is_bg(h):
        return any(_near(h, b) for b in background)
    # note rows too: a colour legend under the table must keep the colours it explains
    rows = [d["header"]] + [r for r, role in d["roles"].items() if role == "detail"] + list(d.get("note_rows", []))
    band_rows = Counter()   # how many detail rows each colour covers as a band
    soft_rows = Counter()   # the same, theme colours included (soft highlight bands)
    for r in rows[1:]:
        hs = [fill_hex(ws.cell(r, c)) for c in range(d["min_c"], d["max_c"] + 1)]
        for h in {x for x in hs if x and hs.count(x) >= 2}:
            band_rows[h] += 1
        hs = [fill_hex(ws.cell(r, c), theme=True) for c in range(d["min_c"], d["max_c"] + 1)]
        for h in {x for x in hs if x and hs.count(x) >= 2}:
            soft_rows[h] += 1
    for r in rows:
        filled, nonempty = {}, 0
        for c in range(d["min_c"], d["max_c"] + 1):
            cell = ws.cell(r, c)
            nonempty += cell.value is not None and str(cell.value).strip() != ""
            h = fill_hex(cell)
            if h and not is_bg(h):
                filled[c] = h
        # a soft band on a few detail rows of a long table highlights those rows (optional
        # scope, "phase II"): zebra stripes cover about half the rows, a highlight a few
        # Bold banded rows are headings or key lines (structure), and a band over the figures
        # alone marks a result: only a plain row banded label and all is a highlight
        soft = {c: h for c in range(d["min_c"], d["max_c"] + 1)
                if (h := fill_hex(ws.cell(r, c), theme=True)) and not is_bg(h)}
        if soft and r != d["header"]:
            s_major, s_n = Counter(soft.values()).most_common(1)[0]
            texts = [c for c in soft if is_text(ws.cell(r, c).value)]
            bold = any(ws.cell(r, c).font is not None and ws.cell(r, c).font.b for c in soft)
            covers_label = any(c in d.get("label_cols", []) or c <= min(d.get("label_cols") or [c]) for c in texts)
            if s_n >= 2 and s_n >= 0.6 * max(nonempty, 1) and not aggressive(s_major) and not _too_dark(s_major) \
                    and not bold and covers_label and len(rows) >= 10 and soft_rows[s_major] <= 0.2 * (len(rows) - 1):
                for c, h in soft.items():
                    if h == s_major:
                        marks[(r, c)] = h
                d.setdefault("soft_rows", set()).add(r)
        if not filled:
            continue
        major, n = Counter(filled.values()).most_common(1)[0]
        n = sum(1 for h in filled.values() if _near(h, major))
        band = n >= 2 and n >= 0.6 * max(nonempty, 1)
        filled = {c: (major if _near(h, major) else h) for c, h in filled.items()}
        for c, h in filled.items():
            v = ws.cell(r, c).value
            year = isinstance(v, int) and 1900 <= v <= 2100 and r <= d["header"] and aggressive(h)
            if (not band or h != major) and not _too_dark(h) and not year:
                marks[(r, c)] = h
        # a loud colour over the figures of one detail row (yellow "input" rows in a budget)
        # marks that row; zebra stripes and section bands repeat on many rows and are soft
        if band and r != d["header"] and aggressive(major) and _bright(major) and band_rows[major] <= 3:
            for c, h in filled.items():
                v = ws.cell(r, c).value
                if h == major and is_figure(v) and not is_formula(v):   # typed inputs, not results
                    marks[(r, c)] = h
    # input parameters above the table (a figure in a loud fill: "IPC 4 %"); only above the
    # main table (further tables would rescan everything above them: quadratic on daily logs)
    for (r, c), cell in (list(ws._cells.items()) if above else []):
        if r >= d["header"]:
            continue
        if True:
            h = fill_hex(cell, theme=True)
            year = isinstance(cell.value, int) and 1900 <= cell.value <= 2100   # a "2026" super-header
            total = is_formula(cell.value) and re.search(r"\b(?:SUBTOTAL|SUM)\(", cell.value, re.I)
            if h and aggressive(h) and not _too_dark(h) and not year and not total \
                    and (is_num(cell.value) or is_formula(cell.value)):
                marks[(r, c)] = h
    return marks


def _bright(h: str) -> bool:
    """Highlighter colours (yellow, light green) mark inputs; strong dark bands are structure."""
    return max(int(h[i:i + 2], 16) for i in (0, 2, 4)) >= 0xD9


def _too_dark(h: str) -> bool:
    """Black or near-black fills (header bands with white text, rules drawn as filled
    cells) are decoration, never a status mark."""
    r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    return max(r, g, b) < 0x60


DECORATIVE_CF = ("colorScale", "dataBar", "iconSet")

# One mapping per workbook, so a legend and the cells it explains keep the same colour.
PALETTE: dict[str, str] = {}


def status_colour(h: str) -> str:
    """
    Colour for a status mark or a conditional-format fill. Colours that are already soft
    stay as they are (they mean something and pass the audit); loud ones become a soft
    tint of the same hue. Mono: every colour becomes a distinct grey (pure greys stay).
    """
    h = h.upper()
    if h in PALETTE:
        return PALETTE[h]
    r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    if cs.THEME == "mono":
        if r == g == b:
            out = h
        else:
            used = set(PALETTE.values())
            out = next((x for x in cs.STATUS_GREYS if x not in used), cs.STATUS_GREYS[-1])
    elif aggressive(h):
        out = cs.soft_tint(h)
        k = 0
        while out in PALETTE.values() and k < 3:   # two loud colours of one hue stay apart
            k += 1
            out = cs.soft_tint(h, k)
    else:
        out = h
    PALETTE[h] = out
    return out


def _hex(color) -> str | None:
    # legacy palette colours (indexed 2-63: 10 is pure red) count like their rgb value
    if color is not None and getattr(color, "type", None) == "indexed":
        from openpyxl.styles.colors import COLOR_INDEX
        i = color.indexed
        return COLOR_INDEX[i][-6:].upper() if isinstance(i, int) and 2 <= i < 64 else None
    if color is None or getattr(color, "type", None) != "rgb" or not isinstance(color.rgb, str):
        return None
    v = color.rgb[-6:].upper()
    return v if re.fullmatch(r"[0-9A-F]{6}", v) else None


def _rgb_set(color) -> str | None:
    """An rgb colour that is actually set (not the empty 00000000)."""
    if color is not None and getattr(color, "type", None) == "indexed":
        return _hex(color)
    if color is None or getattr(color, "type", None) != "rgb" or not isinstance(color.rgb, str):
        return None
    if color.rgb.upper() == "00000000":
        return None
    return _hex(color)


def mute_conditional_formats(ws) -> tuple[int, int]:
    """
    Keep rules that flag a state, with their colours muted (fills → soft tint of the same
    hue, loud text → dark desaturated ink); drop colour scales, data bars and icon sets.
    Returns (rules kept, rules dropped).
    """
    old = ws.conditional_formatting
    new = ConditionalFormattingList()
    kept = dropped = 0
    for rng in old:
        for rule in rng.rules:
            if rule.type in DECORATIVE_CF:
                dropped += 1
                continue
            dxf = rule.dxf
            if dxf is not None and dxf.fill is not None:
                # Excel files written by other tools may leave bgColor empty (00000000)
                # and put the colour in fgColor
                h = next((x for x in (_rgb_set(dxf.fill.bgColor), _rgb_set(dxf.fill.fgColor)) if x), None)
                if h and h != "FFFFFF":
                    tint = "FF" + status_colour(h)
                    dxf.fill = PatternFill(bgColor=tint, fgColor=tint, fill_type=dxf.fill.fill_type or "solid")
            if dxf is not None and dxf.font is not None:
                h = _hex(dxf.font.color)
                if h and aggressive(h):
                    f = copy(dxf.font)
                    f.color = cs.muted_ink(h)
                    dxf.font = f
            new.add(str(rng.sqref), rule)
            kept += 1
    ws.conditional_formatting = new
    return kept, dropped


def fix_external_links(wb, path: str) -> None:
    """
    An external link saved by Excel may list several paths to the same book (alternate
    URLs). openpyxl keeps the first one but the book still points at the id Excel used,
    so the saved file will not open. Keep the path with that id.
    """
    import zipfile
    from openpyxl.packaging.relationship import RelationshipList
    from openpyxl.xml.functions import fromstring
    try:
        z = zipfile.ZipFile(path)
    except (OSError, zipfile.BadZipFile):
        return
    rels = {}
    for name in z.namelist():
        if re.fullmatch(r"xl/externalLinks/_rels/externalLink\d+\.xml\.rels", name):
            rels[name] = list(RelationshipList.from_tree(fromstring(z.read(name))))
    for link in getattr(wb, "_external_links", []):
        book, kept = link.externalBook, link.file_link
        if book is None or kept is None or book.id == kept.Id:
            continue
        for lst in rels.values():
            if any(r.Id == kept.Id and r.Target == kept.Target for r in lst):
                used = next((r for r in lst if r.Id == book.id), None)
                if used is not None:
                    link.file_link = used
                break
        if link.file_link.Id != book.id:
            book.id = link.file_link.Id


def mute_tab_colours(wb, original: dict, skip: set[str]) -> int:
    """Sheet tab colours group sheets: keep the grouping, in dark muted tones (greys in mono)."""
    ranks: dict[str, str] = {}   # original → muted
    n = 0
    for ws in wb.worksheets:
        if ws.title in skip or original.get(ws.title) is None:
            continue
        h = _hex(original[ws.title])
        if h is None:
            ws.sheet_properties.tabColor = None
            continue
        if h not in ranks:
            k, m = 0, cs.muted_ink(h, 0)
            while m in ranks.values() and k < 5:
                k += 1
                m = cs.muted_ink(h, k)
            ranks[h] = m
        ws.sheet_properties.tabColor = "FF" + ranks[h]
        n += 1
    return n


def restyle_form(ws) -> list[str]:
    """Covers and forms: keep the layout (merges, frames, sizes, row heights, widths, so
    pictures keep their shape); unify the font family, mute loud colours, hide gridlines."""
    family = cs.font("body").name
    fonts = fills = 0
    for c in stored(ws):
        f = c.font
        if f is not None and f.name != family and (f.name or "").lower() not in SYMBOL_FONTS:
            nf = copy(f)
            nf.name = family
            c.font = nf
            fonts += 1
        h = fill_hex(c, theme=True)
        if h and aggressive(h):
            c.fill = cs.status_fill(status_colour(h))
            fills += 1
    ws.sheet_view.showGridLines = False
    return [f"cover or form sheet: layout kept (merged cells, frames, sizes); font family unified in "
            f"{fonts} cell(s)" + (f", {fills} loud fill(s) muted" if fills else "")]


def restyle_sheet(wb, ws, spec: dict, opts, cached: dict | None = None) -> list[str]:
    log = []
    if spec.get("skip"):
        return ["skipped (spec)"]
    if not spec.get("header_row") and not spec.get("form") is False and (spec.get("form") or is_form_sheet(ws)):
        return restyle_form(ws)

    # 1. unmerge, remembering horizontal spans
    spans = []
    for rng in list(ws.merged_cells.ranges):
        spans.append((rng.min_row, rng.min_col, rng.max_row, rng.max_col))
        ws.unmerge_cells(str(rng))
    if spans:
        log.append(f"unmerged {len(spans)} range(s)")

    # 2. snapshot original formats (needed to choose number kinds)
    orig_fmt = {}
    for c in stored(ws):
        if c.value is not None:
            orig_fmt[(c.row, c.column)] = (c.number_format or "General", c.is_date)

    symbols, inks = meaning_fonts(ws)
    # long text that wraps onto several lines (item descriptions in a bill of quantities):
    # the wrap and the column width it was written for are kept, or the text is cut off
    wrapped = {(c.row, c.column) for c in stored(ws)
               if is_text(c.value) and c.alignment is not None and c.alignment.wrap_text and len(c.value) > 20}
    # comments pulled in by a formula (=CHOOSE(month, …)) wrap the same way, on the left
    text_formulas = {(c.row, c.column) for c in stored(ws)
                     if is_formula(c.value) and c.alignment is not None and c.alignment.wrap_text
                     and isinstance((cached or {}).get((c.row, c.column)), str)
                     and len((cached or {})[(c.row, c.column)]) > 20}
    wrapped |= text_formulas
    # helper values hidden in the background colour (white on white) stay hidden
    hidden = set()
    for c in stored(ws):
        if c.value is None or c.font is None or c.font.color is None:
            continue
        ink = _colour_hex(c.font.color, ws.parent)
        if ink and ink == (fill_hex(c, theme=True) or "FFFFFF"):
            hidden.add((c.row, c.column))
    wrap_widths = {}
    for (_, col) in wrapped:
        w = ws.column_dimensions[get_column_letter(col)].width
        if w:
            wrap_widths[col] = w

    emoji_cells = 0
    trace = TRACE.setdefault(ws.title, {"dr": 0, "dc": 0, "box": None, "title_rows": [], "edited": set(), "cased": set()})
    for c in stored(ws):
        if is_text(c.value) and cs.has_emoji(c.value):
            c.value = cs.strip_emoji(c.value)
            trace["edited"].add((c.row, c.column))
            emoji_cells += 1
    if emoji_cells:
        log.append(f"removed emojis from {emoji_cells} cell(s)")

    d = detect(ws, spec, cached)
    if d is None:
        cs.set_canvas(ws)
        return log + ["empty sheet: canvas only"]

    # status marks survive the wipe (in muted tones) unless the user asks to drop them
    marks = {} if opts.drop_status else find_status_fills(ws, d)

    # 3. wipe styles. Values are not touched. Conditional formats that flag a state
    #    (a traffic light, "overdue") are kept with muted colours; scales, bars and icons go.
    kept_cf, dropped_cf = mute_conditional_formats(ws)
    if dropped_cf:
        log.append(f"removed {dropped_cf} decorative conditional format(s) (colour scales, data bars, icons)")
    if kept_cf:
        log.append(f"kept {kept_cf} conditional format rule(s) with muted colours")
    # Excel tables: a built-in Medium/Dark style paints its own header band and stripes
    for tbl in ws.tables.values():
        if tbl.tableStyleInfo is None or tbl.tableStyleInfo.name:
            tbl.tableStyleInfo = TableStyleInfo(name=None, showFirstColumn=False, showLastColumn=False,
                                                showRowStripes=False, showColumnStripes=False)
    if ws.tables:
        log.append(f"cleared the built-in style of {len(ws.tables)} Excel table(s)")
    case_changes = []
    # the used range up to the last column with a value, plus any stored cell beyond it
    # (rows formatted out to column XFD hold styles there, not data)
    body_font, plain = cs.font("body"), Alignment()
    right = max(d["max_c"], last_value_col(ws))
    beyond = [c for c in stored(ws) if c.column > right and c.row <= d["max_r"]]
    for row in ws.iter_rows(min_row=1, max_row=d["max_r"], min_col=1, max_col=right):
        for c in row:
            c.font = body_font
            c.fill = cs.NO_FILL
            c.border = cs.NO_BORDER
            c.alignment = plain
    for c in beyond:
        c.font = body_font
        c.fill = cs.NO_FILL
        c.border = cs.NO_BORDER
        c.alignment = plain
    for r in range(1, d["max_r"] + 1):
        if ws.row_dimensions[r].height:
            ws.row_dimensions[r].height = None
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 100

    if not d["table"]:
        return log + restore_meaning_fonts(ws, symbols, inks) + ["no table detected: fonts and canvas only"]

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
    # the title block is rewritten as up to 3 single-cell lines; anything richer stays put
    complex_title = len(title_lines) > 3 or any(
        sum(1 for c in range(1, last_value_col(ws) + 1) if ws.cell(r, c).value is not None) > 1
        for r, _ in title_lines)
    blocker = blocker or ("title block with several cells per line or more than 3 lines" if complex_title else None)
    blocker = blocker or ("several tables on the sheet" if d["blocks"] else None) \
        or ("has conditional formatting" if kept_cf else None) or shift_blockers(wb, ws)
    can_shift = blocker is None and bool(dr or dc)
    if can_shift:
        for r, _ in title_lines:
            for c in range(1, d["max_c"] + 1):
                ws.cell(r, c).value = None
    if (dr or dc) and can_shift:
        ws.move_range(f"{get_column_letter(d['min_c'])}{first_table_row}:{get_column_letter(d['max_c'])}{d['max_r']}",
                      rows=dr, cols=dc, translate=True)
        if ws.auto_filter.ref:   # openpyxl does not move the filter range with the cells
            c1, r1, c2, r2 = range_boundaries(ws.auto_filter.ref)
            ws.auto_filter.ref = f"{get_column_letter(c1 + dc)}{r1 + dr}:{get_column_letter(c2 + dc)}{r2 + dr}"
            log.append(f"moved the autofilter to {ws.auto_filter.ref}")
        log.append(f"moved table by {dr:+d} rows, {dc:+d} cols (formulas translated)")
        trace.update(dr=dr, dc=dc, box=(d["min_c"], first_table_row, d["max_c"], d["max_r"]),
                     title_rows=[r for r, _ in title_lines])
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
    text_cols = [C(c) for c in d["text_cols"]]
    col_kind = d["col_kind"]
    amount_cols = [c for c in d["num_cols"] if col_kind.get(c) == "amount"]
    hdr = R(header)

    # title block: rewritten at B2:B4 when the table moved; otherwise styled where it is,
    # so nothing that may be referenced moves and lines with several cells stay apart.
    if can_shift or not title_lines:
        tcol = first_col if not can_shift else 2
        trow = 2 if can_shift else max(1, hdr - n_title - 1)
        for i, (txt, role) in enumerate([(title, "title"), (subtitle, "subtitle"), (units, "units")]):
            if txt and trow + i < R(first_table_row) and (can_shift or ws.cell(trow + i, tcol).value is None):
                cell = ws.cell(trow + i, tcol, txt)
                cell.font = cs.font(role)
                cell.alignment = cs.ALIGN_LEFT
    else:
        roles_in_place = ["title", "subtitle"] + ["section"] + ["note"] * len(title_lines)
        for (r, _), role in zip(title_lines, roles_in_place):
            for c in range(1, last_value_col(ws) + 1):
                cell = ws.cell(r, c)
                if cell.value is not None:
                    cell.font = cs.font(role)
                    cell.alignment = cs.ALIGN_LEFT
            if role == "title":
                ws.row_dimensions[r].height = 20
    if can_shift:
        ws.row_dimensions[1].height = 8
        ws.column_dimensions["A"].width = 2
        if title:
            ws.row_dimensions[2].height = 20

    # 5. number kinds: percent per cell, decimals per table
    dec_votes = [0, 0]
    mags = []
    for r in range(header + 1, d["last_data"] + 1):
        for c in amount_cols:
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

    # decimals per column where the format the column already had requires it (a price
    # quoted to 3 decimals keeps 3, a volume keeps none); a spec or --decimals overrides it
    per_col = opts.decimals == "auto" and "decimals" not in spec
    col_dec: dict[int, int | None] = {}

    def column_decimals(c_orig: int) -> int | None:
        if c_orig not in col_dec:
            votes = Counter()
            numeric = 0
            for (r, c), (f, is_date) in orig_fmt.items():
                if c != c_orig or is_date or r <= header:
                    continue
                v = ws.cell(R(r), C(c)).value
                if not (is_num(v) or is_formula(v)):
                    continue
                numeric += 1
                first = f.split(";")[0]
                if f == "General" or "%" in first or not re.search(r"0", first):
                    continue
                m = re.search(r"\.(0+)", first)
                votes[len(m.group(1)) if m else 0] += 1
            dec = None
            if votes and numeric:
                d, n = votes.most_common(1)[0]
                if n >= 0.7 * sum(votes.values()) and sum(votes.values()) >= 0.5 * numeric:
                    dec = d
            col_dec[c_orig] = dec
        return col_dec[c_orig]

    # models laid out by rows (months across, one unit per row: hours, %, MW, EUR/MWh):
    # each row has one format and the rows differ, so a per-column format would round
    # 168.7 EUR/MWh to 169. Then each row keeps its own decimals.
    row_dec: dict[int, tuple[bool, int]] = {}
    if per_col:
        for r in range(header + 1, d["last_data"] + 1):
            votes = Counter()
            for c in amount_cols:
                f, is_date = orig_fmt.get((r, c), ("General", False))
                v = ws.cell(R(r), C(c)).value
                first = f.split(";")[0]
                if is_date or f == "General" or not (is_num(v) or is_formula(v)) or not re.search(r"0", first):
                    continue
                m = re.search(r"\.(0+)", first)
                votes[("%" in first, len(m.group(1)) if m else 0)] += 1
            if sum(votes.values()) >= 2:
                key, n = votes.most_common(1)[0]
                if n >= 0.9 * sum(votes.values()):
                    row_dec[r] = key
        # three or more row formats: a model by rows, not a sloppy table (0 vs 2 decimals)
        if len(set(row_dec.values())) < 3:
            row_dec = {}

    def row_format(r_orig: int, k: str) -> str | None:
        key = row_dec.get(r_orig)
        if key is None or k not in ("amount", "amount2", "amount3", "rate", "percent"):
            return None
        pct, n = key
        if pct != (k == "percent"):
            return None
        z = "0." + "0" * n if n else "0"
        body = (z + "%") if pct else ("#,##" + z)
        return f'{body};({body});"–"'

    def amount_for(c_orig: int) -> str:
        # The table rule (whole units for large amounts) stands, with two exceptions taken
        # from the column's own format: 3+ decimals are kept (rounding would hide a spread
        # of 0.004), and a column formatted without decimals gets none added (volumes, days).
        d = column_decimals(c_orig) if per_col else None
        if d is not None and d >= 3:
            return "amount3" if d == 3 else "rate"
        if d == 0 and amount_kind == "amount2":
            return "amount"
        return amount_kind

    def kind_for(r_orig, c_orig, row_label, kinds, pcts):
        f, is_date = orig_fmt.get((r_orig, c_orig), ("General", False))
        ck = kinds.get(c_orig, "amount")
        if is_date or ck == "date":
            return "date"
        if ck in ("integer", "quantity", "rate", "mixed"):
            return ck
        if "%" in f or (row_label and "%" in row_label) or c_orig in pcts:
            return "percent"
        if re.fullmatch(r'0\.0"?x"?', f.split(";")[0] or ""):
            return "multiple"
        return amount_for(c_orig)

    def style_body(b_header, b_last, b_roles, b_min_c, b_max_c, b_labels, b_numeric, kinds):
        """Body rows of one table (original coordinates in, sheet coordinates styled)."""
        pcts = {c for c in kinds if "%" in str(ws.cell(R(b_header), C(c)).value or "")}
        lo, hi = C(b_min_c), C(b_max_c)
        in_section = False
        has_chapters = "chapter" in b_roles.values()
        for r_orig in range(b_header + 1, b_last + 1):
            r = R(r_orig)
            role = b_roles.get(r_orig, "detail")
            if role == "spacer":
                continue
            row_label = next((ws.cell(r, c).value for c in b_labels if is_text(ws.cell(r, c).value)), "")
            for c_orig in range(b_min_c, b_max_c + 1):
                c = C(c_orig)
                cell = ws.cell(r, c)
                if c in b_numeric:
                    k = kind_for(r_orig, c_orig, row_label, kinds, pcts)
                    if k == "mixed":
                        cs.style_body_cell(cell, "label")
                        if is_num(cell.value) or is_formula(cell.value):
                            cell.alignment = cs.ALIGN_RIGHT
                    else:
                        cs.style_body_cell(cell, k)
                        rf = row_format(r_orig, k)
                        if rf:
                            cell.number_format = rf
                else:
                    lvl = 1 if (in_section and role == "detail" and c == b_labels[0]) else 0
                    cs.style_body_cell(cell, "label", indent_level=lvl)
            if role == "chapter":
                cs.style_section_row(ws, r, lo, hi, first=(r_orig == b_header + 1))
                in_section = True
            elif role == "section" and has_chapters:   # an item title under a chapter
                for c in range(lo, hi + 1):
                    ws.cell(r, c).font = cs.font("subtotal")
                in_section = True
            elif role == "section":
                cs.style_section_row(ws, r, lo, hi, first=(r_orig == b_header + 1))
                in_section = True
            elif role == "subtotal":
                cs.style_subtotal_row(ws, r, lo, hi, label_cols=len(b_labels))
                in_section = False
            elif role == "grand":
                cs.style_grand_total_row(ws, r, lo, hi, label_cols=len(b_labels))
                in_section = False

    # 6. header row (+ super-headers)
    numeric_set = set(num_cols)
    for c in range(first_col, last_col + 1):
        v = ws.cell(hdr, c).value
        if isinstance(v, (dt.date, dt.datetime)):
            ws.cell(hdr, c).number_format = cs.FMT["month"]
    cs.style_header_row(ws, hdr, first_col, last_col, numeric_set)
    if d.get("header_above"):
        cs.style_header_row(ws, R(d["header_above"]), first_col, last_col, numeric_set)
        for c in range(first_col, last_col + 1):   # one band over both rows: the rule goes under the lower
            ws.cell(R(d["header_above"]), c).border = Border()
    for sr in d["super_rows"]:
        if sr == d.get("header_above"):
            continue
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
    style_body(header, d["last_data"], roles, d["min_c"], d["max_c"], label_cols, numeric_set, col_kind)

    # 7b. further tables on the sheet: title as a section label, own header band and column kinds
    if d["caption_row"]:   # the first day of a daily log: a caption like the next days'
        tr = R(d["caption_row"])
        for c in range(first_col, last_col + 1):
            ws.cell(tr, c).font = cs.font("section")
            ws.cell(tr, c).alignment = Alignment(horizontal="left", vertical="bottom")
        ws.row_dimensions[tr].height = 22
    for blk in d["blocks"]:
        lo, hi = C(blk["min_c"]), C(blk["max_c"])
        if blk["title_row"]:
            tr = R(blk["title_row"])
            for c in range(lo, hi + 1):
                ws.cell(tr, c).font = cs.font("section")
                ws.cell(tr, c).alignment = Alignment(horizontal="left", vertical="bottom")
            ws.row_dimensions[tr].height = 22
        for i, cr in enumerate(blk.get("captions", [])):
            for c in range(lo, hi + 1):
                cell = ws.cell(R(cr), c)
                if cell.value is not None:
                    cell.font = cs.font("section" if i == 0 else "note")
                    cell.alignment = cs.ALIGN_LEFT
        b_numeric = {C(c) for c in blk["num_cols"]}
        cs.style_header_row(ws, R(blk["header"]), lo, hi, b_numeric)
        style_body(blk["header"], blk["last_data"], blk["roles"], blk["min_c"], blk["max_c"],
                   [C(c) for c in blk["label_cols"]], b_numeric, blk["col_kind"])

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
    cs.fit_columns(ws, hdr, R(d["last_data"]), first_col, last_col, set(label_cols) | set(text_cols), header_row=hdr)
    # formula cells are sized blind (no value): widen figure columns to fit cached results
    if cached:
        need = 0
        for c in amount_cols:
            for r in range(header + 1, d["last_data"] + 1):
                v = cached.get((r, c))
                if is_num(v) and is_formula(ws.cell(R(r), C(c)).value):
                    places = {"amount": 0, "amount2": 2, "amount3": 3, "rate": 4}.get(amount_for(c), 2)
                    need = max(need, len(f"{abs(v):,.{places}f}") + 3)
        if need:
            for c in amount_cols:
                col = ws.column_dimensions[get_column_letter(C(c))]
                col.width = max(col.width or 0, min(18, need))
    side = [blk for blk in d["blocks"] if blk.get("side")]
    for blk in side:
        cs.fit_columns(ws, R(blk["header"]), R(blk["last_data"]), C(blk["min_c"]), C(blk["max_c"]),
                       {C(c) for c in blk["label_cols"] + blk["text_cols"]}, header_row=R(blk["header"]))
    # tables side by side: freeze rows only, a frozen column would cut through the others
    # a frozen block wider than a few label columns would fill the screen (a grid of 75 week columns)
    # openpyxl keeps the old selections: one left on a pane the new freeze does not have
    # (topRight with rows frozen only) makes Excel refuse the file. Start the view clean.
    from openpyxl.worksheet.views import Selection
    ws.sheet_view.selection = [Selection()]
    ws.sheet_view.topLeftCell = None
    ws.sheet_view.pane = None
    ws.freeze_panes = ws.cell(hdr + 1, 1 if side or len(label_cols) > 4 else label_cols[-1] + 1)
    cs.set_print(ws, hdr, last_col - first_col + 1)

    # 9. sentence case, only when asked (--case) and only on structural text:
    #    header row and the labels of section / subtotal / total rows. Data is content.
    if opts.case:
        targets = [ws.cell(hdr, c) for c in range(first_col, last_col + 1)]
        for r_orig, role in roles.items():
            if role in ("section", "subtotal", "grand"):
                targets.append(ws.cell(R(r_orig), label_cols[0]))
        keys = referenced_cells(wb, ws)
        kept = 0
        for cell in targets:
            new = clean_text(cell.value, True)
            if new == cell.value:
                continue
            if cell.coordinate in keys:   # a formula uses this text as a key (SUMIFS criterion, lookup)
                kept += 1
                continue
            case_changes.append(f"{cell.coordinate}: {cell.value!r} → {new!r}")
            trace["cased"].add((cell.row, cell.column))
            cell.value = new
        if kept:
            log.append(f"left {kept} ALL CAPS cell(s) as is: formulas use them as keys")
    if case_changes:
        log.append(f"ALL CAPS → sentence case in {len(case_changes)} cell(s) (check proper names): "
                   + "; ".join(case_changes[:6]) + (" …" if len(case_changes) > 6 else ""))

    log += restore_meaning_fonts(ws, symbols, inks, R, C)

    # 10a. wrapped text back on, at the width it was written for (never narrower)
    if wrapped:
        box = trace.get("box")

        def moved(r, c):
            inside = box is not None and box[0] <= c <= box[2] and box[1] <= r <= box[3]
            return (r + dr, c + dc) if inside else (r, c)
        cols, rows_top = set(), set()
        for (r, c) in wrapped:
            rr, cc = moved(r, c)
            cell = ws.cell(rr, cc)
            al = copy(cell.alignment)
            al.wrap_text = True
            al.vertical = "top"
            if (r, c) in text_formulas:
                al.horizontal = "left"
            cell.alignment = al
            cols.add((c, cc))
            rows_top.add(rr)
            ws.row_dimensions[rr].height = None   # Excel fits the row to the wrapped text
        for rr in rows_top:   # unit and figures read on the first line of the text, as written
            for col in range(1, ws.max_column + 1):
                cell = ws._cells.get((rr, col))
                if cell is not None and cell.value is not None and cell.alignment.vertical != "top":
                    al = copy(cell.alignment)
                    al.vertical = "top"
                    cell.alignment = al
        for c, cc in cols:
            dim = ws.column_dimensions[get_column_letter(cc)]
            if c in wrap_widths:
                dim.width = max(dim.width or 0, min(80, wrap_widths[c]))
        log.append(f"kept wrapped text in {len(wrapped)} cell(s)")

    # 10. status marks back on, in muted tones of the same hue (greys in mono)
    if marks:
        order = [h for h, _ in Counter(marks.values()).most_common()]
        tint = {h: status_colour(h) for h in order}
        for (r, c), h in marks.items():
            ws.cell(R(r), C(c)).fill = cs.status_fill(tint[h])
        counts = Counter(marks.values())
        log.append("kept status colours (loud ones as muted tints): " + ", ".join(
            (f"#{h}→#{tint[h]}" if tint[h] != h else f"#{h}") + f" ×{counts[h]}" for h in order) +
            ". If a legend names these colours, check it still reads right (or use --drop-status-fills)")

    # 10b. helper values written in the background colour stay invisible
    if hidden:
        box = trace.get("box")
        for (r, c) in hidden:
            inside = box is not None and box[0] <= c <= box[2] and box[1] <= r <= box[3]
            cell = ws.cell(r + dr, c + dc) if inside else ws.cell(r, c)
            f = copy(cell.font)
            f.color = fill_hex(cell) or "FFFFFF"
            cell.font = f
        log.append(f"kept {len(hidden)} hidden value(s) hidden (text in the background colour)")

    # 10c. a text column right after a figure column starts one indent in, so "Budget"
    # and "Comments" do not read as one heading
    if d.get("table"):
        for tb in [d] + d.get("blocks", []):
            last = max([tb["header"]] + list(tb.get("roles", {}).keys()))
            for c in tb.get("text_cols", []):
                if c - 1 not in tb.get("num_cols", []):
                    continue
                for r in range(tb["header"], last + 1):
                    cell = ws._cells.get((R(r), C(c)))
                    if cell is not None and cell.value is not None and cell.alignment.horizontal in (None, "general", "left"):
                        al = copy(cell.alignment)
                        al.horizontal, al.indent = "left", max(al.indent or 0, 1)
                        cell.alignment = al

    n = {k: sum(1 for v in roles.values() if v == k) for k in ("section", "subtotal", "grand", "chapter")}
    if n["chapter"]:
        log.append(f"{n['chapter']} chapter row(s) carry the total of the rows below them: styled as "
                   f"sections, item titles under them in bold")
    kinds = Counter(col_kind.get(c) for c in d["num_cols"])
    kind_txt = ", ".join(f"{v} {k}" for k, v in sorted(kinds.items()))
    log.append(f"header row {hdr}, {len(label_cols)} label col(s), {len(text_cols)} other text col(s), "
               f"{len(num_cols)} figure col(s) ({kind_txt or 'none'}), "
               f"{n['section']} section(s), {n['subtotal']} subtotal(s), {n['grand']} grand total(s), format {amount_kind}"
               + (f" ({len(own)} column(s) keep their own decimals: {', '.join(own)})" if (own := sorted(
                   {f"{get_column_letter(C(c))}={amount_for(c)}" for c in amount_cols if amount_for(c) != amount_kind})) else ""))
    for blk in d["blocks"]:
        bk = Counter(blk["col_kind"].get(c) for c in blk["num_cols"])
        log.append(f"further table: header row {R(blk['header'])}"
                   + (f" (title row {R(blk['title_row'])})" if blk["title_row"] else "")
                   + f", rows to {R(blk['last_data'])}, figure col(s): "
                   + (", ".join(f"{v} {k}" for k, v in sorted(bk.items())) or "none"))
    return log


def main() -> None:
    if hasattr(sys.stdout, "reconfigure"):   # em dashes and arrows on a Windows console
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("path")
    ap.add_argument("-o", "--output")
    ap.add_argument("--spec", help="JSON file with per-sheet overrides")
    ap.add_argument("--force", action="store_true",
                    help="proceed even if charts, images, pivots, slicers, sparklines or extended "
                         "conditional formats would be lost")
    ap.add_argument("--no-shift", dest="shift", action="store_false", help="never move tables to B6")
    ap.add_argument("--case", dest="case", action="store_true",
                    help="ALL CAPS headers and section/total labels → sentence case (changes those values)")
    ap.add_argument("--no-case", dest="case", action="store_false", help="(default) leave text case as is")
    ap.add_argument("--drop-status-fills", dest="drop_status", action="store_true",
                    help="remove cell-level status colours instead of keeping them as muted tints")
    ap.add_argument("--decimals", choices=["auto", "0", "2"], default="auto")
    ap.add_argument("--theme", choices=sorted(cs.THEMES), default="slate",
                    help="slate = muted corporate colour (default), mono = greyscale")
    ap.set_defaults(case=False)
    opts = ap.parse_args()

    cs.use_theme(opts.theme)
    feats = package_features(opts.path)
    lost = lost_features(feats)
    if lost and not opts.force:
        sys.exit(f"Stopped: the file contains {', '.join(lost)}, which openpyxl would drop. "
                 f"Re-run with --force to restyle a copy without them, or style it manually.")

    base, ext = os.path.splitext(opts.path)
    out = opts.output or f"{base}_boardroom{'.xlsm' if feats['macros'] else '.xlsx'}"
    if os.path.abspath(out) == os.path.abspath(opts.path):
        sys.exit("Refusing to overwrite the input file. Choose another --output.")

    spec_all = json.load(open(opts.spec, encoding="utf-8")) if opts.spec else {}
    wb = load_workbook(opts.path, keep_vba=feats["macros"])
    # an external link saved by Excel may list several paths to the same book (alternate
    # URLs); openpyxl keeps only the first but leaves the book pointing at another id, and
    # Excel then refuses to open the file. Point the book at the path that is kept.
    fix_external_links(wb, opts.path)
    # cached formula results (when the file was last saved by Excel) help type formula columns
    wb_vals = load_workbook(opts.path, data_only=True)
    print(f"Restyling {os.path.basename(opts.path)} → {os.path.basename(out)} (theme: {opts.theme})")
    restored = restore_ext_validations(wb, opts.path)
    PALETTE.clear()
    for title, n in restored.items():
        print(f"  [{title}] restored {n} drop-down list(s) that openpyxl drops (Excel 2010 extension → standard validation)")
    tab_colours = {ws.title: copy(ws.sheet_properties.tabColor) if ws.sheet_properties.tabColor else None
                   for ws in wb.worksheets}
    TRACE.clear()
    for ws in wb.worksheets:
        vs = wb_vals[ws.title]
        cached = {(c.row, c.column): c.value for c in stored(vs) if c.value is not None}
        for line in restyle_sheet(wb, ws, spec_all.get(ws.title, {}), opts, cached):
            print(f"  [{ws.title}] {line}")
    skipped = {n for n, s in spec_all.items() if s.get("skip")}
    tabs = mute_tab_colours(wb, tab_colours, skipped)
    if tabs:
        print(f"  Muted {tabs} sheet tab colour(s) (grouping kept, in dark muted tones)")
    # openpyxl does not keep cached formula results: have Excel recalculate on open,
    # otherwise formula cells look empty until the user presses F9.
    from openpyxl.workbook.properties import CalcProperties
    if wb.calculation is None:
        wb.calculation = CalcProperties()
    wb.calculation.fullCalcOnLoad = True
    if wb.calculation.calcMode == "manual":
        print("  Note: the workbook uses manual calculation (kept as is). Formula results stay blank "
              "until the user presses F9 in Excel, because openpyxl does not keep cached results.")
    wb.save(out)
    print(f"Saved {out}")
    problems = integrity_check(opts.path, out)
    if problems:
        print("INTEGRITY CHECK FAILED: do not deliver this copy.")
        for p in problems:
            print(f"  ! {p}")
        sys.exit(2)
    print("Integrity check passed: every value and formula is unchanged, and the package is sound.")


# What each sheet's restyle did on purpose, so the integrity check can tell it from damage:
# table move (rows/cols and the box moved), title rows rewritten, cells whose text was
# edited (emoji removed: original coordinates; --case: output coordinates).
TRACE: dict[str, dict] = {}


def _norm_text(v) -> str:
    return " ".join(cs.strip_emoji(str(v)).split()).casefold()


def _formula_text(v):
    return v.text if hasattr(v, "text") else v


def integrity_check(src: str, out: str) -> list[str]:
    """
    Re-read the saved copy and compare it with the original:
    - every value and formula is where it should be and unchanged (formulas of a moved
      table are compared after translating them; numbers must match exactly);
    - the package does not carry the openpyxl faults that make Excel refuse a file
      (external link pointing at a missing relationship, selections on a pane the frozen
      view does not have);
    - same sheets, in the same order.
    Returns a list of problems (empty when the copy is sound).
    """
    import zipfile
    from openpyxl.formula.translate import Translator
    problems = []
    if pictures_kept():   # logos and pictures must survive the copy
        def n_pictures(path):
            with zipfile.ZipFile(path) as z:
                return sum(drawing_objects(z.read(n).decode("utf-8", "ignore"))[0] for n in z.namelist()
                           if n.startswith("xl/drawings/") and n.endswith(".xml") and "/_rels/" not in n)
        before, after = n_pictures(src), n_pictures(out)
        if after < before:
            problems.append(f"{before - after} of {before} picture(s) lost")
    a = load_workbook(src)
    b = load_workbook(out)
    if a.sheetnames != b.sheetnames:
        problems.append(f"sheets differ: {a.sheetnames} → {b.sheetnames}")
        return problems
    for wa in a.worksheets:
        wb_ = b[wa.title]
        tr = TRACE.get(wa.title, {"dr": 0, "dc": 0, "box": None, "title_rows": [], "edited": set(), "cased": set()})
        bad = []
        for (r, c), cell in wa._cells.items():
            v = cell.value
            if v is None:
                continue
            box = tr["box"]
            moved = box is not None and box[0] <= c <= box[2] and box[1] <= r <= box[3]
            if box is not None and r in tr["title_rows"] and not moved:
                continue          # title rewritten at the top (logged by restyle)
            rr, cc = (r + tr["dr"], c + tr["dc"]) if moved else (r, c)
            w = wb_._cells.get((rr, cc))
            got = w.value if w is not None else None
            if isinstance(v, str) and v.startswith("=") and moved:
                try:
                    v = Translator(v, origin=cell.coordinate).translate_formula(f"{get_column_letter(cc)}{rr}")
                except Exception:
                    pass
            if _formula_text(v) == _formula_text(got) or (v == "" and got is None):
                continue      # openpyxl does not write empty strings: the cell reads the same
            if hasattr(v, "ref") and hasattr(got, "ref") and v.text == got.text:
                continue
            if ((r, c) in tr["edited"] or (rr, cc) in tr["cased"]) and isinstance(got, str) \
                    and _norm_text(v) == _norm_text(got):
                continue
            bad.append(f"{cell.coordinate}: {str(_formula_text(v))[:40]!r} → {str(_formula_text(got))[:40]!r}")
        if bad:
            problems.append(f"[{wa.title}] {len(bad)} value(s) changed or lost, e.g. " + "; ".join(bad[:3]))
    # package faults that make Excel refuse the file
    z = zipfile.ZipFile(out)
    names = set(z.namelist())
    for n in sorted(names):
        m = re.fullmatch(r"xl/externalLinks/externalLink(\d+)\.xml", n)
        if not m:
            continue
        xml = z.read(n).decode("utf-8", "replace")
        rid = re.search(r'externalBook[^>]*r:id="([^"]+)"', xml)
        rels = z.read(f"xl/externalLinks/_rels/externalLink{m.group(1)}.xml.rels").decode("utf-8", "replace") \
            if f"xl/externalLinks/_rels/externalLink{m.group(1)}.xml.rels" in names else ""
        if rid and f'Id="{rid.group(1)}"' not in rels:
            problems.append(f"{n}: the external book points at {rid.group(1)}, which its relationships do not define")
    # a sheet-local name (print titles, autofilter…) must belong to the sheet it refers to
    wbx = z.read("xl/workbook.xml").decode("utf-8", "replace")
    order = [re.search(r'name="([^"]*)"', s).group(1) for s in re.findall(r"<sheet\b[^>]*>", wbx)]
    unesc = lambda s: s.replace("&apos;", "'").replace("&amp;", "&").replace("&quot;", '"').replace("&lt;", "<").replace("&gt;", ">")  # noqa: E731
    order = [unesc(s) for s in order]
    for attrs, body in re.findall(r"<definedName\b([^>]*)>([^<]*)</definedName>", wbx):
        m = re.search(r'localSheetId="(\d+)"', attrs)
        target = re.match(r"\s*(?:'((?:[^']|'')+)'|([^!'\s]+))!", unesc(body))
        if not m or not target:
            continue
        sheet = (target.group(1) or target.group(2)).replace("''", "'")
        idx = int(m.group(1))
        if sheet in order and (idx >= len(order) or order[idx] != sheet):
            got = order[idx] if idx < len(order) else "nothing"
            problems.append(f"a name for sheet '{sheet}' is attached to '{got}' (localSheetId {idx}): "
                            f"Excel refuses the file")
    for n in sorted(names):
        if not re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n):
            continue
        xml = z.read(n).decode("utf-8", "replace")
        for view in re.findall(r"<sheetView\b.*?</sheetView>", xml, re.S):
            pane = re.search(r"<pane\b([^>]*)/>", view)
            attrs = pane.group(1) if pane else ""
            xs, ys = "xSplit=" in attrs, "ySplit=" in attrs
            allowed = {"topLeft"} | ({"topRight"} if xs else set()) | ({"bottomLeft"} if ys else set()) \
                | ({"bottomRight"} if xs and ys else set())
            panes = re.findall(r'<selection\b[^>]*pane="([^"]+)"', view)
            wrong = [p for p in panes if p not in allowed]
            dup = len(panes) != len(set(panes))
            if wrong or dup:
                problems.append(f"{n}: sheet view has selections on panes the frozen view lacks "
                                f"({', '.join(wrong) or 'duplicates'})")
    return problems


def restore_ext_validations(wb, path: str) -> dict[str, int]:
    """Write x14 data validations back as standard ones, so drop-down lists survive."""
    done = {}
    for title, rules in ext_validations(path).items():
        if title not in wb.sheetnames:
            continue
        ws = wb[title]
        for rule in rules:
            a = rule["attrs"]
            boolean = lambda k: a.get(k) in ("1", "true")  # noqa: E731
            dv = DataValidation(
                type=a.get("type"), operator=a.get("operator"),
                formula1=rule["formula1"], formula2=rule["formula2"],
                allow_blank=boolean("allowBlank"),
                showDropDown=boolean("showDropDown"),  # Excel's flag is inverted: true hides the arrow
                showInputMessage=boolean("showInputMessage"), showErrorMessage=boolean("showErrorMessage"),
                errorStyle=a.get("errorStyle"), errorTitle=a.get("errorTitle"), error=a.get("error"),
                promptTitle=a.get("promptTitle"), prompt=a.get("prompt"))
            for rng in rule["sqref"].split():
                dv.add(rng)
            ws.add_data_validation(dv)
        done[title] = len(rules)
    return done


if __name__ == "__main__":
    main()
