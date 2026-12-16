"""
Boardroom XLSX - corporate design tokens (muted colour or greyscale) and helpers for openpyxl.

Import this module when BUILDING a new workbook, so every sheet follows the same
design system (see ../references/design-system.md).

    import sys; sys.path.insert(0, "<skill>/scripts")
    import corporate_style as cs
    cs.use_theme("slate")      # or "mono" for greyscale
    from corporate_style import *

    wb = Workbook(); ws = wb.active
    setup_sheet(ws, "Cash flow forecast", "Northwind Energy S.L.", "EUR · Monthly")
    write_table(ws, top=6, left=2,
                headers=["Concept", "Jan-27", "Feb-27", "Total"],
                rows=[...], kinds=["label", "amount", "amount", "amount"],
                row_roles={...})
    finish_sheet(ws, header_row=6, label_col=2)
    wb.save("out.xlsx")
"""
from __future__ import annotations

import colorsys
import re
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

# ---------------------------------------------------------------- themes ----
# "slate" (default): muted corporate colour - navy accent, blue-grey band.
# "mono": greyscale only.
# Every colour is low-saturation or dark: nothing bright, nothing neon.
THEMES = {
    "slate": {
        "INK_STRONG": "1F3A5F",   # title, grand-total figures (navy)
        "INK": "262626",          # body text and numbers
        "MUTED": "6B7280",        # subtitle, units, notes
        "FAINT": "A6ADB4",        # helper columns, placeholders
        "ACCENT": "1F3A5F",       # header text, section labels, strong rules
        "RULE": "B8C2CE",         # rule above subtotals, totals-column rule
        "RULE_HAIR": "E1E6EC",    # optional block separators
        "HEADER_FILL": "DCE4ED",  # header band (soft blue-grey)
        "HIGHLIGHT_FILL": "EFE7D6",  # soft sand: the bottom line, or one key row
        "INPUT_INK": "2E5E8C",    # model mode: hard-coded inputs
        "POSITIVE": "4F7A5E",     # variance columns only: favourable (sage)
        "NEGATIVE": "7F4B40",     # variance columns only: unfavourable (muted brick)
        "CHART": ["1F3A5F", "5B7A99", "8FA9C2", "7F9C8A", "C9B38A", "A6ADB4"],
        "GRAND_FILL": True,       # bottom line sits on the soft sand highlight
    },
    "mono": {
        "INK_STRONG": "111111",
        "INK": "262626",
        "MUTED": "6B6B6B",
        "FAINT": "A6A6A6",
        "ACCENT": "262626",
        "RULE": "BFBFBF",
        "RULE_HAIR": "E3E3E3",
        "HEADER_FILL": "F2F2F2",
        "HIGHLIGHT_FILL": "F7F7F7",
        "INPUT_INK": "3E5068",
        "POSITIVE": "262626",
        "NEGATIVE": "262626",
        "CHART": ["262626", "6B6B6B", "A6A6A6", "D0D0D0"],
        "GRAND_FILL": False,
    },
}
THEME = "slate"
FONT_NAME = "Arial"
SIZE_TITLE, SIZE_SUBTITLE, SIZE_UNITS, SIZE_BODY, SIZE_NOTE = 14, 10, 9, 9, 8

FMT = {
    "amount": '#,##0;(#,##0);"–"',
    "amount2": '#,##0.00;(#,##0.00);"–"',
    "amount3": '#,##0.000;(#,##0.000);"–"',   # prices quoted to 3 decimals (energy, FX spreads)
    "thousands": '#,##0,;(#,##0,);"–"',
    "percent": '0.0%;(0.0%);"–"',
    "multiple": '0.0"x";(0.0"x");"–"',
    "date": "dd/mm/yyyy",
    "month": "mmm-yy",
    "integer": '0;-0;"–"',
    "quantity": '#,##0;(#,##0);"–"',          # whole quantities (units, pieces, headcount)
    "rate": "#,##0.0000",
    "label": "General",
    "text": "General",
}
NUMERIC_KINDS = {"amount", "amount2", "amount3", "thousands", "percent", "multiple", "integer", "quantity", "rate"}
NO_FILL = PatternFill(fill_type=None)
NO_BORDER = Border()


def use_theme(name: str = "slate") -> None:
    """Switch palette ("slate" or "mono"). Call before styling anything."""
    global THEME, INK_STRONG, INK, MUTED, FAINT, ACCENT, RULE, RULE_HAIR, HEADER_FILL
    global HIGHLIGHT_FILL, INPUT_INK, POSITIVE, NEGATIVE, CHART_SERIES, RULE_STRONG
    global FILL_HEADER, FILL_HIGHLIGHT, BORDER_HEADER, BORDER_SUBTOTAL, BORDER_GRAND, BORDER_TOTAL_COL
    global _thin_strong, _thin, _double, GRAND_FILL
    t = THEMES[name]
    GRAND_FILL = t["GRAND_FILL"]
    THEME = name
    INK_STRONG, INK, MUTED, FAINT = t["INK_STRONG"], t["INK"], t["MUTED"], t["FAINT"]
    ACCENT, RULE, RULE_HAIR, HEADER_FILL = t["ACCENT"], t["RULE"], t["RULE_HAIR"], t["HEADER_FILL"]
    HIGHLIGHT_FILL, INPUT_INK, POSITIVE, NEGATIVE = t["HIGHLIGHT_FILL"], t["INPUT_INK"], t["POSITIVE"], t["NEGATIVE"]
    CHART_SERIES = list(t["CHART"])
    RULE_STRONG = ACCENT
    FILL_HEADER = PatternFill("solid", start_color=HEADER_FILL, end_color=HEADER_FILL)
    FILL_HIGHLIGHT = PatternFill("solid", start_color=HIGHLIGHT_FILL, end_color=HIGHLIGHT_FILL)
    _thin_strong = Side(style="thin", color=RULE_STRONG)
    _thin = Side(style="thin", color=RULE)
    _double = Side(style="double", color=RULE_STRONG)
    BORDER_HEADER = Border(bottom=_thin_strong)
    BORDER_SUBTOTAL = Border(top=_thin)
    BORDER_GRAND = Border(top=_thin_strong, bottom=_double)
    BORDER_TOTAL_COL = Border(left=_thin)


use_theme("slate")


def font(role: str = "body", *, input_cell: bool = False) -> Font:
    """Return the Font for a typographic role."""
    spec = {
        "title": dict(size=SIZE_TITLE, bold=True, color=INK_STRONG),
        "subtitle": dict(size=SIZE_SUBTITLE, color=MUTED),
        "units": dict(size=SIZE_UNITS, color=MUTED),
        "header": dict(size=SIZE_BODY, bold=True, color=ACCENT),
        "body": dict(size=SIZE_BODY, color=INK),
        "section": dict(size=SIZE_BODY, bold=True, color=ACCENT),
        "subtotal": dict(size=SIZE_BODY, bold=True, color=INK),
        "grand": dict(size=SIZE_BODY, bold=True, color=INK_STRONG),
        "note": dict(size=SIZE_NOTE, italic=True, color=MUTED),
        "faint": dict(size=SIZE_BODY, color=FAINT),
    }[role]
    if input_cell and role == "body":
        spec["color"] = INPUT_INK
    return Font(name=FONT_NAME, **spec)


ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")
ALIGN_HEADER_LEFT = Alignment(horizontal="left", vertical="bottom", wrap_text=True)
ALIGN_HEADER_RIGHT = Alignment(horizontal="right", vertical="bottom", wrap_text=True)
ALIGN_CENTER_ACROSS = Alignment(horizontal="centerContinuous", vertical="center")


def indent(level: int) -> Alignment:
    return Alignment(horizontal="left", vertical="center", indent=level)


# ------------------------------------------------------------ text hygiene --
# Pictographs only. Arrows (← → ↔) and geometric shapes (■ ▲ ●) are typography and
# often carry meaning ("real ↔ forecast", "▲ 3 %"), so they are not removed.
_EMOJI = re.compile(
    "[\U0001F300-\U0001FAFF\U00002600-\U000027BF\U0001F000-\U0001F2FF"
    "\U00002B50-\U00002B55\U0000FE0F\U0000200D]+"
)


def strip_emoji(text: str) -> str:
    """Remove emojis and the space they leave; any other text (spacing, indents) stays as is."""
    if not has_emoji(text):
        return text
    out = re.sub(r"[ \t]*(?:%s)[ \t]*" % _EMOJI.pattern, " ", text)
    return out.strip(" \t") if not text[:1].isspace() else out.rstrip(" \t")


def has_emoji(text: str) -> bool:
    return bool(_EMOJI.search(text))


# ------------------------------------------------------------ sheet level --
def set_canvas(ws) -> None:
    """Gridlines off, margin column/row, zoom 100 %, no tab colour."""
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 100
    ws.sheet_properties.tabColor = None
    ws.column_dimensions["A"].width = 2
    ws.row_dimensions[1].height = 8


def setup_sheet(ws, title: str, subtitle: str | None = None, units: str | None = None) -> None:
    """Canvas + title block in B2:B4. Table should start on row 6."""
    set_canvas(ws)
    ws["B2"] = title
    ws["B2"].font = font("title")
    ws["B2"].alignment = ALIGN_LEFT
    ws.row_dimensions[2].height = 20
    if subtitle:
        ws["B3"] = subtitle
        ws["B3"].font = font("subtitle")
    if units:
        ws["B4"] = units
        ws["B4"].font = font("units")


def style_header_row(ws, row: int, first_col: int, last_col: int, numeric_cols: set[int]) -> None:
    for c in range(first_col, last_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = font("header")
        cell.fill = FILL_HEADER
        cell.border = BORDER_HEADER
        cell.alignment = ALIGN_HEADER_RIGHT if c in numeric_cols else ALIGN_HEADER_LEFT
    longest = max((len(str(ws.cell(row=row, column=c).value or "")) for c in range(first_col, last_col + 1)), default=0)
    ws.row_dimensions[row].height = 26 if longest > 14 else 18


def style_body_cell(cell, kind: str, *, indent_level: int = 0, input_cell: bool = False) -> None:
    cell.font = font("body", input_cell=input_cell)
    cell.fill = NO_FILL
    cell.border = NO_BORDER
    if kind in NUMERIC_KINDS or kind in {"date", "month"}:
        cell.number_format = FMT[kind]
        cell.alignment = ALIGN_RIGHT
    else:
        cell.alignment = indent(indent_level) if indent_level else ALIGN_LEFT


def style_section_row(ws, row: int, first_col: int, last_col: int, first: bool = False) -> None:
    """Bold label, no fill. Extra height above (instead of inserting an empty row)."""
    if not first:
        ws.row_dimensions[row].height = 22
    for c in range(first_col, last_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = font("section")
        cell.fill = NO_FILL
        cell.border = NO_BORDER
        if c == first_col:
            cell.alignment = Alignment(horizontal="left", vertical="bottom")


def style_subtotal_row(ws, row: int, first_col: int, last_col: int, label_cols: int = 1) -> None:
    for c in range(first_col, last_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = font("subtotal")
        cell.fill = NO_FILL
        cell.border = BORDER_SUBTOTAL if c >= first_col + label_cols else NO_BORDER
        if c < first_col + label_cols:
            cell.alignment = ALIGN_LEFT


def style_grand_total_row(ws, row: int, first_col: int, last_col: int, label_cols: int = 1) -> None:
    for c in range(first_col, last_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = font("grand")
        cell.fill = FILL_HIGHLIGHT if GRAND_FILL else NO_FILL
        cell.border = BORDER_GRAND
        if c < first_col + label_cols:
            cell.alignment = ALIGN_LEFT


def style_total_column(ws, col: int, first_row: int, last_row: int) -> None:
    """Thin left rule separating a totals column (e.g. FY). Weight stays as the row's."""
    for r in range(first_row, last_row + 1):
        cell = ws.cell(row=r, column=col)
        b = cell.border
        cell.border = Border(left=_thin, top=b.top, bottom=b.bottom)


STATUS_GREYS = ["EDEDED", "E0E0E0", "D3D3D3", "C6C6C6", "F5F5F5", "BABABA"]


def soft_tint(hex6: str, rank: int = 0) -> str:
    """
    Muted version of a status colour (e.g. highlighter yellow for "unassigned"):
    same hue, low saturation, light. Greys, and every colour in the mono theme,
    become distinct light greys by rank. The result passes audit.aggressive().
    """
    r, g, b = (int(hex6[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, s, _ = colorsys.rgb_to_hsv(r, g, b)
    if THEME == "mono" or s < 0.10:
        return STATUS_GREYS[min(rank, len(STATUS_GREYS) - 1)]
    r, g, b = colorsys.hsv_to_rgb(h, 0.24, 0.96)
    return "".join(f"{round(x * 255):02X}" for x in (r, g, b))


TAB_GREYS = ["595959", "7F7F7F", "A6A6A6", "404040", "BFBFBF"]


def muted_ink(hex6: str, rank: int = 0) -> str:
    """
    Dark, desaturated version of a loud colour, for sheet tabs that group sheets
    (e.g. inputs orange, outputs teal): the grouping survives, the noise does not.
    Mono: distinct greys by rank. Passes audit.aggressive().
    `rank` picks another shade when two colours would come out the same.
    """
    r, g, b = (int(hex6[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, s, _ = colorsys.rgb_to_hsv(r, g, b)
    if THEME == "mono" or s < 0.10:
        return TAB_GREYS[rank % len(TAB_GREYS)]
    # rank tells apart two loud colours of the same hue (orange and brown tabs)
    r, g, b = colorsys.hsv_to_rgb(h, 0.40, (0.52, 0.40, 0.62)[rank % 3])
    return "".join(f"{round(x * 255):02X}" for x in (r, g, b))


def status_fill(hex6: str) -> PatternFill:
    return PatternFill("solid", start_color=hex6, end_color=hex6)


def highlight_row(ws, row: int, first_col: int, last_col: int) -> None:
    """Soft background for ONE key row (e.g. the figure the reader must see). Use at most once per table."""
    for c in range(first_col, last_col + 1):
        ws.cell(row=row, column=c).fill = FILL_HIGHLIGHT


def variance_font(cell, favourable: bool) -> None:
    """Muted sage / brick text for variance columns only (never for ordinary negatives)."""
    f = cell.font
    cell.font = Font(name=f.name, size=f.size, bold=f.bold, italic=f.italic,
                     color=POSITIVE if favourable else NEGATIVE)


def write_note(ws, row: int, col: int, text: str) -> None:
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = font("note")
    cell.alignment = ALIGN_LEFT


# ------------------------------------------------------------ widths ------
def display_len(value, number_format: str = "General") -> int:
    if value is None:
        return 0
    if isinstance(value, str):
        if value.startswith("="):
            return 10
        return max(len(line) for line in value.split("\n"))
    if isinstance(value, (int, float)):
        if "%" in number_format:
            return 7
        return len(f"{abs(value):,.0f}") + 2
    return 10  # dates and others


def fit_columns(ws, first_row: int, last_row: int, first_col: int, last_col: int,
                label_cols: set[int], header_row: int | None = None) -> None:
    """Fit label columns to content (18–48) and make numeric columns uniform (11–16)."""
    numeric_width = 11
    for c in range(first_col, last_col + 1):
        longest = 0
        for r in range(first_row, last_row + 1):
            cell = ws.cell(row=r, column=c)
            if r == header_row:
                continue
            ind = (cell.alignment.indent or 0) if cell.alignment else 0
            longest = max(longest, display_len(cell.value, cell.number_format) + int(ind * 2))
        if c in label_cols:
            head = len(str(ws.cell(row=header_row, column=c).value or "")) if header_row else 0
            ws.column_dimensions[get_column_letter(c)].width = min(48, max(18, longest + 3, head + 3))
        else:
            numeric_width = max(numeric_width, min(16, longest + 2))
    for c in range(first_col, last_col + 1):
        if c not in label_cols:
            ws.column_dimensions[get_column_letter(c)].width = numeric_width


# ------------------------------------------------------------ print -------
def set_print(ws, header_row: int | None, n_cols: int) -> None:
    ws.page_setup.orientation = "landscape" if n_cols > 8 else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.5
    ws.page_margins.top = ws.page_margins.bottom = 0.6
    if header_row:
        ws.print_title_rows = f"{header_row}:{header_row}"
    ws.oddFooter.left.text = "&A"
    ws.oddFooter.left.size = 8
    ws.oddFooter.left.font = FONT_NAME
    ws.oddFooter.right.text = "Page &P of &N"
    ws.oddFooter.right.size = 8
    ws.oddFooter.right.font = FONT_NAME


def finish_sheet(ws, header_row: int, label_col: int, last_col: int | None = None) -> None:
    """Freeze panes and print setup. Call after the table is written."""
    ws.freeze_panes = ws.cell(row=header_row + 1, column=label_col + 1)
    set_print(ws, header_row, (last_col or ws.max_column))


# ------------------------------------------------------------ table -------
def write_table(ws, top: int, left: int, headers: list, rows: list[list], kinds: list[str],
                row_roles: dict[int, str] | None = None, total_col: int | None = None,
                input_cells: set[tuple[int, int]] | None = None) -> tuple[int, int]:
    """
    Write a styled table.

    headers   : list of header labels
    rows      : list of row value lists (formulas allowed, e.g. "=SUM(C8:C10)")
    kinds     : one per column: label | text | amount | amount2 | thousands |
                percent | multiple | date | month | integer (IDs, periods, counts) | rate
    row_roles : {row_index_in_rows: "section" | "detail" | "subtotal" | "grand" | "spacer"}
                default "detail" (indented when it follows a section)
    total_col : index (0-based) of a totals column to emphasise
    input_cells: {(row_idx, col_idx)} hard-coded inputs (model mode)
    Returns (first_data_row, last_row) in sheet coordinates.
    """
    row_roles = row_roles or {}
    input_cells = input_cells or set()
    last_col = left + len(headers) - 1
    numeric_cols = {left + i for i, k in enumerate(kinds) if k in NUMERIC_KINDS | {"date", "month"}}
    label_cols = {left + i for i, k in enumerate(kinds) if k in {"label", "text"}}

    for i, h in enumerate(headers):
        ws.cell(row=top, column=left + i, value=h)
    style_header_row(ws, top, left, last_col, numeric_cols)

    in_section = False
    r = top
    for idx, values in enumerate(rows):
        r = top + 1 + idx
        role = row_roles.get(idx, "detail")
        for j, v in enumerate(values):
            ws.cell(row=r, column=left + j, value=v)
        if role == "section":
            style_section_row(ws, r, left, last_col, first=(idx == 0))
            in_section = True
        elif role == "subtotal":
            for j, k in enumerate(kinds):
                style_body_cell(ws.cell(row=r, column=left + j), k)
            style_subtotal_row(ws, r, left, last_col, label_cols=len(label_cols) or 1)
            in_section = False
        elif role == "grand":
            for j, k in enumerate(kinds):
                style_body_cell(ws.cell(row=r, column=left + j), k)
            style_grand_total_row(ws, r, left, last_col, label_cols=len(label_cols) or 1)
            in_section = False
        elif role == "spacer":
            ws.row_dimensions[r].height = 8
        else:
            for j, k in enumerate(kinds):
                style_body_cell(ws.cell(row=r, column=left + j), k,
                                indent_level=1 if (in_section and k == "label" and j == 0) else 0,
                                input_cell=(idx, j) in input_cells)
    last_row = r
    if total_col is not None:
        style_total_column(ws, left + total_col, top + 1, last_row)
    fit_columns(ws, top, last_row, left, last_col, label_cols, header_row=top)
    return top + 1, last_row
