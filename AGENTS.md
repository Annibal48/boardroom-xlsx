# AGENTS.md

Guidance for coding agents (Claude Code, Codex, GitHub Copilot, Antigravity, Grok Build…)
working on this repository. `CLAUDE.md` imports this file.

## What this is

A Claude Code plugin (and Agent Skill) that audits and restyles Excel workbooks in a
calm, corporate style. The repo root is both the **marketplace** and the **plugin**:

```
.claude-plugin/marketplace.json     marketplace (one plugin, source "./")
.claude-plugin/plugin.json          plugin manifest (name, version, icon)
.claude-plugin/icon.png             1024×1024 icon
skills/boardroom-xlsx/SKILL.md      the skill the agent loads (Agent Skills format)
skills/boardroom-xlsx/references/   design-system.md (the spec), anti-patterns.md (defect catalogue)
skills/boardroom-xlsx/scripts/      corporate_style.py, audit.py, restyle.py, render.py
examples/                           make_before.py, before.xlsx, spec.json, after*.xlsx
tests/                              make_fixtures.py (one workbook per past fault), run_tests.py
.github/workflows/tests.yml         CI: builds the fixtures and runs the tests
docs/                               README images (rendered from examples)
```

## Source of truth

- `references/design-system.md` is the spec. `scripts/corporate_style.py` implements it.
  **Change both together** (palette in `THEMES`, sizes, number formats, borders).
- `references/anti-patterns.md` lists the 22 defects. `scripts/audit.py` detects them;
  severities and penalties (high −12, medium −6, low −2) must match between the two.
- Themes: `slate` (default: navy `#1F3A5F` accent, `#DCE4ED` header band, `#EFE7D6`
  sand behind the grand total) and `mono` (greyscale). Every colour must pass
  `audit.aggressive()`: vivid = HSV s > 0.45 and v > 0.55; loud pastel = v > 0.85 and s > 0.30.

## Rules for changes

- Scripts must never modify values, formulas or sheet order, and never overwrite the input
  (`restyle.py` writes `<name>_boardroom.xlsx` by default and refuses to overwrite).
  The only exceptions are logged: emoji removal, and `--case` (opt-in: headers and
  section/total labels only, never data cells or cells that formulas use as keys).
- openpyxl keeps pictures only through Pillow (`audit.pictures_kept()`); `integrity_check()`
  counts them before and after. Shapes and text boxes (drawing anchors that are not
  pictures, `audit.drawing_objects()`) are always lost.
- openpyxl drops charts, shapes, pivots, slicers, sparklines, x14 conditional formats and
  dynamic arrays (`xl/metadata.xml` + `cm=`):
  `restyle.py` must keep stopping unless `--force`. x14 drop-down lists are rebuilt
  (`audit.ext_validations()` + `restore_ext_validations()`).
- Status colours on single cells carry meaning: `status_colour()` keeps soft ones as they
  are and turns loud ones into `soft_tint()` (same hue, s 0.24, v 0.96; greys in mono),
  with one mapping per workbook (`PALETTE`) so legends match. Note rows are scanned too
  (colour legends). The audit does not count them as rainbow fills.
- Columns are typed by content (`column_kinds()`): text, date, integer, rate, amount, and
  mixed (values of every sort: numbers keep their original format).
- Conditional-format fills: the colour may be in fgColor with bgColor 00000000.
- Decimals: per table (`amount_kind`), except columns whose own format has 3+ decimals
  (`amount3`/`rate`) or none (`amount_for()`). `move_range` does not move the autofilter:
  restyle shifts `ws.auto_filter.ref` itself.
- openpyxl writes numbers with "%.16g" (drops a 17th digit): restyle patches
  `openpyxl.cell._writer.safe_string` to write floats with repr().
- Title blocks with more than 3 lines or several cells per line block the move (they
  are styled in place). Fills darker than #606060 are never status marks.
- Side-by-side statements without Excel tables: `side_by_side_groups()` splits on the
  repeated header (2+ values shared by every group). A typed "-" counts as zero.
- Models laid out by rows (one unit per row): when 3+ rows each have their own uniform
  format, each row keeps its decimals (`row_format()`), not the column's.
- A loud band on at most 3 detail rows (yellow input rows) and loud-filled figures above
  the header (input parameters, not years) are status marks. Indexed (legacy palette)
  colours count like their rgb value (`_hex()`).
- openpyxl keeps only the first path of an external link saved with alternate URLs and
  the file then will not open in Excel: `fix_external_links()` keeps the path Excel used.
  After any change, open the outputs in Excel, not only in openpyxl.
- Never walk a whole sheet with `ws.iter_rows()`: it creates every cell of the used
  rectangle, and a row formatted out to column XFD makes that a million cells. Use
  `stored(ws)` (cells the sheet holds) and `last_value_col(ws)`.
- Stacked headers (Q1 Q1 Q1 / Forecast… / 2027 / January…): a header whose text repeats
  is a super-header; the real header is the next wide header-like row in its span.
- A further table's header must stand over the figures of the next row (a section label
  covering only the label columns is not a header).
- A loud band over a row of formulas, or a strong dark band (max channel < D9) over
  typed figures, is a key row (subtotal style). Input-row marks need a bright colour.
- Symbol fonts (Wingdings, Webdings, Symbol, Marlett) are kept: their letters are pictures.
  Loud text colours on part of a column's text cells are kept as muted ink
  (`meaning_fonts()` / `restore_meaning_fonts()`); the audit does not count symbol fonts.
- Check-lists of ticks: "X"/✓ under the header count as data when looking for it; a lone
  label on a filled band is a section in text-only tables, and such a section lets the
  list go on past an empty row. A header on two rows (labels above the empty cells of
  the header row) gets the band on both. No frozen columns when there are 5+ label columns.
- Before freezing, the sheet view is reset: old selections on a pane the new freeze does
  not have make Excel refuse the file.
- `TRACE` records what each sheet's restyle did on purpose (move, title rows, emoji and
  --case edits) so `integrity_check()` can tell it from damage. Any new step that edits a
  value must record it there.
- openpyxl numbers sheet-local names (print titles, autofilter) among worksheets only;
  Excel counts chart sheets too, and refuses the file when a name lands on a chart sheet.
  `_write_names_by_position` renumbers them; `integrity_check()` verifies each name.
- Daily logs (the same header repeated every day): a header repeated 3+ times qualifies
  even when a wider table sets the sheet's width; a date alone in its row, or a short row
  of text over a wider header, is a block caption; the first day's date is a caption too.
  Never rescan the whole sheet per block (`_status_fills_in(above=False)` for blocks).
- Covers and forms (`audit.is_form_sheet()`: 8+ merged ranges, few figures, figures typed
  as text included) keep their layout: `restyle_form()` only unifies the font family and
  mutes loud fills; the audit scores fonts and colours only there.
- Wrapped text (more than 20 characters) keeps its wrap, its column width (never narrower)
  and top alignment for its row; Excel refits the row heights on open.
- A label whose figures are SUM/SUBTOTAL of the rows right below is a "chapter" (styled as
  a section; sections under it become bold item titles). A row with a SUM/SUBTOTAL is
  never the header, nor an input parameter above the table.
- `fill_hex(cell, theme=True)` resolves theme colours (palette from `wb.loaded_theme` plus
  tint). Only key rows, soft highlight bands and forms use it: resolving themes in the
  general status scan turned themed header bands into marks (tested on the consolidated
  budget). A soft band is a highlight only on plain (not bold) rows banded label and all,
  on at most 20 % of the detail rows; a section row right above one takes its colour.
- Side by side means each group has its own row labels (text left of its figures in half
  its rows); a wide table by months (Actual | Budget | Comments per month) shares column A
  and is one table.
- A fill behind 70 %+ of a table's filled cells (near shades, a few units apart, counted
  together) is its background: never a status mark. Near shades in a row are one band.
- Values written in their background colour (white on white helpers) stay hidden;
  formulas that return long wrapped text (=CHOOSE(month, comments…)) wrap on the left.
  A text column right after a figure column starts one indent in.
- Input parameters above the table may be in a theme colour (`fill_hex(theme=True)`).
- Quantity columns (`QTY_RE`: Cantidad, Qty, Units…) holding only whole numbers use the
  `quantity` format (no decimals); with any fraction they follow the table's decimals.
- Real-world test file used for 0.2.3: a monthly plant KPI template (one wide table by
  months, the whole table on a pale background, a hidden helper value, the month to
  report typed in a theme orange, comments pulled in by CHOOSE).
- Real-world test file used for 0.2.2: a bill of quantities for a battery plant (a cover
  page with logos and a frame, chapters carrying SUBTOTALs, long descriptions, optional
  phase II items in a theme grey).
- Real-world test file used for 0.2.1: a margin and collateral log (a chart sheet in
  front, ~370 daily blocks over 8,500 rows, 600 merged ranges, a side-by-side simulation).
- Real-world test file used for 0.1.9: an engineering work plan (Wingdings faces, "done"
  tasks in green, weekly check-lists W1–W52 with X, a two-row header).
- Real-world test file used for 0.1.8: a 20-sheet consolidated budget (stacked headers,
  blue key-row bands, rows formatted out to XFD, array formulas, 23 images).
- Real-world test file used for 0.1.7: a plant budget by rows (months across, units in a
  column, yellow input rows, an external link with alternate paths, an image).
- Real-world test file used for 0.1.6: 22 sheets of statutory statements (assets |
  liabilities | P&L side by side, merged cells, multi-line title blocks).
- Real-world test file used for 0.1.5: 13 sheets of gas price series (~16,000 rows, a
  chart, autofilters, prices to 3 decimals).
- Real-world test file used for 0.1.4: a 10-sheet checklist with a priority colour legend,
  "done" rows by conditional format and columns mixing names, years and amounts.
- Stacked tables: `find_secondary_tables()` + `analyze_block()` per table; a sheet with
  several tables is never moved. A "Total …" row whose formulas match a neighbour's
  shape (`formula_shape()`) is a line item, not a subtotal.
- Excel tables (`excel_tables()`): the first is the main table, the rest are blocks with
  captions; built-in table styles are cleared. Sheets with tables or kept conditional
  formats are never moved (openpyxl does not move table refs or CF ranges).
- When the table does not move, the title lines are styled in place, never rewritten.
- Conditional formats that flag a state are kept with muted colours
  (`mute_conditional_formats()`); tab colours are muted, not removed (`mute_tab_colours()`,
  `muted_ink()`). Arrows and geometric shapes are not emojis.
- Real-world test file used for 0.1.3: a 54-sheet cash-flow model with 22 Excel tables,
  dynamic arrays, named ranges, a traffic light and colour-grouped tabs.
- Real-world test file used for 0.1.1: a 798-row bank ledger with status colours, an
  x14 drop-down and SUMIFS keyed on header cells. Re-test that kind of file after
  touching detection.
- Tables are moved to B6 only when nothing can break (`shift_blockers()`): no cross-sheet,
  absolute, named or data-validation references.
- Keep the SKILL.md frontmatter `description` under ~1,000 characters and in the third person.
- English for all repo content.
- Dependencies are pinned in `skills/boardroom-xlsx/pyproject.toml` + `uv.lock` (the plugin
  directory requires `uv run` from a committed lock). Change a version there, run `uv lock`,
  and commit both. Never tell users to pip-install.

## Verify after every change

```bash
P="uv run --project skills/boardroom-xlsx"   # pinned deps from uv.lock; LibreOffice + poppler for render.py
S=skills/boardroom-xlsx/scripts
$P tests/make_fixtures.py && $P tests/run_tests.py         # expect "N/N passed"
$P examples/make_before.py
$P $S/audit.py examples/before.xlsx | sed -n 3p             # expect a very low score
$P $S/restyle.py examples/before.xlsx -o examples/after.xlsx --spec examples/spec.json --case
$P $S/restyle.py examples/before.xlsx -o examples/after-mono.xlsx --spec examples/spec.json --case --theme mono
$P $S/audit.py examples/after.xlsx | sed -n 3p              # expect 100/100
$P $S/audit.py examples/after-mono.xlsx | sed -n 3p         # expect 100/100
$P $S/render.py examples/after.xlsx --out /tmp/r            # then look at the PNGs
claude plugin validate . --profile directory                  # expect "Validation passed"
```

Every restyle ends with `integrity_check()` (values, formulas, package faults); a run
that does not print "Integrity check passed" is a failure. When a real file breaks
something, add a fixture that reproduces the layout to `tests/make_fixtures.py` and a
test to `tests/run_tests.py` before fixing it. Real outputs must also be opened in Excel.

If the look changes, regenerate `docs/after.png`, `docs/after-banks.png` and
`docs/after-mono.png` from the renders (crop to content) so the README stays accurate.

## Release

Bump `version` in both `.claude-plugin/plugin.json` and `.claude-plugin/marketplace.json`.
