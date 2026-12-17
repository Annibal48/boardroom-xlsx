---
name: boardroom-xlsx
description: Gives Excel workbooks a calm, corporate design (muted navy/blue-grey palette or greyscale, fine rules, accounting conventions) and removes spreadsheet "slop" such as loud header bands, borders on every cell, merged titles, emojis, centred numbers and mixed number formats. Use when the user asks to make a spreadsheet look professional, corporate, clean or board-ready, to format, restyle, tidy up or audit the design of an .xlsx, or when building a new Excel report, budget, cash-flow, P&L or bank-balance sheet that should follow this style. Not for Google Sheets or for changing the figures themselves.
license: MIT
compatibility: Requires uv, which installs Python 3.11+ and the pinned openpyxl and Pillow from uv.lock on the first run. LibreOffice is optional, for render.py.
---

# Boardroom XLSX

Calm, corporate spreadsheet design. Structure comes from typography, white
space and a few fine rules; colour is allowed only when it is muted and supports
that structure. Two themes: **slate** (default — navy accent, soft blue-grey
header band, soft sand behind the bottom line) and **mono** (greyscale). Use mono
when the user asks for no colour, black and white, or greyscale. The full specification is in
`references/design-system.md`; the catalogue of defects is in
`references/anti-patterns.md`. Read both before the first edit in a session.

Scripts run through [uv](https://docs.astral.sh/uv/), which installs the pinned
openpyxl and Pillow from this skill's `uv.lock` on the first run. Always call them as
`uv run --project <skill> <skill>/scripts/<script>.py …`, where `<skill>` is this
SKILL.md's folder. Do not pip-install anything. If `uv` is missing, ask the user to
install it (https://docs.astral.sh/uv/getting-started/installation/).
In a sandboxed agent, uv may be refused its shared cache (`Could not acquire lock …
Access denied`). Then add `--cache-dir` with a folder you may write to, for example
`uv --cache-dir .uv-cache run --project …` in the working folder. Delete that
folder when you finish, or tell the user it can be deleted if you may not. The first run also needs network access to download the
packages; if the sandbox blocks it, ask the user to run
`uv sync --locked --project <skill>` once outside the agent.

| Script | What it does |
|--------|--------------|
| `scripts/audit.py FILE [--json]` | Read-only report of slop findings and a 0–100 score per sheet |
| `scripts/restyle.py FILE [-o OUT] [--spec SPEC.json] [--theme slate\|mono] [--case]` | Writes a restyled **copy**; values and formulas untouched |
| `scripts/corporate_style.py` | Design tokens and helpers to build new workbooks in this style |
| `scripts/render.py FILE` | Renders each sheet to PNG through LibreOffice for a visual check |

Resolve paths relative to this SKILL.md's folder. The scripts only read the workbook and
write a copy next to it (or where `-o` says); they send nothing over the network.

## Mode 1 — Audit and restyle an existing workbook

1. **Work on a copy.** Never overwrite the user's file. `restyle.py` refuses to.
2. **Audit first.** Run `audit.py` and summarise the findings in plain words:
   score per sheet and the 3–5 issues that matter most. If the package line says
   the file has charts, shapes or text boxes, pivot tables, slicers, sparklines, extended
   conditional formats or dynamic array formulas (spilling ranges), tell the user that the automated restyle would drop them
   and offer to (a) restyle a copy without them (`--force`), or (b) give
   step-by-step instructions to apply the style in Excel. Drop-down lists stored
   as Excel 2010 extensions are not a blocker: `restyle.py` writes them back.
   Pictures (logos) are not a blocker either when Pillow is installed: they are kept.
   Tell apart a **report** (title, sections, totals) from a **working file**
   (a long listing with status colours, drop-downs, helper columns): for a
   working file, say up front that the colours that mean something stay.
3. **Propose before editing** when the workbook is important or ambiguous: which
   sheets, title/subtitle/units you will use, and anything you will NOT touch.
   For a quick request ("make this look professional") go straight to step 4 and
   state your assumptions in the reply.
4. **Restyle.** Run `restyle.py`. Read its log line by line:
   - `header row …, N label col(s), N other text col(s), N figure col(s) (…),
     N section(s), N subtotal(s), N grand total(s)`: check this matches the
     sheet. Figure columns are typed as amount, integer (document numbers,
     periods, counts: no separators), rate (4 decimals) or date. If detection is
     wrong, write a spec JSON (format in the script's docstring: `header_row`,
     `label_cols`, `column_kinds`, `section_rows`, `subtotal_rows`,
     `grand_rows`, `total_cols`, `note_rows`, `decimals`, `title`, `subtitle`,
     `units`, `skip`) and run again. Row numbers and column letters in the spec
     refer to the **original** file.
   - `no title block`: supply `title`, `subtitle` (entity) and `units`
     (currency · scale · period) through the spec. Ask the user if you cannot
     infer them from the content. Write them in sentence case, and the entity as
     it is normally written ("Northwind Energy S.L.", not "NORTHWIND ENERGY S.L."),
     even when the source has it in capitals.
   - `kept status colours (loud ones as muted tints)`: cell-level colours that
     mean something ("to review", "unassigned") stay; soft ones unchanged, loud
     ones as a soft tint of the same hue. A colour legend under the table keeps
     the same colours.
     If a legend or note names the colours, tell the user. `--drop-status-fills`
     removes them, only if the user agrees they mean nothing.
   - `restored N drop-down list(s)`: expected; nothing to do.
   - `kept N conditional format rule(s) with muted colours`: a traffic light or
     similar still works, in soft tones. Scales, bars and icons are removed.
   - `cleared the built-in style of N Excel table(s)`: expected; each Excel table
     is styled on its own, and tables side by side are never moved.
   - `mixed` in the column kinds: a column of values of every sort (a name, a
     year, an amount). Its numbers keep the format they had.
   - `N column(s) keep their own decimals`: columns quoted to 3+ decimals, or
     formatted without decimals, keep that; the rest follow the table format.
   - `table left in place (title block with several cells per line …)`: the
     title rows are kept where they are, so nothing in them is lost.
   - `further table: header row …`: a second table below the main one was found
     and styled on its own. If it is not a table, pass `"single_table": true`.
   - `table left in place`: the sheet has cross-sheet or absolute references, or
     feeds a drop-down list, so the table was not moved to B6. That is expected;
     the style is still applied.
   - `cover or form sheet: layout kept`: a title page or form (many merged cells,
     few figures) keeps its frame, sizes and merges; only fonts and loud colours
     change. If it is really a table, pass `"form": false` in the spec.
   - `chapter row(s) carry the total of the rows below them`: a bill of quantities
     or a budget by chapters; chapters are styled as sections, item titles in bold.
   - `kept N hidden value(s) hidden`: helper values written in the background
     colour (white on white) stay invisible, as in the original.
   - `manual calculation`: tell the user to press F9 after opening the copy.
   Text case is left alone by default. Pass `--case` only to turn ALL CAPS
   headers and section/total labels into sentence case; data cells and cells
   that formulas use as keys are never changed. Then check proper names
   (banks, companies, people) in the `ALL CAPS → sentence case` line.
5. **Fix what the script cannot**, by hand with openpyxl and the helpers in
   `corporate_style.py`:
   - hard-coded totals (`hardcoded_totals` finding) → replace with SUM formulas
     only after confirming with the user, since that changes content;
   - side notes or unusual layouts (stacked tables, Excel tables and
     statements side by side with a repeated header are handled);
   - charts (re-create them with the chart palette from the design system).
6. **Check integrity.** `restyle.py` re-reads the copy after saving and compares
   every value and formula with the original (a moved table's formulas after
   translating them), and checks the package for faults that make Excel refuse a
   file. The last line says `Integrity check passed`. If it says
   `INTEGRITY CHECK FAILED` (exit code 2), **do not deliver the copy**: tell the
   user what the check listed and offer to style the workbook manually instead.
   **Check visually.** Run `render.py` on the output and look at every page.
   Then run `audit.py` on the output; aim for 85+ on every sheet. Fix and repeat.
7. **Deliver** the restyled copy and a 2–3 line summary of what changed. Do not
   paste the audit in full unless asked.

## Mode 2 — Build a new workbook in this style

Use `corporate_style.py` instead of styling cells ad hoc. Save the build script to a
file and run it with `uv run --project <skill> build_report.py`:

```python
import sys; sys.path.insert(0, "<skill>/scripts")
from openpyxl import Workbook
import corporate_style as cs
cs.use_theme("slate")   # or "mono"
from corporate_style import setup_sheet, write_table, write_note, finish_sheet

wb = Workbook(); ws = wb.active; ws.title = "Cash flow"
setup_sheet(ws, "Cash flow forecast 2027", "Northwind Energy S.L.", "EUR · Monthly")
first, last = write_table(
    ws, top=6, left=2,
    headers=["Concept", "Jan-27", "Feb-27", "Total"],
    kinds=["label", "amount", "amount", "amount"],
    rows=[["Operating receipts", None, None, None],
          ["Customer collections", 1240500, 1310200, "=SUM(C8:D8)"],
          ["VAT refunds", 85000, 0, "=SUM(C9:D9)"],
          ["Total operating receipts", "=SUM(C8:C9)", "=SUM(D8:D9)", "=SUM(E8:E9)"]],
    row_roles={0: "section", 3: "grand"}, total_col=3)
write_note(ws, last + 2, 2, "Source: ERP general ledger.")
finish_sheet(ws, header_row=6, label_col=2)
wb.save("cash_flow.xlsx")
```

Rules when building:
- Formulas for every total and derived figure, never typed results.
- One number format per block (`amount` for large figures, `amount2` only when
  cents matter). State currency and scale once in the units line.
- Title block in B2:B4, table header on row 6, gridlines off, freeze panes,
  print setup — `setup_sheet` + `finish_sheet` do all of this.
- For financial models, pass `input_cells` to `write_table` so hard-coded inputs
  use `INPUT_INK`.
- Variance columns (actual vs budget): `variance_font(cell, favourable)` gives
  muted sage/brick text. Never colour ordinary negatives.
- `highlight_row()` puts the soft sand tint behind one key row; the grand total
  already gets it in the slate theme. Do not highlight more than one row.
- Charts: use `cs.CHART_SERIES` in order; highlight one series, keep the rest light.

## Non-negotiables

- Muted colour only, from the theme palette. Nothing vivid or neon: no Excel
  default blue/green/orange bands, no highlighter yellow, no red negatives, no
  traffic-light cells, no colour scales or data bars. At most two fills per
  sheet (header band + one highlight), plus muted status marks on single cells
  when the colours carry meaning the user relies on.
- Colour must be redundant: the table has to read correctly in black and white.
- No merged cells; use Center Across Selection.
- No borders except: rule under the header, thin rule above subtotals, rule
  above + double rule below the grand total, thin rule left of a totals column.
- Numbers right-aligned with their headers; negatives in parentheses; zero as –.
- One font family (Arial by default), sizes 14 / 10 / 9 / 8.
- Never change values, formulas or sheet order unless the user asks.

If the user has their own house style (font, brand colour), add it as a new
entry in `THEMES` in a copy of `corporate_style.py`: keep the accent dark and
desaturated, and the fills as soft tints, so the audit's loud-colour check still
passes.
