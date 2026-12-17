# Boardroom XLSX

[![tests](https://github.com/alvarovillasclaras/boardroom-xlsx/actions/workflows/tests.yml/badge.svg)](https://github.com/alvarovillasclaras/boardroom-xlsx/actions/workflows/tests.yml)

**An agent skill that turns loud, AI-looking spreadsheets into calm, corporate workbooks.**
It is a Claude Code plugin, and the same skill runs in Codex, GitHub Copilot, Antigravity,
Grok Build and any other agent that reads the open [Agent Skills](https://agentskills.io) format.

Ask an AI agent to build or fix an Excel file and you often get the same defaults:
bright blue header bands, borders around every cell, merged titles, emojis in the
labels, centred numbers and three different number formats in one column. Boardroom
XLSX replaces that with the look a CFO, an auditor or a board pack expects:
a muted navy and blue-grey palette (or pure greyscale), fine rules, accounting
conventions and nothing decorative.

| Before | After (slate) |
|--------|---------------|
| ![Before](docs/before.png) | ![After](docs/after.png) |

Greyscale version (`--theme mono`):

![After, mono theme](docs/after-mono.png)

## What it does

- **Audit.** Scores every sheet from 0 to 100 and lists the problems:
  loud fills and text colours, borders everywhere, merged cells, emojis, mixed number
  formats, red negatives, centred numbers, ALL CAPS, missing title or units,
  colour scales, hard-coded totals and more (22 patterns).
- **Restyle.** Writes a restyled *copy* of the workbook. Values and formulas are
  untouched. It detects the title block, header row, sections, subtotals and the
  grand total, then applies the design system: header band, rule above subtotals,
  double rule under the grand total, negatives in parentheses, zeros as dashes,
  frozen panes, gridlines off and print setup.
- **Build.** When the agent creates a new workbook, it uses the same tokens and
  helpers, so new reports start in this style.
- **Check.** Renders each sheet to an image so the agent can look at the result
  before handing it over.

## The style in one minute

- **Muted colour, never loud.** Navy `#1F3A5F` for titles, headers and rules, a
  soft blue-grey `#DCE4ED` header band and a soft sand `#EFE7D6` behind the
  bottom line. Prefer no colour at all? Use the `mono` theme (greyscale).
- Colour is redundant: the table still reads correctly in black and white.
- Arial throughout, 14 / 10 / 9 / 8 pt.
- Title, entity and units in B2:B4; table starts on row 6; column A and row 1
  as margins.
- `#,##0;(#,##0);"–"` for amounts, `0.0%` for percentages, one format per column.
- Subtotal: bold with a thin rule above. Grand total: bold, thin rule above and
  double rule below.
- No merged cells, no zebra stripes, no traffic-light cells, no data bars.

The full specification is in [`skills/boardroom-xlsx/references/design-system.md`](skills/boardroom-xlsx/references/design-system.md)
and the defect catalogue in [`anti-patterns.md`](skills/boardroom-xlsx/references/anti-patterns.md).

## Install

**Claude Code**

```bash
claude plugin marketplace add alvarovillasclaras/boardroom-xlsx
claude plugin install boardroom-xlsx@boardroom-xlsx
```

Or inside a session: `/plugin marketplace add alvarovillasclaras/boardroom-xlsx`, then
`/plugin install boardroom-xlsx@boardroom-xlsx`.

**Claude apps (claude.ai, desktop)**

Zip the `skills/boardroom-xlsx` folder and upload it as a skill from the app's
skills settings, where your plan and organisation allow custom skills.

**Codex, GitHub Copilot, Antigravity, Grok Build and other agents**

The skill follows the open [Agent Skills](https://agentskills.io/specification) format,
so other agents load the same folder unchanged. Most of them read
`~/.agents/skills/` for skills available in every project. Copy the folder there:

```bash
git clone --depth 1 https://github.com/alvarovillasclaras/boardroom-xlsx.git
mkdir -p ~/.agents/skills
cp -r boardroom-xlsx/skills/boardroom-xlsx ~/.agents/skills/
```

On Windows (PowerShell):

```powershell
git clone --depth 1 https://github.com/alvarovillasclaras/boardroom-xlsx.git
New-Item -ItemType Directory -Force "$HOME\.agents\skills" | Out-Null
Copy-Item -Recurse boardroom-xlsx\skills\boardroom-xlsx "$HOME\.agents\skills\"
```

To use it in one project only, copy it into that project's skills folder instead:

| Agent | Every project | One project |
|-------|---------------|-------------|
| [Codex](https://learn.chatgpt.com/docs/build-skills) (CLI, IDE, app) | `~/.agents/skills/` | `.agents/skills/` |
| [GitHub Copilot CLI](https://docs.github.com/en/copilot/how-tos/copilot-cli/customize-copilot/add-skills) | `~/.agents/skills/` or `~/.copilot/skills/` | `.agents/skills/` or `.github/skills/` |
| [Copilot in VS Code](https://code.visualstudio.com/docs/agents/reference/agent-skills-reference) | `~/.copilot/skills/` | `.github/skills/` |
| [Antigravity CLI](https://antigravity.google/docs/skills) (successor of Gemini CLI) | `~/.agents/skills/` | `.agents/skills/` |
| [Grok Build](https://docs.grok.com/build/agents-window/skills) (formerly Cursor) | `~/.agents/skills/` | `.agents/skills/` or `.cursor/skills/` |

Keep the folder name `boardroom-xlsx`: the format requires it to match the skill's name.
Restart the agent afterwards and check that the skill is listed (in most agents,
`/skills`). The agent needs permission to run shell commands, because the skill runs
its scripts with `uv`. To update, pull the repository and copy the folder again.
Agents that run commands in a sandbox (Codex, for example) may block the first
download of the packages: run `uv sync --locked --project ~/.agents/skills/boardroom-xlsx`
once in a terminal after copying the folder. If uv is then refused its shared cache,
the skill tells the agent to use a cache inside the working folder.
Paths change from release to release in some of these tools; the linked pages are
the reference.

### Requirements

- [uv](https://docs.astral.sh/uv/getting-started/installation/). It installs Python 3.11+ and the pinned
  `openpyxl` and `pillow` from `skills/boardroom-xlsx/uv.lock` on the first run. Nothing else to install.
- The scripts read the workbook and write a copy next to it. They send nothing over the network.
- Optional, for the visual check: LibreOffice (`soffice`) and poppler (`pdftoppm`).

## Use

Just ask:

> Make this workbook look professional.
> Audit the design of `budget_2027.xlsx`.
> Build a bank-balances report for these figures in a corporate style.

Or run the scripts yourself:

```bash
S=skills/boardroom-xlsx
uv run --project $S $S/scripts/audit.py   examples/before.xlsx
uv run --project $S $S/scripts/restyle.py examples/before.xlsx -o examples/after.xlsx --spec examples/spec.json --case
uv run --project $S $S/scripts/restyle.py examples/before.xlsx -o examples/after-mono.xlsx --spec examples/spec.json --case --theme mono
uv run --project $S $S/scripts/render.py  examples/after.xlsx
```

When the detector guesses wrong (unusual layouts, several tables on one sheet),
pass a small JSON spec with the header row, total rows, title and units. The
format is documented at the top of `restyle.py`.

## Safety

The restyle never touches your file: it writes a copy. After saving, it re-reads the
copy and compares every value and formula with the original, and checks the package
for the faults that make Excel refuse a file (a broken external link, a frozen view
with stray selections). If anything differs it says `INTEGRITY CHECK FAILED` and
exits with code 2, and the agent will not hand you that copy.

The tests rebuild, from scratch, one small workbook for each kind of real-world file
that once broke the restyle (key-row bands, stacked headers, Wingdings status
columns, check-lists of ticks, models laid out by rows, statements side by side,
17-digit numbers, rows formatted out to column XFD, black header bands, external
links with alternate paths, chart sheets in front of the worksheets, daily logs that
repeat the same block every day, bills of quantities with a cover page, KPI templates by month), and check that the damage detector catches damage:

```
uv run --project skills/boardroom-xlsx tests/make_fixtures.py
uv run --project skills/boardroom-xlsx tests/run_tests.py
```

## Limitations

- openpyxl does not preserve **charts, shapes and text boxes, pivot tables, slicers,
  sparklines, extended conditional formats or dynamic array formulas** (it turns spilling
  ranges into fixed ones). The restyle stops if it finds them, unless
  you pass `--force` (they are then missing from the copy). The agent will tell you
  and offer alternatives. Drop-down lists that point to another sheet (which
  openpyxl also drops) are written back automatically. Pictures such as logos are
  kept when Pillow is installed, and the integrity check verifies that none is lost.
- Tables are only moved to B6 when no reference can break (no cross-sheet,
  absolute or named references, no drop-down list fed from them). Otherwise the
  style is applied in place. An autofilter moves with its table.
- Text is never re-cased by default. `--case` turns ALL CAPS headers and
  section/total labels into sentence case (never data cells, nor cells that
  formulas use as keys) and logs every change; proper names may need a manual touch.
- Colours that mean something on single cells ("to review", "unassigned") are
  kept: soft ones as they are, loud ones as muted tints of the same hue, the same
  way in the cells and in their legend; `--drop-status-fills` removes them. The
  same goes for conditional formats that flag a state and for tab colours that
  group sheets. Titles stay where they are when the table cannot move.
- openpyxl does not keep cached formula results: the copy recalculates when
  Excel opens it, except in workbooks set to manual calculation (press F9).
- Designed for report-style sheets and listings (labels on the left). Excel
  tables, tables stacked one below another and statements side by side with a
  repeated header ("Notes | 2025 | 2024") are styled one by one; dashboards need
  a spec or manual work. Cover pages and forms keep their layout: only fonts and
  loud colours change. Long text that wraps keeps wrapping, at its width.

## Customise

Add your house style as a new theme in `THEMES` at the top of
`skills/boardroom-xlsx/scripts/corporate_style.py` (keep the accent dark and the
fills soft), and update `references/design-system.md` to match.

## Licence

MIT — see [LICENSE](LICENSE). Example figures are fictitious.
