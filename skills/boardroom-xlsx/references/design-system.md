# Boardroom XLSX — design system

A calm, corporate look for spreadsheets: the kind of workbook a CFO, an auditor
or a board pack would expect. Structure comes from typography, white space and a
few fine rules. Colour is allowed, but only muted colour, and only to support
that structure (a header band, a navy accent, a soft highlight on the bottom line).

The tokens below are implemented in `scripts/corporate_style.py`. If you change a
value here, change it there too.

## 1. Principles

1. **Colour supports structure, it never replaces it.** Hierarchy comes from
   weight, size, spacing and rules; colour only reinforces it. Remove every
   colour and the table must still read correctly.
2. **Muted, never loud.** Dark, desaturated accents (navy, slate) and soft tints
   (blue-grey, sand). No bright or neon tones, no traffic-light fills.
3. **Every mark earns its place.** No borders around every cell, no zebra stripes,
   no rainbow of section fills, no icons, no emojis.
4. **Numbers are the content.** Right-aligned, one format per column, negatives in
   parentheses, zero as a dash, units stated once at the top.
5. **Accounting conventions over decoration.** A single rule above a subtotal; a
   rule above and a double rule below the grand total.
6. **Quiet canvas.** Gridlines off, a narrow margin column and row, frozen headers,
   print-ready by default.

## 2. Palette

Two themes. **Slate** is the default; **Mono** is the greyscale alternative for
users who want no colour at all (`--theme mono`, or `use_theme("mono")`).

### Slate (default) — muted corporate colour

| Token            | Hex       | Use                                                       |
|------------------|-----------|-----------------------------------------------------------|
| `ACCENT`         | `#1F3A5F` | Navy. Header text, section labels, header rule, grand-total rules |
| `INK_STRONG`     | `#1F3A5F` | Sheet title, grand-total figures                          |
| `INK`            | `#262626` | Body text and numbers                                     |
| `MUTED`          | `#6B7280` | Subtitle, units line, notes, source lines                 |
| `FAINT`          | `#A6ADB4` | Placeholders, de-emphasised helper columns                |
| `RULE`           | `#B8C2CE` | Rule above subtotals, rule left of a totals column        |
| `RULE_HAIR`      | `#E1E6EC` | Optional separators between blocks (sparingly)            |
| `HEADER_FILL`    | `#DCE4ED` | Header band (soft blue-grey)                              |
| `HIGHLIGHT_FILL` | `#EFE7D6` | Soft sand behind the grand-total row (the bottom line), or one key row |
| `INPUT_INK`      | `#2E5E8C` | *Model mode*: hard-coded inputs                           |
| `POSITIVE`       | `#4F7A5E` | Sage. *Variance columns only*: favourable                 |
| `NEGATIVE`       | `#7F4B40` | Muted brick. *Variance columns only*: unfavourable        |

Chart series, in order: `#1F3A5F` navy, `#5B7A99` steel, `#8FA9C2` mist,
`#7F9C8A` sage, `#C9B38A` sand, `#A6ADB4` grey. Highlight one series; keep the
rest in the lighter tones.

### Mono — greyscale

| Token            | Hex       | Use                                     |
|------------------|-----------|-----------------------------------------|
| `ACCENT` / `INK_STRONG` | `#262626` / `#111111` | Header text, rules / title, grand total |
| `INK`            | `#262626` | Body                                    |
| `MUTED`          | `#6B6B6B` | Subtitle, units, notes                  |
| `RULE`           | `#BFBFBF` | Subtotal rule                           |
| `HEADER_FILL`    | `#F2F2F2` | Header band (the only fill)             |

Chart series: `#262626`, `#6B6B6B`, `#A6A6A6`, `#D0D0D0`.

### Colour rules (both themes)

- **Loud colours are defects.** The audit flags any fill, text or tab colour that
  is vivid (HSV saturation > 0.45 and value > 0.55, e.g. Excel's default
  `#4472C4`, `#00B050`, `#FF0000`) or a strongly tinted pastel (value > 0.85 and
  saturation > 0.30, e.g. highlighter yellow `#FFFF00`). Dark muted tones such
  as navy `#1F3A5F` pass.
- At most **two fills** per sheet: the header band and one highlight.
- **Status marks** are the exception. When colour on single cells carries
  meaning the user relies on ("to review", "unassigned", a key column marked in
  the header, usually explained by a legend), keep it. A colour that is already
  soft stays as it is; a loud one becomes a soft tint of the same hue
  (`soft_tint()`: HSV saturation 0.24, value 0.96). Mono: distinct light greys.
  One mapping per workbook, so the legend and the cells it explains always
  match. Never on whole rows, never on totals. If the meaning is only in the
  colour, add or keep a status column or legend so it survives B/W printing.
- Negative numbers are **not** red. Parentheses carry the meaning. Sage/brick
  text is reserved for variance columns (actual vs budget), never for ordinary
  negative figures.
- No colour scales, data bars or icon sets. A conditional format that flags a state
  (a traffic light, "overdue") keeps its rule, with muted colours: fills as soft
  tints of the same hue, text as dark desaturated ink.
- Tabs: no colour, or the theme accent for a cover/summary sheet only. When tab
  colours group sheets (inputs, outputs), keep the groups in dark muted tones.
- Excel tables: no built-in table style (it paints its own band and stripes);
  the cells carry the style.

## 3. Typography

| Role            | Font  | Size | Weight / style        | Colour        |
|-----------------|-------|------|-----------------------|---------------|
| Title           | Arial | 14   | Bold                  | `INK_STRONG`  |
| Subtitle        | Arial | 10   | Regular               | `MUTED`       |
| Units line      | Arial | 9    | Regular               | `MUTED`       |
| Header          | Arial | 9    | Bold                  | `ACCENT`      |
| Body            | Arial | 9    | Regular               | `INK`         |
| Section label   | Arial | 9    | Bold                  | `ACCENT`      |
| Subtotal        | Arial | 9    | Bold                  | `INK`         |
| Grand total     | Arial | 9    | Bold                  | `INK_STRONG`  |
| Note / source   | Arial | 8    | Italic                | `MUTED`       |

- One font family per workbook. Arial is used because it renders identically on
  Windows, macOS and LibreOffice; the user can swap it for their house font.
- Sentence case for titles and headers. No ALL CAPS except accepted acronyms
  (EBITDA, VAT, IVA, EUR). Data in capitals (bank, company or account names
  exported from an ERP) is content, not style: leave it.

## 4. Canvas and layout

- Gridlines **off** on every sheet.
- Column A is a margin (width 2). Row 1 is a margin (height 8).
- Title in `B2`, subtitle in `B3`, units line in `B4` (e.g. `EUR thousands · Actuals Jan–Jun, forecast Jul–Dec`).
- Row 5 empty. Table header starts on row 6.
- Freeze panes below the header row and to the right of the label column.
- Label column: width fitted to content, 18–48. Numeric columns: 11–16, uniform
  within a block of periods.
- Row height: body default; header row tall enough for two wrapped lines when needed.
- No merged cells. To centre a heading across columns use *Center Across Selection*.
- Zoom 100 %.

## 5. Table anatomy

```
  Cash flow forecast                                  ← Title
  Northwind Energy S.L.                               ← Subtitle
  EUR · Monthly                                       ← Units line

  ┌──────────────────────────────────────────────┐
  │ Concept                Jan-27   Feb-27   Total│  ← Header: blue-grey band, bold navy text, navy rule below
  └──────────────────────────────────────────────┘
  Operating receipts                                  ← Section label: bold navy, no fill
    Customer collections  1,240    1,310    2,550     ← Body, label indented 1
    VAT refunds              85        –       85
                         ───────  ───────  ───────     ← Rule above subtotal (thin, #BFBFBF)
  Total operating receipts 1,325    1,310    2,635     ← Subtotal: bold
  ...
                         ═══════════════════════
  Closing cash balance     4,880    5,120    5,120     ← Grand total: bold navy on soft sand, thin rule above, double below

  Source: ERP general ledger, 15/12/2026.              ← Note: 8 pt italic, muted
```

- Header row: `HEADER_FILL` band, bold `ACCENT` text, thin `ACCENT` bottom border. Text
  headers left-aligned, numeric headers right-aligned (header aligns with its data).
- Section label rows: bold `ACCENT` text, no fill, no border, with extra space above (row height 22, text at the bottom) except the first. Do not insert empty rows into existing files: it can break references.
- Detail rows: labels indented one level under a section.
- Subtotal: bold, thin `RULE` top border across the numeric cells only.
- Grand total: bold `INK_STRONG`, thin `ACCENT` top border and double `ACCENT`
  bottom border across label + numeric cells; `HIGHLIGHT_FILL` behind it in Slate.
- A total column (e.g. FY) is separated by a thin `RULE` left border; its weight follows the row (bold only on total rows).

## 6. Number formats

| Kind        | Format code                       | Example         |
|-------------|-----------------------------------|-----------------|
| Amount      | `#,##0;(#,##0);"–"`               | 1,240 · (85) · – |
| Amount 2dp  | `#,##0.00;(#,##0.00);"–"`         | 1,240.50        |
| Amount 3dp  | `#,##0.000;(#,##0.000);"–"`       | 29.727 · (0.237) |
| Thousands   | `#,##0,;(#,##0,);"–"`             | 1,240 (from 1,240,000) |
| Percent     | `0.0%;(0.0%);"–"`                 | 12.5 % · (3.0 %) |
| Multiple    | `0.0"x";(0.0"x");"–"`             | 2.4x            |
| Date        | `dd/mm/yyyy`                      | 15/12/2026      |
| Month       | `mmm-yy`                          | Dec-26          |
| Integer     | `0;-0;"–"`                        | 65088 · 11 · –  |
| Quantity    | `#,##0;(#,##0);"–"`               | 1,500 · 4 · –   |
| Rate        | `#,##0.0000`                      | 1.0850          |

- Integers are identifiers, periods and counts (document numbers, `Periodo`,
  `Nº líneas`): no thousands separator, no decimals. Quantities (`Cantidad`, `Qty`,
  `Units`) holding only whole numbers show no decimals. Rates are exchange rates
  and coefficients. Each column gets one kind, judged by what it holds; a text
  column stays left-aligned wherever it sits.
- Excel localises separators automatically (a Spanish Excel shows `1.240`).
- One format per column. Never mix 0 and 2 decimals in the same block.
- Decimals are chosen per table (whole units for large amounts) with two
  exceptions taken from the column's own format: a column quoted to 3+ decimals
  keeps them (energy prices, spreads: rounding would hide 0.004), and a column
  formatted without decimals gets none added (volumes, days).
- State the unit once in the units line instead of repeating `€` in every cell.

## 7. Print setup

- Orientation: landscape when the table has more than 8 columns, otherwise portrait.
- Fit to 1 page wide, as many pages tall as needed.
- Print titles: header row repeats on each page.
- Margins: 0.5" left/right, 0.6" top/bottom. Centred horizontally.
- Footer: left `&A` (sheet name), right `Page &P of &N`. No header.

## 8. Model mode (optional)

For financial models where inputs must be distinguished from formulas:
- Hard-coded inputs: font colour `INPUT_INK`. Formulas stay `INK`.
- Links to other sheets: no special colour (avoid the green/blue/black rainbow).
- An `Inputs` sheet comes first; outputs never contain hard-coded numbers.
