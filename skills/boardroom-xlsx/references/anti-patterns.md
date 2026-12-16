# Spreadsheet slop — what to look for and how to fix it

"Slop" is the default look of a spreadsheet generated without design judgement:
loud, decorated, inconsistent. Colour itself is not slop; loud or meaningless
colour is. `scripts/audit.py` detects most of these
automatically; the rest need a human (or Claude) eye.

| # | Pattern | Why it hurts | Fix |
|---|---------|--------------|-----|
| 1 | **Loud header bands** (bright blue/green/orange/purple with white text), including Excel tables left in a built-in Medium/Dark style (`table_style`) | Shouts louder than the numbers; looks templated | Soft `HEADER_FILL` band, bold navy text, thin rule below; table style cleared |
| 2 | **Borders on every cell** (the "all borders" button) | Turns the table into a cage; hides real structure | Remove all; keep header rule, subtotal rule, grand-total double rule |
| 3 | **Gridlines on** | Visual noise behind every value | Turn off on every sheet |
| 4 | **Rainbow fills** (each section a different colour, zebra stripes, traffic-light cells) | Colour without meaning; prints badly | Two fills at most: header band + one highlight (the bottom line). Status marks (muted tint on single cells of one or two columns, with meaning) do not count |
| 5 | **Merged cells** in titles and headers | Breaks sorting, filtering, copy-paste and formulas | Unmerge; use Center Across Selection |
| 6 | **Centred numbers** | Digits don't line up; hard to compare | Right-align all numbers and their headers |
| 7 | **Mixed number formats** in a column (0 and 2 decimals, € in some cells) | Looks careless; misleads | One format per column; unit stated once |
| 8 | **Negatives as -1,234 or in red** | Red is alarmist and fails in B/W print | Parentheses: (1,234) |
| 9 | **Zeros shown as 0 or 0.00** | Clutters the table | Dash: – |
| 10 | **General format on decimals** (1234.5678) | Spurious precision | Apply the amount format |
| 11 | **Emojis and icons** in labels (📈 ✅ 💰) | Unprofessional; break in some fonts/printers | Remove (arrows such as ↔ → and shapes such as ▲ are typography and stay) |
| 12 | **Too many fonts / sizes** | No hierarchy, just noise | One family; sizes 14 / 10 / 9 / 8 |
| 13 | **ALL CAPS headers and titles** (title block, header row, bold labels; data in capitals is content) | Harder to read; feels shouty | Sentence case (keep acronyms), with `--case` |
| 14 | **No title, no units** | Reader must guess what and in what currency | Title, subtitle, units line in B2:B4 |
| 15 | **Data starting in A1** | Cramped; nothing to anchor the eye | Margin column A and row 1 |
| 16 | **No frozen panes** on long/wide tables | Lose headers when scrolling | Freeze below header, right of labels |
| 17 | **Colour scales / data bars / icon sets** everywhere, or rules in loud colours | Decorative; distracts from the figures | Remove scales, bars and icons; rules that flag a state (a traffic light) stay, with muted colours |
| 18 | **Hard-coded totals** | Silent errors when inputs change | Replace with SUM/subtotal formulas |
| 19 | **Loud sheet tabs** (red, green, yellow…) | Rainbow strip at the bottom | No tab colour; when colours group sheets, dark muted tones of the same hues |
| 20 | **Columns of wildly different widths** | Ragged, unplanned look | Fit labels; uniform width across period columns |
| 21 | **Bold everywhere** | Nothing stands out | Bold only headers, sections, totals |
| 22 | **Shadows, 3D effects, WordArt titles** | Dated; distracts | Plain text title |

## Severity used by the audit

- **High** — patterns 1, 2, 4, 5, 7, 11, 18 (these immediately read as "AI-made" or careless).
- **Medium** — 3, 6, 8, 10, 12, 13, 14, 17, 21.
- **Low** — 9, 15, 16, 19, 20.

Score starts at 100: −12 per high, −6 per medium, −2 per low finding (per sheet,
capped at 0). 85+ is presentable; below 60 needs a full restyle.
