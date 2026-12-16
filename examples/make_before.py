"""
Builds examples/before.xlsx: a deliberately "sloppy" cash-flow workbook with the
usual AI/template defaults (saturated bands, borders everywhere, merged title,
emojis, centred numbers, mixed formats, colour scales). All figures are fictitious.

    python examples/make_before.py
"""
import datetime as dt
import os

from openpyxl import Workbook
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

HERE = os.path.dirname(os.path.abspath(__file__))
thin = Side(style="thin", color="000000")
box = Border(left=thin, right=thin, top=thin, bottom=thin)
blue = PatternFill("solid", start_color="4472C4")
green = PatternFill("solid", start_color="C6EFCE")
orange = PatternFill("solid", start_color="FCE4D6")
yellow = PatternFill("solid", start_color="FFF2CC")
purple = PatternFill("solid", start_color="7030A0")

wb = Workbook()
ws = wb.active
ws.title = "Cash flow"
ws.sheet_properties.tabColor = "FF0000"

months = ["JAN-27", "FEB-27", "MAR-27", "APR-27", "MAY-27", "JUN-27"]
ws.merge_cells("A1:H1")
ws["A1"] = "💰 CASH FLOW FORECAST 2027 🚀"
ws["A1"].font = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
ws["A1"].fill = purple
ws["A1"].alignment = Alignment(horizontal="center")
ws.merge_cells("A2:H2")
ws["A2"] = "NORTHWIND ENERGY S.L. — FIGURES IN EUR"
ws["A2"].font = Font(name="Verdana", size=11, italic=True)
ws["A2"].alignment = Alignment(horizontal="center")

ws.append(["CONCEPT"] + months + ["TOTAL"])
for c in ws[3]:
    c.font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    c.fill = blue
    c.alignment = Alignment(horizontal="center")
    c.border = box

data = [
    ("📈 OPERATING RECEIPTS", None, green),
    ("Customer collections", [1240500, 1310200, 1185000, 1402750, 1388000, 1455300], None),
    ("VAT refunds", [85000, 0, 0, 92400, 0, 0], None),
    ("Other operating income", [12350.5, 9870.25, 15200, 11040.75, 8800, 13650], None),
    ("Total operating receipts", "SUM", green),
    ("📉 OPERATING PAYMENTS", None, orange),
    ("Suppliers", [-640200, -702300, -615800, -690400, -712900, -735100], None),
    ("Payroll", [-310000, -310000, -312500, -312500, -312500, -318000], None),
    ("Taxes and social security", [-98400, -45200, -47800, -101300, -46100, -48900], None),
    ("Rent and utilities", [-42300, -41900, -43100, -42800, -44000, -45200], None),
    ("Total operating payments", "SUM", orange),
    ("✅ NET OPERATING CASH FLOW", "NETOP", yellow),
    ("🏦 FINANCING", None, green),
    ("Loan repayments", [-125000, 0, 0, -125000, 0, 0], None),
    ("Interest", [-18200, -17900, -17600, -17300, -17000, -16700], None),
    ("Total financing", "SUM", green),
    ("NET CASH FLOW", "NET", yellow),
]
r = 4
sum_rows, starts = {}, None
fmts = ['€#,##0.00', '#,##0', 'General', '0', '€#,##0.00;[Red]-€#,##0.00', '#,##0.0']
for label, vals, fill in data:
    ws.cell(r, 1, label)
    if vals is None:
        starts = r + 1
    elif vals == "SUM":
        for j in range(6):
            col = chr(ord("B") + j)
            ws.cell(r, 2 + j, f"=SUM({col}{starts}:{col}{r - 1})")
        sum_rows[label] = r
    elif vals == "NETOP":
        for j in range(6):
            col = chr(ord("B") + j)
            ws.cell(r, 2 + j, f"={col}{sum_rows['Total operating receipts']}+{col}{sum_rows['Total operating payments']}")
        sum_rows[label] = r
    elif vals == "NET":
        for j in range(6):
            col = chr(ord("B") + j)
            ws.cell(r, 2 + j, f"={col}{sum_rows['✅ NET OPERATING CASH FLOW']}+{col}{sum_rows['Total financing']}")
    else:
        for j, v in enumerate(vals):
            ws.cell(r, 2 + j, v)
    if vals is not None:
        ws.cell(r, 8, f"=SUM(B{r}:G{r})")
    for c in range(1, 9):
        cell = ws.cell(r, c)
        cell.border = box
        cell.font = Font(name="Calibri", size=11, bold=fill is not None)
        if fill:
            cell.fill = fill
        if c > 1:
            cell.alignment = Alignment(horizontal="center")
            cell.number_format = fmts[(r + c) % len(fmts)]
    r += 1
ws.cell(r + 1, 1, "Source: treasury model v3, figures are illustrative 😉").font = Font(name="Comic Sans MS", size=9, color="FF0000")
ws.conditional_formatting.add(f"B{r-1}:G{r-1}", ColorScaleRule(start_type="min", start_color="F8696B", end_type="max", end_color="63BE7B"))
ws.conditional_formatting.add("H5:H7", DataBarRule(start_type="min", end_type="max", color="5B9BD5"))
ws.column_dimensions["A"].width = 34
for col, w in zip("BCDEFGH", [14, 22, 12, 18, 13, 25, 16]):
    ws.column_dimensions[col].width = w

# second sheet: bank balances
ws2 = wb.create_sheet("Banks")
ws2.sheet_properties.tabColor = "00B050"
ws2.append(["🏦 BANK", "ACCOUNT", "BALANCE 15/12/26", "CREDIT LIMIT", "% USED", "LAST STATEMENT"])
rows = [
    ("Banco Azul", "ES00 •••• 4417", 1825400.35, 2500000, None, dt.date(2026, 12, 14)),
    ("Caja Norte", "ES00 •••• 0932", 642150.8, 1000000, None, dt.date(2026, 12, 15)),
    ("Banco Central", "ES00 •••• 7781", -85230.1, 500000, None, dt.date(2026, 12, 12)),
    ("Unión Bank", "ES00 •••• 2206", 0, 750000, None, dt.date(2026, 12, 15)),
]
for i, row in enumerate(rows, start=2):
    ws2.append(list(row[:4]) + [f"=IF(C{i}<0,-C{i}/D{i},0)", row[5]])
ws2.append(["TOTAL", None, "=SUM(C2:C5)", "=SUM(D2:D5)", None, None])
for row in ws2.iter_rows(min_row=1, max_row=6):
    for c in row:
        c.border = box
        c.alignment = Alignment(horizontal="center")
        c.font = Font(name="Calibri", size=11, bold=c.row in (1, 6), color="FFFFFF" if c.row == 1 else "000000")
        if c.row == 1:
            c.fill = PatternFill("solid", start_color="00B050")
for i in range(2, 7):
    ws2.cell(i, 3).number_format = "General" if i % 2 else "#,##0.00 €"
    ws2.cell(i, 4).number_format = "#,##0"
    ws2.cell(i, 5).number_format = "0%"
    ws2.cell(i, 6).number_format = "d-mmm-yyyy"
for col, w in zip("ABCDEF", [16, 18, 20, 14, 9, 17]):
    ws2.column_dimensions[col].width = w

wb.save(os.path.join(HERE, "before.xlsx"))
print("examples/before.xlsx written")
