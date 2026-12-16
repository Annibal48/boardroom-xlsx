"""
Builds tests/fixtures/*.xlsx: one small workbook per kind of real-world file that once
broke restyle.py. All names and figures are fictitious.

    python tests/make_fixtures.py

Each fixture reproduces the layout that caused the fault, not the original data:

    key_bands        months across; a yellow row of typed inputs; EBITDA under a loud band
    stacked_headers  quarters / Forecast / year / months above the table
    symbols          a Wingdings status column (J/K/L faces) and "done" tasks in green
    checklist        a two-row header over a grid of X marks, grey section bands, gaps;
                     the original view freezes rows and columns
    by_rows          one unit per row (hours, %, MW, EUR/MWh), months across
    statements       assets | liabilities | P&L side by side, a multi-line title block
    precision        a typed total that needs 17 significant digits
    xfd_rows         rows formatted out to column XFD
    dark_fills       a black header band with white text
    external_link    an external link stored with three alternate paths
    chart_sheet      a chart sheet in front of the worksheets (sheet-local names)
    daily_log        the same block every day: date, header, positions, total; a wider
                     side-by-side simulation at the end; empty-string cells
    bill_of_quantities  a cover page (merged frame, big title); chapters carrying the
                     SUBTOTAL of their items; a TOTAL line above the header; long wrapped
                     descriptions; optional items in a theme grey
    kpi_by_month     one wide table, Actual | Budget | Comments for every month; the whole
                     table on a pale background in two near-identical shades; a helper
                     value in white; the month to report typed in a theme orange
    logo             a picture (a company logo) above a small table; needs Pillow
"""
import os
import re
import zipfile

from openpyxl import Workbook
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.styles.colors import Color

HERE = os.path.dirname(os.path.abspath(__file__))
# openpyxl writes numbers with 16 significant digits; restyle.py patches that, and the
# fixtures need the same patch, or 21889612.099999998 would already be saved as .1
import sys  # noqa: E402
sys.path.insert(0, os.path.join(os.path.dirname(HERE), "skills", "boardroom-xlsx", "scripts"))
import restyle  # noqa: E402,F401
OUT = os.path.join(HERE, "fixtures")
MONTHS = ["January", "February", "March", "April", "May", "June",
          "July", "August", "September", "October", "November", "December"]
thin = Side(style="thin", color="000000")
box = Border(left=thin, right=thin, top=thin, bottom=thin)


def fill(hex6):
    return PatternFill("solid", start_color=hex6, end_color=hex6)


def save(wb, name):
    path = os.path.join(OUT, f"{name}.xlsx")
    wb.save(path)
    return path


def key_bands():
    wb = Workbook()
    ws = wb.active
    ws.title = "Budget"
    ws["B2"] = "Plant budget 2027"
    for i, m in enumerate(MONTHS):
        ws.cell(4, 4 + i, m)
    ws["P4"] = "Total"
    rows = [("Energy sold", "MWh"), ("Price", "EUR/MWh"), ("Revenue", "EUR"),
            ("Biomass cost", "EUR"), ("Other costs", "EUR"), ("EBITDA", "EUR"), ("Taxes", "EUR"),
            ("Net profit", "EUR")]
    for k, (label, unit) in enumerate(rows):
        r = 5 + k
        ws.cell(r, 2, label)
        ws.cell(r, 3, unit)
        for i in range(12):
            c = 4 + i
            col = ws.cell(4, c).column_letter
            if label == "Energy sold":
                v = 5000 + 37 * i
            elif label == "Price":
                v = 112.5 + i          # typed inputs, highlighted yellow
            elif label == "Revenue":
                v = f"={col}5*{col}6"
            elif label == "Biomass cost":
                v = 210000 + 1000 * i
            elif label == "Other costs":
                v = 45000
            elif label == "EBITDA":
                v = f"={col}7-{col}8-{col}9"
            elif label == "Taxes":
                v = f"={col}10*0.25"
            else:
                v = f"={col}10-{col}11"
            ws.cell(r, c, v)
        ws.cell(r, 16, f"=SUM(D{r}:O{r})")
        for c in range(2, 17):
            ws.cell(r, c).border = box
    for c in range(4, 16):
        ws.cell(6, c).fill = fill("FFFF00")                    # input row
    for r in (10, 12):                                         # key result rows
        for c in range(2, 17):
            ws.cell(r, c).fill = fill("003CB4")
            ws.cell(r, c).font = Font(color="FFFFFF", bold=True)
    return save(wb, "key_bands")


def stacked_headers():
    wb = Workbook()
    ws = wb.active
    ws.title = "Conso"
    for i in range(12):
        ws.cell(4, 5 + i, f"Q{i // 3 + 1}")
        ws.cell(5, 5 + i, "Forecast")
        ws.cell(7, 5 + i, MONTHS[i])
    ws["E6"] = 2027
    ws.merge_cells("E6:P6")
    ws["E6"].fill = fill("003CB4")
    ws["B9"], ws["C9"] = "INGRESOS", "REVENUES"
    for k, label in enumerate(["Rinv revenue", "Ro revenue", "Pool revenue"]):
        r = 10 + k
        ws.cell(r, 2, label)
        ws.cell(r, 4, "EUR")
        for i in range(12):
            ws.cell(r, 5 + i, 100000 + 1000 * k + 10 * i)
    ws["B14"], ws["D14"] = "Total revenue", "EUR"
    for i in range(12):
        col = ws.cell(4, 5 + i).column_letter
        ws.cell(14, 5 + i, f"=SUM({col}10:{col}12)")
    return save(wb, "stacked_headers")


def symbols():
    wb = Workbook()
    ws = wb.active
    ws.title = "Plan"
    for c, h in enumerate(["No", "Task", "Owner", "Start", "Status"], start=1):
        ws.cell(3, c, h).fill = fill("4472C4")
    import datetime as dt
    for k in range(20):
        r = 4 + k
        done = k % 3 != 0
        ws.cell(r, 1, k + 1)
        ws.cell(r, 2, f"Task {k + 1}").font = Font(color="00B050" if done else "000000")
        ws.cell(r, 3, "ENG")
        ws.cell(r, 4, dt.datetime(2026, 1, 5) + dt.timedelta(days=7 * k))
        ws.cell(r, 5, "J" if done else "L").font = Font(name="Wingdings", size=14)
    return save(wb, "symbols")


def checklist():
    wb = Workbook()
    ws = wb.active
    ws.title = "Checklist"
    ws["D3"] = "Weekly check-list"
    ws["B8"], ws["E8"], ws["F8"], ws["G8"] = "CONTROL", "FREQUENCY", "OWNER", "WEEK"
    for w in range(20):
        ws.cell(9, 7 + w, f"W{w + 1}")
    grey = PatternFill("solid", fgColor=Color(theme=0, tint=-0.15))
    r = 10
    for s, section in enumerate(["DATA ANALYSIS", "PERFORMANCE", "SAFETY"]):
        ws.cell(r, 2, section)
        for c in range(2, 27):
            ws.cell(r, c).fill = grey
        r += 1
        for k in range(3):
            ws.cell(r, 3, f"Control {s + 1}.{k + 1}")
            ws.cell(r, 5, "Weekly")
            ws.cell(r, 6, "O&M")
            for w in range(20):
                if (w + k) % 2 == 0:
                    ws.cell(r, 7 + w, "X")
            r += 1
        r += 1                       # an empty row between sections
    ws.freeze_panes = "H12"          # original view: rows and columns frozen
    ws.sheet_view.selection[0].activeCell = "H40"
    return save(wb, "checklist")


def by_rows():
    wb = Workbook()
    ws = wb.active
    ws.title = "Plant"
    ws["A1"], ws["B1"] = "PLANT", "Example plant"
    for i, m in enumerate(MONTHS):
        ws.cell(4, 5 + i, m)
    spec = [("Hours", "h", 744, "#,##0"), ("Availability", "%", 0.8525, "0.00%"),
            ("Capacity", "MW", 9.5504, "#,##0.00"), ("Price", "EUR/MWh", 168.7, "#,##0.000"),
            ("Energy", "MWh", 6812.4, "#,##0"), ("Heat rate", "kcal/kg", 3499.9985, "#,##0.0")]
    for k, (label, unit, v, fmt) in enumerate(spec):
        r = 5 + k
        ws.cell(r, 2, label)
        ws.cell(r, 4, unit)
        for i in range(12):
            c = ws.cell(r, 5 + i, v)
            c.number_format = fmt
    return save(wb, "by_rows")


def statements():
    wb = Workbook()
    ws = wb.active
    ws.title = "Statements"
    ws["A1"], ws["K1"] = "EXAMPLE ENERGY, S.L.", "EXAMPLE ENERGY, S.L."
    ws["A2"], ws["K2"] = "BALANCE SHEET AT 31 DECEMBER 2025", "BALANCE SHEET AT 31 DECEMBER 2025"
    ws["A3"] = "(Expressed in euros)"
    ws["A5"] = "The notes form part of these statements."
    blocks = [(1, "ASSETS", ["Non-current assets", "Property, plant", "Current assets", "Cash", "TOTAL ASSETS"]),
              (6, "EQUITY AND LIABILITIES", ["Equity", "Share capital", "Liabilities", "Suppliers", "TOTAL"]),
              (11, "PROFIT AND LOSS", ["Revenue", "Supplies", "Staff", "Depreciation", "PROFIT"])]
    for c0, title, labels in blocks:
        ws.cell(7, c0, title)
        ws.cell(7, c0 + 2, "Notes")
        ws.cell(7, c0 + 3, 2025)
        ws.cell(7, c0 + 4, 2024)
        for k, lab in enumerate(labels):
            ws.cell(8 + k, c0, lab)
            ws.cell(8 + k, c0 + 2, f"{k + 4}")
            ws.cell(8 + k, c0 + 3, 1000000 + 12345.67 * k)
            ws.cell(8 + k, c0 + 4, "-" if k == 2 else 950000 + 1111.11 * k)
    return save(wb, "statements")


def precision():
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws["B2"] = "Executive summary"
    ws["B4"], ws["C4"] = "Company", "Equity"
    ws["B5"], ws["C5"] = "Company A", 21889612.099999998
    ws["B6"], ws["C6"] = "Company B", 0.1 + 0.2
    ws["B7"], ws["C7"] = "Total", "=SUM(C5:C6)"
    return save(wb, "precision")


def xfd_rows():
    wb = Workbook()
    ws = wb.active
    ws.title = "Wide"
    for i, m in enumerate(MONTHS):
        ws.cell(4, 3 + i, m)
    for k in range(30):
        ws.cell(5 + k, 2, f"Line {k + 1}")
        for i in range(12):
            ws.cell(5 + k, 3 + i, 1000 * k + i)
    band = fill("003CB4")
    for r in (4, 20):                 # whole rows formatted out to XFD
        for c in range(1, 16385):
            ws.cell(r, c).fill = band
    return save(wb, "xfd_rows")


def dark_fills():
    wb = Workbook()
    ws = wb.active
    ws.title = "Dark"
    for c, h in enumerate(["Concept", "Notes", "2025", "2024"], start=2):
        cell = ws.cell(3, c, h)
        cell.fill = fill("000000")
        cell.font = Font(color="FFFFFF", bold=True)
    for k in range(8):
        ws.cell(4 + k, 2, f"Item {k + 1}")
        ws.cell(4 + k, 4, 1000 * (k + 1))
        ws.cell(4 + k, 5, 900 * (k + 1))
    ws.cell(6, 2).fill = fill("000000")     # a lone black cell: decoration, not a status
    return save(wb, "dark_fills")


def external_link():
    """A formula pointing at another book, with three alternate paths in the link's
    relationships (as Excel writes them). openpyxl keeps the first one only."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Linked"
    ws["B2"] = "Linked figures"
    ws["B4"], ws["C4"] = "Concept", "Value"
    ws["B5"], ws["C5"] = "From the other book", "=[1]Data!B6"
    ws["B6"], ws["C6"] = "Local", 100
    tmp = os.path.join(OUT, "_external_link_tmp.xlsx")
    wb.save(tmp)
    path = os.path.join(OUT, "external_link.xlsx")
    zin = zipfile.ZipFile(tmp)
    zout = zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED)
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == "xl/workbook.xml":
            s = data.decode("utf-8")
            s = s.replace("</sheets>", '</sheets><externalReferences><externalReference r:id="rId99"/>'
                                       "</externalReferences>")
            if 'xmlns:r=' not in re.search(r"<workbook\b[^>]*>", s).group(0):
                s = s.replace("<workbook ", '<workbook xmlns:r="http://schemas.openxmlformats.org/'
                                            'officeDocument/2006/relationships" ', 1)
            data = s.encode("utf-8")
        elif item.filename == "xl/_rels/workbook.xml.rels":
            s = data.decode("utf-8").replace(
                "</Relationships>",
                '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                'relationships/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>')
            data = s.encode("utf-8")
        elif item.filename == "[Content_Types].xml":
            s = data.decode("utf-8").replace(
                "</Types>",
                '<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/'
                'vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>')
            data = s.encode("utf-8")
        zout.writestr(item, data)
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    zout.writestr("xl/externalLinks/externalLink1.xml",
                  f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                  f'<externalLink xmlns="{ns}"><externalBook xmlns:r="{rns}" r:id="rId1">'
                  f'<sheetNames><sheetName val="Data"/></sheetNames>'
                  f'<sheetDataSet><sheetData sheetId="0"><row r="6"><cell r="B6"><v>42</v></cell></row>'
                  f'</sheetData></sheetDataSet></externalBook></externalLink>')
    typ = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath"
    zout.writestr("xl/externalLinks/_rels/externalLink1.xml.rels",
                  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                  f'<Relationship Id="rId3" Type="{typ}" Target="../../Other/Source%20book.xlsx" TargetMode="External"/>'
                  f'<Relationship Id="rId2" Type="{typ}" Target="file:///C:\\Other\\Source%20book.xlsx" TargetMode="External"/>'
                  f'<Relationship Id="rId1" Type="{typ}" Target="/Other/Source%20book.xlsx" TargetMode="External"/>'
                  '</Relationships>')
    zout.close()
    zin.close()
    os.remove(tmp)
    return path


def chart_sheet():
    from openpyxl.chart import BarChart, Reference
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws["B2"] = "Margin by month"
    ws["B4"], ws["C4"] = "Month", "Margin"
    for i, m in enumerate(MONTHS[:6]):
        ws.cell(5 + i, 2, m)
        ws.cell(5 + i, 3, 1000 + 150 * i)
    ws.auto_filter.ref = "B4:C10"
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=3, min_row=4, max_row=10), titles_from_data=True)
    cs_ = wb.create_chartsheet("Chart", 0)        # in front of the worksheets
    cs_.add_chart(chart)
    other = wb.create_sheet("Notes")
    other["B2"], other["B4"], other["C4"] = "Notes", "Item", "Amount"
    other["B5"], other["C5"] = "Fee", 10.5
    other["B6"], other["C6"] = "Tax", 2.25
    return save(wb, "chart_sheet")


def daily_log():
    import datetime as dt
    wb = Workbook()
    ws = wb.active
    ws.title = "Log"
    head = ["Product", "Price D-1", "Price D", "Volume", "Days", "Total", "Power"]
    grey = fill("F5F5F5")
    r = 2
    for day in range(25):
        ws.cell(r, 1, dt.datetime(2026, 1, 2) + dt.timedelta(days=day))
        for c, h in enumerate(head, start=1):
            ws.cell(r + 1, c, h)
        first = r + 2
        for k, prod in enumerate(["GES Feb-26", "GES Q2-26", "FTB Q3-26"]):
            rr = first + k
            ws.cell(rr, 1, prod).fill = grey
            ws.cell(rr, 2, 27.5 + day * 0.1 + k)
            ws.cell(rr, 3, 27.9 + day * 0.1 + k)
            ws.cell(rr, 4, 964 - 100 * k)
            ws.cell(rr, 5, 28 + 30 * k)
            ws.cell(rr, 6, f"=(B{rr}-C{rr})*D{rr}*E{rr}")
        ws.cell(first + 3, 1, "")                    # an empty string: openpyxl drops it
        ws.cell(first + 4, 1, "Total M2M")
        ws.cell(first + 4, 6, f"=SUM(F{first}:F{first + 2})")
        r = first + 6
    ws.cell(r, 1, "M2M simulation")
    ws.cell(r, 8, "M2M simulation")
    for c, h in enumerate(head[:6], start=1):
        ws.cell(r + 1, c, h)
        ws.cell(r + 1, c + 7, h)
    for k in range(4):
        rr = r + 2 + k
        ws.cell(rr, 1, f"GES Apr-26 #{k + 1}")
        ws.cell(rr, 2, 49.7 + k)
        ws.cell(rr, 3, 60)
        ws.cell(rr, 4, 300)
        ws.cell(rr, 5, 30)
        ws.cell(rr, 6, f"=(B{rr}-C{rr})*D{rr}*E{rr}")
        ws.cell(rr, 8, f"=A{rr}")
        ws.cell(rr, 9, f"=B{rr}-10")
    return save(wb, "daily_log")


def bill_of_quantities():
    from openpyxl.styles import Alignment
    wb = Workbook()
    cover = wb.active
    cover.title = "Cover"
    frame = Border(left=Side(style="medium"), right=Side(style="medium"),
                   top=Side(style="medium"), bottom=Side(style="medium"))
    for rng in ["B2:M14", "B15:C15", "D15:F15", "G15:I15", "J15:M15", "B16:C16", "D16:F16",
                "G16:I16", "J16:M16", "B18:M18", "B19:M19", "B21:E22", "F21:K22", "L21:M21"]:
        cover.merge_cells(rng)
    cover["B15"], cover["D15"], cover["G15"], cover["J15"] = "A", "08/12/2024", "ABC", "FIRST ISSUE"
    cover["B16"], cover["D16"], cover["G16"], cover["J16"] = "REV", "DATE", "PREPARED", "DESCRIPTION"
    cover["B18"] = "BATTERY STORAGE HYBRID PLANT"
    cover["B18"].font = Font(size=17, bold=True)
    cover["B18"].alignment = Alignment(horizontal="center")
    cover["B19"] = "EXAMPLE TOWN"
    cover["F21"] = "BILL OF QUANTITIES"
    cover["F21"].font = Font(size=16, bold=True)
    cover["B21"] = "REV\nA"
    cover["B21"].alignment = Alignment(wrap_text=True, horizontal="center")
    cover["L21"], cover["M22"] = "PAGE:", 0
    for r in range(2, 23):
        for c in range(2, 14):
            cover.cell(r, c).border = frame
    ws = wb.create_sheet("BoQ")
    grey = PatternFill("solid", fgColor=Color(theme=0, tint=-0.1499984740745262))
    chap = PatternFill("solid", fgColor=Color(theme=4, tint=0.7999816888943144))
    ws["F1"], ws["G1"] = "Phase II", "Yes"
    ws["A2"], ws["F2"], ws["G2"] = "Bill of quantities", "TOTAL", "=SUBTOTAL(9,G4:G50)"
    for c in (1, 6, 7):
        ws.cell(2, c).fill = PatternFill("solid", fgColor=Color(theme=3, tint=0.5))
    for c, h in zip("DEFG", ["Unit", "Quantity", "Unit price", "Amount"]):
        ws[f"{c}3"] = h
    long = ("Supply and installation of the item described, including transport, assembly, "
            "testing and commissioning, all according to the project specification and the "
            "applicable standards, with every auxiliary element needed for a complete job.")
    r = 4
    for ch in range(3):
        first = r
        ws.cell(r, 1, ch)
        ws.cell(r, 2, f"Chapter {ch}")
        for c in range(1, 8):
            ws.cell(r, c).fill = chap
            ws.cell(r, c).font = Font(bold=True)
        r += 1
        for k in range(6):
            optional = k == 2
            ws.cell(r, 1, f"{ch}.{k + 1}")
            ws.cell(r, 3, f"Item {ch}.{k + 1}").font = Font(bold=True)
            ws.cell(r + 1, 3, long).alignment = Alignment(wrap_text=True)
            ws.cell(r + 1, 4, "ud")
            ws.cell(r + 1, 5, '=2*IF(G$1="Yes",1,0)' if optional else 1)
            ws.cell(r + 1, 6, 1000.0 * (k + 1))
            ws.cell(r + 1, 7, f"=F{r + 1}*E{r + 1}")
            if optional:
                for rr in (r, r + 1):
                    for c in range(1, 8):
                        ws.cell(rr, c).fill = grey
            r += 2
        ws.cell(first, 7, f"=SUBTOTAL(9,G{first + 1}:G{r - 1})")
        r += 1
    ws.column_dimensions["C"].width = 60
    return save(wb, "bill_of_quantities")


def kpi_by_month():
    from openpyxl.styles import Alignment
    wb = Workbook()
    ws = wb.active
    ws.title = "KPIs"
    ws["A1"], ws["A2"], ws["A3"] = "Group", "Example Plant", "> Back to contents"
    ws["B3"] = -1
    ws["B3"].font = Font(color="FFFFFF")
    ws["A5"], ws["B5"] = "MONTH TO REPORT", 3
    for c in ("A5", "B5"):
        ws[c].fill = PatternFill("solid", fgColor=Color(theme=5, tint=0.3999755851924192))
    head = ["Indicator", "Current Actual", "Current Budget", "Current Comments", None]
    for m in ("Jan", "Feb", "Mar"):
        head += ["Actual", "Budget", "Comments"]
    for c, h in enumerate(head, 1):
        if h:
            ws.cell(8, c, h)
            ws.cell(8, c).fill = fill("0055C8")
            ws.cell(8, c).font = Font(color="FFFFFF", bold=True)
    ws.cell(7, 6, "Jan")
    ws.cell(7, 9, "Feb")
    ws.cell(7, 12, "Mar")
    long = "The operator reported a minor event during maintenance; no lost time and no penalty is expected."
    r = 9
    for site in ("North", "South", "East"):
        ws.cell(r, 1, site).font = Font(bold=True)
        r += 1
        for k, (name, base) in enumerate([("Availability", 0.95), ("Efficiency", 0.35),
                                          ("Revenues", 1500000), ("Opex", 1800000), ("EBITDA", -300000)]):
            ws.cell(r, 1, f"{name} {site}")
            for m in range(3):
                a, b = 6 + 3 * m, 7 + 3 * m
                ws.cell(r, a, base * (1 + 0.01 * m) + (0.5 if base > 1 else 0))
                ws.cell(r, b, base)
                fmt = "0.00%" if base < 1 else ("#,##0.00" if m == 1 else "#,##0")
                ws.cell(r, a).number_format = ws.cell(r, b).number_format = fmt
                if k == 0 and site == "North":
                    ws.cell(r, b + 1, long).alignment = Alignment(wrap_text=True)
            ws.cell(r, 2, f"=CHOOSE($B$5,F{r},I{r},L{r})")
            ws.cell(r, 3, f"=CHOOSE($B$5,G{r},J{r},M{r})")
            ws.cell(r, 4, f"=CHOOSE($B$5,H{r},K{r},N{r})")
            ws.cell(r, 4).alignment = Alignment(wrap_text=True)
            r += 1
    for row in range(9, r):
        for c in range(1, 15):
            ws.cell(row, c).fill = fill("E7E9F5" if c in (9, 10, 11) else "E7E9F6")
    for c in "HKN":
        ws.column_dimensions[c].width = 40
    return save(wb, "kpi_by_month")


def logo():
    import io
    from openpyxl.drawing.image import Image
    from PIL import Image as PILImage
    wb = Workbook()
    ws = wb.active
    ws.title = "Report"
    buf = io.BytesIO()
    PILImage.new("RGB", (120, 40), (31, 58, 95)).save(buf, format="PNG")
    buf.seek(0)
    ws.add_image(Image(buf), "F1")
    ws["A1"] = "Monthly report"
    ws["A3"], ws["B3"] = "Item", "Amount"
    for r, (k, v) in enumerate([("Sales", 1200.5), ("Costs", -800.25), ("Margin", "=B4+B5")], 4):
        ws.cell(r, 1, k)
        ws.cell(r, 2, v)
    return save(wb, "logo")


BUILDERS = [key_bands, stacked_headers, symbols, checklist, by_rows, statements, precision,
            xfd_rows, dark_fills, external_link, chart_sheet, daily_log,
            bill_of_quantities, kpi_by_month, logo]

if __name__ == "__main__":
    os.makedirs(OUT, exist_ok=True)
    for old in os.listdir(OUT):       # files only: synced folders may refuse rmdir
        if old.endswith(".xlsx"):
            os.remove(os.path.join(OUT, old))
    for build in BUILDERS:
        print("built", os.path.relpath(build(), HERE))
