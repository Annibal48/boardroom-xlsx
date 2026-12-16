"""
Regression tests: restyles every fixture (tests/make_fixtures.py), checks what each one is
there to protect, and checks that the integrity check catches damaged copies.

    python tests/make_fixtures.py
    python tests/run_tests.py

Exit code 0 when every test passes. Needs openpyxl only (no Excel, no LibreOffice).
"""
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
SCRIPTS = os.path.join(ROOT, "skills", "boardroom-xlsx", "scripts")
FIX = os.path.join(HERE, "fixtures")
sys.path.insert(0, SCRIPTS)

import restyle  # noqa: E402

TMP = tempfile.mkdtemp(prefix="boardroom_tests_")
results = []


def run(name, *extra):
    src = os.path.join(FIX, f"{name}.xlsx")
    out = os.path.join(TMP, f"{name}_out.xlsx")
    t0 = time.time()
    p = subprocess.run([sys.executable, os.path.join(SCRIPTS, "restyle.py"), src, "-o", out, *extra],
                       capture_output=True, text=True, encoding="utf-8", env={**os.environ, "PYTHONIOENCODING": "utf-8"})
    secs = time.time() - t0
    if p.returncode != 0 or "Integrity check passed" not in p.stdout:
        raise AssertionError(f"restyle failed (exit {p.returncode}):\n{p.stdout[-1500:]}\n{p.stderr[-1500:]}")
    return src, out, p.stdout, secs


def fill_of(cell):
    return cell.fill.fgColor.rgb[-6:] if cell.fill.fill_type == "solid" and cell.fill.fgColor.type == "rgb" else None


def find(ws, value):
    """The output cell holding `value` (tables may have moved to B6)."""
    for c in ws._cells.values():
        if c.value == value:
            return c
    raise AssertionError(f"{value!r} not found")


def test(fn):
    try:
        fn()
        results.append((fn.__name__, None))
    except Exception as e:  # noqa: BLE001
        results.append((fn.__name__, e))
    return fn


@test
def key_bands():
    _, out, log, _ = run("key_bands")
    ws = load_workbook(out)["Budget"]
    row = {ws.cell(r, 2).value: r for r in range(1, ws.max_row + 1) if ws.cell(r, 2).value}
    price, ebitda = row["Price"], row["EBITDA"]
    assert fill_of(ws.cell(price, 5)) not in (None, "FFFF00"), "yellow input row should stay as a soft tint"
    e = ws.cell(ebitda, 5)
    assert e.font.b and e.border.top is not None and e.border.top.style == "thin", "EBITDA should be a subtotal"
    assert fill_of(ws.cell(ebitda, 5)) is None, "a key-row band is structure, not a status mark"


@test
def stacked_headers():
    _, out, log, _ = run("stacked_headers")
    ws = load_workbook(out)["Conso"]
    jan, q1 = find(ws, "January"), find(ws, "Q1")
    assert f"header row {jan.row}" in log, "the months row is the header"
    assert fill_of(jan) == restyle.cs.HEADER_FILL[-6:], "months row gets the header band"
    assert fill_of(find(ws, 2027)) is None, "a year in a merged band is not a mark"
    assert "further table" not in log, "INGRESOS | REVENUES is a section label, not a table header"


@test
def symbols():
    _, out, log, _ = run("symbols")
    ws = load_workbook(out)["Plan"]
    col = find(ws, "Status").column
    faces = [c.font.name for c in ws._cells.values() if c.column == col and c.value in ("J", "L")]
    assert len(faces) == 20 and all(f == "Wingdings" for f in faces), f"symbol font lost: {set(faces)}"
    done, todo = find(ws, "Task 2").font.color.rgb[-6:], find(ws, "Task 1").font.color.rgb[-6:]
    assert done not in ("00B050", todo), "'done' text keeps a muted colour of its own"


@test
def checklist():
    _, out, log, _ = run("checklist")
    assert "3 section(s)" in log, log
    ws = load_workbook(out)["Checklist"]
    band = restyle.cs.HEADER_FILL[-6:]
    top, w1 = find(ws, "CONTROL"), find(ws, "W1")
    assert fill_of(top) == band and fill_of(w1) == band, "two-row header banded on both rows"
    # frozen under the header (columns too, as the original had both: the view must stay valid,
    # which the integrity check verifies)
    assert ws.freeze_panes and ws.freeze_panes.endswith(str(w1.row + 1)), f"got {ws.freeze_panes}"


@test
def by_rows():
    _, out, _, _ = run("by_rows")
    ws = load_workbook(out)["Plant"]
    jan = find(ws, "January")
    fmts = {ws.cell(r, jan.column - 3).value: ws.cell(r, jan.column).number_format.split(";")[0]
            for r in range(jan.row + 1, jan.row + 7)}
    assert fmts["Price"] == "#,##0.000", fmts
    assert fmts["Availability"] == "0.00%", fmts
    assert fmts["Capacity"] == "#,##0.00", fmts
    assert fmts["Heat rate"] == "#,##0.0", fmts


@test
def statements():
    _, out, log, _ = run("statements")
    assert log.count("further table") >= 2 or "left in place" in log, log
    ws = load_workbook(out)["Statements"]
    band = restyle.cs.HEADER_FILL[-6:]
    notes = [c for c in ws._cells.values() if c.value == "Notes"]
    assert len(notes) == 3 and all(fill_of(c) == band for c in notes), "each statement has its header"
    find(ws, "The notes form part of these statements.")   # title-block cells are kept


@test
def precision():
    _, out, _, _ = run("precision")
    xml = zipfile.ZipFile(out).read("xl/worksheets/sheet1.xml").decode()
    assert "21889612.099999998" in xml and "0.30000000000000004" in xml, "17 significant digits kept"


@test
def xfd_rows():
    _, out, _, secs = run("xfd_rows")
    assert secs < 60, f"too slow: {secs:.0f} s"


@test
def dark_fills():
    _, out, _, _ = run("dark_fills")
    ws = load_workbook(out)["Dark"]
    assert not any(fill_of(c) == "000000" for c in ws._cells.values()), "black fills are decoration"


@test
def external_link():
    _, out, _, _ = run("external_link")
    z = zipfile.ZipFile(out)
    book = z.read("xl/externalLinks/externalLink1.xml").decode()
    rels = z.read("xl/externalLinks/_rels/externalLink1.xml.rels").decode()
    rid = re.search(r'r:id="([^"]+)"', book).group(1)
    assert rid == "rId1" and 'Id="rId1"' in rels and "/Other/Source%20book.xlsx" in rels, (book[-200:], rels)


@test
def chart_sheet():
    _, out, _, _ = run("chart_sheet", "--force")   # openpyxl keeps the chart sheet's chart
    xml = zipfile.ZipFile(out).read("xl/workbook.xml").decode()
    order = [re.search(r'name="([^"]+)"', s).group(1) for s in re.findall(r"<sheet\b[^>]*>", xml)]
    names = re.findall(r'<definedName [^>]*localSheetId="(\d+)"[^>]*>\'?([^\'!]+)', xml)
    assert names, "print titles / filter names expected"
    for idx, sheet in names:
        assert order[int(idx)] == sheet, f"name for {sheet} attached to {order[int(idx)]}"


@test
def daily_log():
    _, out, log, secs = run("daily_log")
    ws = load_workbook(out)["Log"]
    band = restyle.cs.HEADER_FILL[-6:]
    heads = [c for c in ws._cells.values() if c.value == "Product"]
    assert len(heads) == 27 and all(fill_of(c) == band for c in heads), \
        f"every day's header banded: {sum(fill_of(c) == band for c in heads)}/{len(heads)}"
    first_date = next(c for c in ws._cells.values() if hasattr(c.value, "year"))
    assert first_date.font.sz <= 10, "the first day is a block caption, not a 14 pt title"
    assert secs < 60, f"too slow: {secs:.0f} s"


@test
def bill_of_quantities():
    src, out, log, _ = run("bill_of_quantities")
    wb = load_workbook(out)
    cover, orig = wb["Cover"], load_workbook(src)["Cover"]
    assert "cover or form sheet" in log, log
    assert len(cover.merged_cells.ranges) == len(orig.merged_cells.ranges), "cover layout kept"
    assert cover["B18"].font.sz == 17 and cover["B2"].border.left.style == "medium", "sizes and frame kept"
    assert cover["B21"].alignment.wrap_text, "REV / A keeps its line break"
    ws = wb["BoQ"]
    band = restyle.cs.HEADER_FILL[-6:]
    assert fill_of(find(ws, "Unit")) == band, "the column header row is the header, not the TOTAL line"
    ch, item = find(ws, "Chapter 1"), find(ws, "Item 1.1")
    assert ch.font.b and ch.font.color.rgb[-6:] == restyle.cs.ACCENT[-6:], "chapters styled as sections"
    assert item.font.b and item.font.color.rgb[-6:] != restyle.cs.ACCENT[-6:], "item titles below chapters"
    descr = [c for c in ws._cells.values() if isinstance(c.value, str) and c.value.startswith("Supply and")]
    assert descr and all(c.alignment.wrap_text for c in descr), "long descriptions keep wrapping"
    assert ws.column_dimensions[descr[0].column_letter].width >= 60, "at the width they were written for"
    opt = find(ws, "Item 1.3")
    assert fill_of(opt) is not None and fill_of(ws.cell(opt.row + 1, opt.column)) is not None, \
        "optional items keep their grey highlight"
    assert fill_of(find(ws, "Item 1.1")) is None


@test
def kpi_by_month():
    _, out, log, _ = run("kpi_by_month")
    ws = load_workbook(out)["KPIs"]
    assert "further table" not in log, "one wide table by months, not statements side by side"
    for c in ("F", "I", "L"):   # every month's Actual styled like the others
        assert ws[f"{c}13"].number_format == ws["F13"].number_format, (c, ws[f"{c}13"].number_format)
        assert fill_of(ws[f"{c}10"]) is None, "the pale background is not a status mark"
    assert fill_of(ws["J11"]) is None, "a near-identical shade of the background is no mark"
    assert ws["B3"].font.color is not None and ws["B3"].font.color.rgb[-6:] == "FFFFFF", "helper value stays hidden"
    assert fill_of(ws["B5"]) is not None, "the month to report keeps its input colour"
    assert (ws["H8"].alignment.indent or 0) >= 1, "Comments after Budget start one indent in"


@test
def pictures_are_kept():
    p = subprocess.run([sys.executable, os.path.join(SCRIPTS, "restyle.py"), os.path.join(FIX, "logo.xlsx"),
                        "-o", os.path.join(TMP, "logo_out.xlsx")],     # no --force: a picture is no reason to stop
                       capture_output=True, text=True, encoding="utf-8", env={**os.environ, "PYTHONIOENCODING": "utf-8"})
    assert p.returncode == 0 and "Integrity check passed" in p.stdout, p.stdout[-600:] + p.stderr[-600:]
    assert len(load_workbook(os.path.join(TMP, "logo_out.xlsx"))["Report"]._images) == 1, "the logo is kept"


@test
def integrity_catches_lost_picture():
    restyle.TRACE.clear()
    src = os.path.join(FIX, "logo.xlsx")
    dst = os.path.join(TMP, "logo_nopic.xlsx")
    wb = load_workbook(src)
    wb["Report"]._images = []
    wb.save(dst)
    assert any("picture(s) lost" in p for p in restyle.integrity_check(src, dst))


@test
def whole_quantities_without_decimals():
    _, out, _, _ = run("bill_of_quantities")
    ws = load_workbook(out)["BoQ"]
    q = [c for c in ws._cells.values() if c.value == 1 and c.column_letter != "A"]
    assert q and all(c.number_format == restyle.cs.FMT["quantity"] for c in q), {c.number_format for c in q}


@test
def examples_score_100():
    for theme in ("slate", "mono"):
        out = os.path.join(TMP, f"after_{theme}.xlsx")
        p = subprocess.run([sys.executable, os.path.join(SCRIPTS, "restyle.py"),
                            os.path.join(ROOT, "examples", "before.xlsx"), "-o", out,
                            "--spec", os.path.join(ROOT, "examples", "spec.json"), "--case", "--theme", theme],
                           capture_output=True, text=True, encoding="utf-8", env={**os.environ, "PYTHONIOENCODING": "utf-8"})
        assert p.returncode == 0 and "Integrity check passed" in p.stdout, p.stdout[-800:]
        a = subprocess.run([sys.executable, os.path.join(SCRIPTS, "audit.py"), out],
                           capture_output=True, text=True, encoding="utf-8", env={**os.environ, "PYTHONIOENCODING": "utf-8"})
        assert "Overall score: 100/100" in a.stdout, a.stdout[:300]


# ---- the integrity check itself must catch damage --------------------------------------

def plain_copy(name):
    src = os.path.join(FIX, f"{name}.xlsx")
    dst = os.path.join(TMP, f"{name}_plain.xlsx")
    load_workbook(src).save(dst)
    return src, dst


@test
def integrity_catches_changed_value():
    restyle.TRACE.clear()
    src, dst = plain_copy("precision")
    assert restyle.integrity_check(src, dst) == [], "an untouched copy passes"
    wb = load_workbook(dst)
    wb["Summary"]["C5"] = 21889612.1
    wb.save(dst)
    assert any("changed or lost" in p for p in restyle.integrity_check(src, dst))


@test
def integrity_catches_bad_view():
    restyle.TRACE.clear()
    src, dst = plain_copy("checklist")
    bad = os.path.join(TMP, "checklist_badview.xlsx")
    with zipfile.ZipFile(dst) as zin, zipfile.ZipFile(bad, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                s = data.decode()
                s = re.sub(r'<pane [^>]*/>', '<pane ySplit="9" topLeftCell="A10" activePane="bottomLeft" state="frozen"/>', s)
                s = re.sub(r"(<selection [^>]*/>)+", '<selection pane="bottomLeft"/><selection pane="topRight"/>', s)
                data = s.encode()
            zout.writestr(item, data)
    assert any("panes the frozen view lacks" in p for p in restyle.integrity_check(src, bad))


@test
def integrity_ignores_empty_strings():
    restyle.TRACE.clear()
    src, dst = plain_copy("daily_log")          # openpyxl drops the "" cells
    assert restyle.integrity_check(src, dst) == []


@test
def integrity_catches_misplaced_local_names():
    restyle.TRACE.clear()
    import openpyxl.workbook._writer as w
    src = os.path.join(FIX, "chart_sheet.xlsx")
    dst = os.path.join(TMP, "chart_sheet_unpatched.xlsx")
    patched = w.WorkbookWriter.write_names
    w.WorkbookWriter.write_names = restyle._write_names   # openpyxl's own numbering
    try:
        wb = load_workbook(src)
        wb["Data"].print_title_rows = "4:4"
        wb.save(dst)
    finally:
        w.WorkbookWriter.write_names = patched
    assert any("Excel refuses the file" in p for p in restyle.integrity_check(src, dst))


@test
def integrity_catches_broken_external_link():
    restyle.TRACE.clear()
    src, dst = plain_copy("external_link")      # plain openpyxl keeps the wrong id
    assert any("external book points at" in p for p in restyle.integrity_check(src, dst))


if __name__ == "__main__":
    failed = 0
    for name, err in results:
        print(("PASS " if err is None else "FAIL ") + name)
        if err is not None:
            failed += 1
            print("     " + str(err).replace("\n", "\n     ")[:1500])
    shutil.rmtree(TMP, ignore_errors=True)
    print(f"\n{len(results) - failed}/{len(results)} passed")
    sys.exit(1 if failed else 0)
