# Builds the standard test workbooks in this folder and expected.tsv, the values the host test checks against.
# Run: python3 make_standard.py   (needs openpyxl). Each line of expected.tsv is:
#   file, sheet index (0 based), count of non-empty cells, first ref, first kind, first value,
#   last ref, last kind, last value.  Kind is n (number), s (text) or - (no cell).
# First and last are in reading order: by row, then by column.
import datetime
import os
import zipfile
import openpyxl
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
EPOCH = datetime.datetime(1899, 12, 30)


def serial(dt):
    d = dt - EPOCH
    return d.days + d.seconds / 86400.0


def ref_of(r, c):
    return "%s%d" % (get_column_letter(c), r)


def expected_line(fname, idx, sheet):
    """Reads the values back from the openpyxl sheet, so expected.tsv matches what was written."""
    cells = []
    for row in sheet.iter_rows():
        for cell in row:
            v = cell.value
            if v is None or v == "":
                continue
            cells.append((cell.row, cell.column, cell.coordinate, v))
    cells.sort(key=lambda t: (t[0], t[1]))
    if not cells:
        return [fname, str(idx), "0", "-", "-", "-", "-", "-", "-"]
    fr, lr = cells[0], cells[-1]

    def kind_value(v):
        if isinstance(v, datetime.datetime):
            return "n", repr(float(serial(v)))
        if isinstance(v, (int, float)):
            return "n", repr(float(v))
        return "s", str(v)

    fk, fv = kind_value(fr[3])
    lk, lv = kind_value(lr[3])
    return [fname, str(idx), str(len(cells)), fr[2], fk, fv, lr[2], lk, lv]


def set_zero_height(name, row, part="xl/worksheets/sheet1.xml"):
    """openpyxl drops a height of 0, so the row's height is written into the sheet XML by hand."""
    path = os.path.join(HERE, name)
    with zipfile.ZipFile(path) as zin:
        parts = [(info, zin.read(info.filename)) for info in zin.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for info, data in parts:
            if info.filename == part:
                text = data.decode("utf-8")
                old = '<row r="%d" customHeight="1">' % row
                assert text.count(old) == 1, old
                data = text.replace(old, '<row r="%d" ht="0" customHeight="1">' % row).encode("utf-8")
            zout.writestr(info.filename, data)


def save(name, wb, rows):
    path = os.path.join(HERE, name)
    wb.save(path)
    for idx, ws in enumerate(wb.worksheets):
        rows.append(expected_line(name, idx, ws))


def main():
    rows = []

    # Decimals and negatives.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Numbers"
    ws["A1"], ws["B1"], ws["C1"] = -12.75, 0.5, -0.001
    ws["A2"], ws["B2"], ws["C2"] = 1234.5678, -7, 3.14159
    save("decimals_negatives.xlsx", wb, rows)

    # Dates, with display formats.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Dates"
    ws["A1"] = datetime.datetime(2026, 12, 7)
    ws["A1"].number_format = "dd/mm/yyyy"
    ws["B1"] = datetime.datetime(1999, 1, 31)
    ws["B1"].number_format = "yyyy-mm-dd"
    ws["C1"] = datetime.datetime(2024, 2, 29, 12, 0)
    ws["C1"].number_format = "dd/mm/yyyy hh:mm"
    save("dates.xlsx", wb, rows)

    # Dates written as ISO text in the sheet (type d), with display formats.
    wb = openpyxl.Workbook()
    wb.iso_dates = True
    ws = wb.active
    ws.title = "IsoDates"
    ws["A1"] = datetime.datetime(2026, 12, 7)
    ws["A1"].number_format = "dd/mm/yyyy"
    ws["B1"] = datetime.datetime(1999, 1, 31)
    ws["B1"].number_format = "yyyy-mm-dd"
    ws["C1"] = datetime.datetime(2024, 2, 29, 12, 0)
    ws["C1"].number_format = "dd/mm/yyyy hh:mm"
    save("dates_iso.xlsx", wb, rows)

    # Row 3 has zero height and row 5 is hidden; the rest are normal.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Heights"
    ws["A1"] = "سطر 1"
    ws["A2"] = "سطر 2"
    ws["A3"] = "صف بارتفاع صفر"
    ws["A4"] = "سطر 4"
    ws["A5"] = "سطر مخفي"
    ws.row_dimensions[3].height = 0
    ws.row_dimensions[5].hidden = True
    save("zero_height_rows.xlsx", wb, rows)
    set_zero_height("zero_height_rows.xlsx", 3)

    # Zero height by default: only rows 1, 2 and 4 are listed, so every other row is hidden.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DefaultZero"
    ws.sheet_format.zeroHeight = True
    ws["A1"] = "أول"
    ws["A2"] = "ثاني"
    ws.row_dimensions[4].height = 15
    save("zero_height_default.xlsx", wb, rows)

    # Two sheets, each with its own values and hidden rows: the sheet switch test checks each one.
    wb = openpyxl.Workbook()
    alpha = wb.active
    alpha.title = "Alpha"
    alpha["A1"] = "ألف"
    alpha["B2"] = 10
    alpha["A2"] = "صف مخفي"
    alpha.row_dimensions[2].hidden = True
    beta = wb.create_sheet("Beta")
    beta["A1"] = "باء"
    beta["C1"] = 5
    beta["A3"] = "صف بارتفاع صفر"
    beta.row_dimensions[3].height = 0
    save("two_sheets_hidden.xlsx", wb, rows)
    set_zero_height("two_sheets_hidden.xlsx", 3, "xl/worksheets/sheet2.xml")

    # Arabic text with numbers, including Arabic-Indic digits written as text.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "عربي"
    ws["A1"] = "الطلب 42"
    ws["A2"] = "٣٧ قطعة"
    ws["A3"] = "المجموع 1250.5 دينار"
    ws["B3"] = "نعم"
    save("arabic_numbers.xlsx", wb, rows)

    # Merged cells: A1:C1 and A3:A5 are merged, D1 is separate.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Merge"
    ws["A1"] = "دمج الخلايا"
    ws.merge_cells("A1:C1")
    ws["D1"] = "بعد الدمج"
    ws["A3"] = 9
    ws.merge_cells("A3:A5")
    save("merged.xlsx", wb, rows)

    # Hidden row 2 and hidden column B.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Hidden"
    ws["A1"], ws["B1"], ws["C1"] = "ظاهر", "مخفي", "ظاهر 2"
    ws["A2"] = "صف مخفي"
    ws["A3"] = "بعد"
    ws.row_dimensions[2].hidden = True
    ws.column_dimensions["B"].hidden = True
    save("hidden_rows_cols.xlsx", wb, rows)

    # First sheet has no values, second sheet has some.
    wb = openpyxl.Workbook()
    first = wb.active
    first.title = "Empty"
    second = wb.create_sheet("Second")
    second["A1"] = "الورقة الثانية"
    second["B2"] = 7
    save("two_sheets_first_empty.xlsx", wb, rows)

    # Values only at row 200.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Far"
    ws["A200"] = "صف 200"
    ws["B200"] = 42
    save("row200.xlsx", wb, rows)

    # Values only at column Z.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Far"
    ws["Z1"] = "عمود Z"
    ws["Z5"] = 8.5
    save("colZ.xlsx", wb, rows)

    with open(os.path.join(HERE, "expected.tsv"), "w", encoding="utf-8") as f:
        f.write("# file\tsheet\tcount\tfirst_ref\tfirst_kind\tfirst_value\tlast_ref\tlast_kind\tlast_value\n")
        for r in rows:
            f.write("\t".join(r) + "\n")
    print("wrote", len(rows), "sheet rows")


if __name__ == "__main__":
    main()
