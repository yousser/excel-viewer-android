#!/usr/bin/env python3
"""Writes the formula, Arabic/English, encrypted and locked-file test workbooks into test-data/tests.

Each workbook is hand-written XML in a zip, with cached values stored next to each formula, the way Excel saves
them. The expected.tsv file lists what the Java tests must see: kind v = the text shown in the grid, kind f = the
formula text. Run with: python3 make_tests.py <folder>   (the folder receives the files; default is ./tests)
"""
import os
import sys
import zipfile
from xml.sax.saxutils import escape

OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(os.path.abspath(__file__)), "tests")

NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' \
     'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'

STYLES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    f'<styleSheet {NS}>'
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    '<cellXfs count="2">'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>'
    '</cellXfs></styleSheet>'
)

CONTENT_TYPES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
    + "".join(
        f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for i in range(1, 4)) +
    '</Types>'
)

ROOT_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
    '</Relationships>'
)


def col_letter(c):
    s = ""
    c += 1
    while c:
        c, rem = divmod(c - 1, 26)
        s = chr(65 + rem) + s
    return s


class Sheet:
    def __init__(self, name):
        self.name = name
        self.rows = {}   # row -> {col_letter: xml}
        self.expect = []  # (ref, kind, value)
        self.tail = ""    # extra XML after sheetData (sheetProtection)

    def text(self, ref, value, style=None, shown=None):
        s = f' s="{style}"' if style is not None else ""
        self._put(ref, f'<c r="{ref}"{s} t="inlineStr"><is><t>{escape(value)}</t></is></c>')
        # The screen shows normal 0 to 9 digits; the stored text keeps its Arabic-Indic digits.
        self.expect.append((ref, "v", shown if shown is not None else value))

    def num(self, ref, value, style=None):
        s = f' s="{style}"' if style is not None else ""
        self._put(ref, f'<c r="{ref}"{s}><v>{value}</v></c>')
        self.expect.append((ref, "v", str(value)))

    def formula(self, ref, formula, cached, kind="n"):
        """kind n: cached number; s: cached text; b: cached boolean (1 or 0)."""
        if kind == "s":
            self._put(ref, f'<c r="{ref}" t="str"><f>{escape(formula)}</f><v>{escape(cached)}</v></c>')
            shown = cached
        elif kind == "b":
            self._put(ref, f'<c r="{ref}" t="b"><f>{escape(formula)}</f><v>{cached}</v></c>')
            shown = "TRUE" if str(cached) == "1" else "FALSE"
        else:
            self._put(ref, f'<c r="{ref}"><f>{escape(formula)}</f><v>{cached}</v></c>')
            shown = str(cached)
        self.expect.append((ref, "v", shown))
        self.expect.append((ref, "f", formula))

    def _put(self, ref, xml):
        col = "".join(ch for ch in ref if ch.isalpha())
        row = int("".join(ch for ch in ref if ch.isdigit()))
        self.rows.setdefault(row, {})[col] = xml

    def xml(self):
        def colnum(letters):
            n = 0
            for ch in letters:
                n = n * 26 + (ord(ch) - 64)
            return n
        body = []
        for r in sorted(self.rows):
            cells = self.rows[r]
            body.append(f'<row r="{r}">' + "".join(cells[c] for c in sorted(cells, key=colnum)) + "</row>")
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<worksheet {NS}><dimension ref="A1:H20"/>'
                '<sheetData>' + "".join(body) + '</sheetData>' + self.tail + '</worksheet>')


def write_book(path, sheets):
    wb_sheets = "".join(
        f'<sheet name="{escape(s.name)}" sheetId="{i}" r:id="rId{i}"/>' for i, s in enumerate(sheets, 1))
    workbook = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<workbook {NS}><sheets>{wb_sheets}</sheets></workbook>')
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
                      for i, _ in enumerate(sheets, 1))
            + '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            '</Relationships>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CONTENT_TYPES)
        z.writestr("_rels/.rels", ROOT_RELS)
        z.writestr("xl/workbook.xml", workbook)
        z.writestr("xl/_rels/workbook.xml.rels", rels)
        z.writestr("xl/styles.xml", STYLES)
        for i, s in enumerate(sheets, 1):
            z.writestr(f"xl/worksheets/sheet{i}.xml", s.xml())


def english_sales():
    s = Sheet("Sales")
    s.text("A1", "Item")
    s.text("B1", "Amount")
    for i, (name, amt) in enumerate([("Apple", 10), ("Pear", 20), ("Plum", 30), ("Kiwi", 40), ("Fig", 50)], 2):
        s.text(f"A{i}", name)
        s.num(f"B{i}", amt)
    s.text("B7", "n/a")
    s.text("A8", "")  # blank text cell: COUNTA counts it, COUNT does not
    s.text("D1", "Formula")
    s.text("E1", "Result")
    cases = [
        ("SUM(B2:B7)", 150, "n"),
        ("AVERAGE(B2:B6)", 30, "n"),
        ("COUNT(B2:B7)", 5, "n"),
        ("COUNTA(A2:A6)", 5, "n"),
        ('COUNTIF(B2:B6,">20")', 3, "n"),
        ('SUMIF(B2:B6,">20")', 120, "n"),
        ("MIN(B2:B6)", 10, "n"),
        ("MAX(B2:B6)", 50, "n"),
        ('IF(B2>15,"big","small")', "small", "s"),
        ("ROUND(AVERAGE(B2:B6)/7,2)", 4.29, "n"),
        ('VLOOKUP("Plum",A2:B6,2,FALSE)', 30, "n"),
        ("INDEX(B2:B6,3)", 30, "n"),
        ('MATCH("Fig",A2:A6,0)', 5, "n"),
        ('CONCATENATE(A2," ",A3)', "Apple Pear", "s"),
        ("LEN(A2)", 5, "n"),
        ('A2&" "&A4', "Apple Plum", "s"),
        ("B2>5", 1, "b"),
    ]
    for i, (f, cached, kind) in enumerate(cases, 2):
        s.text(f"D{i}", f)  # the label is plain text, the formula is in the next column
        s.formula(f"E{i}", f, cached, kind)
    return s


def arabic_sales():
    s = Sheet("المبيعات")
    s.text("A1", "الصنف")
    s.text("B1", "المبلغ")
    for i, (name, amt) in enumerate([("تفاح", 10), ("كمثرى", 20), ("برتقال", 30), ("كيوي", 40), ("تين", 50)], 2):
        s.text(f"A{i}", name)
        s.num(f"B{i}", amt)
    s.text("B7", "غير متوفر")
    s.text("C2", "\u0661\u0662\u0663", shown="123")  # Arabic-Indic digits typed as text: SUM and COUNT skip it
    s.num("C3", 5)
    s.text("C4", "")
    return s


def arabic_summary():
    s = Sheet("الملخص")
    s.text("A1", "الوصف")
    s.text("B1", "النتيجة")
    cases = [
        ("SUM('المبيعات'!B2:B6)", 150, "n"),
        ("AVERAGE('المبيعات'!B2:B6)", 30, "n"),
        ("COUNT('المبيعات'!B2:B7)", 5, "n"),
        ("COUNTA('المبيعات'!A2:A6)", 5, "n"),
        ("COUNTIF('المبيعات'!B2:B6,\">20\")", 3, "n"),
        ("MIN('المبيعات'!B2:B6)", 10, "n"),
        ("MAX('المبيعات'!B2:B6)", 50, "n"),
        ("SUM('المبيعات'!C2:C3)", 5, "n"),
        ("VLOOKUP(\"برتقال\",'المبيعات'!A2:B6,2,FALSE)", 30, "n"),
        ("CONCATENATE('المبيعات'!A2,\" و\",'المبيعات'!A3)", "تفاح و كمثرى", "s"),
        ("LEN('المبيعات'!A4)", 6, "n"),
        ("IF('المبيعات'!B2>15,\"كبير\",\"صغير\")", "صغير", "s"),
        ("'المبيعات'!A2&\" - \"&'المبيعات'!A6", "تفاح - تين", "s"),
    ]
    for i, (f, cached, kind) in enumerate(cases, 2):
        s.text(f"A{i}", f)
        s.formula(f"B{i}", f, cached, kind)
    return s


def mixed_report():
    s = Sheet("Report")
    s.text("A1", "Name / الاسم")
    s.text("B1", "Score / الدرجة")
    rows = [("Sara سارة", 81), ("Omar عمر", 64), ("Lina ليلى", 92), ("Ali علي", 70)]
    for i, (name, score) in enumerate(rows, 2):
        s.text(f"A{i}", name)
        s.num(f"B{i}", score)
    s.text("A6", "Average / المتوسط")
    s.formula("B6", "AVERAGE(B2:B5)", 76.75, "n")
    s.formula("C6", 'COUNTIF(B2:B5,">=70")', 3, "n")
    return s


def mixed_arabic_sheet():
    s = Sheet("تقرير")
    s.text("A1", "المجموع")
    s.formula("B1", "SUM(Report!B2:B5)", 307, "n")
    s.formula("B2", "Report!B6*2", 153.5, "n")
    s.text("A3", "Note / ملاحظة")
    s.text("B3", "\u0661\u0662\u0663 and 456", shown="123 and 456")
    return s


def locked_sheet():
    s = Sheet("Protected")
    s.text("A1", "Name / الاسم")          # locked style by default
    s.num("B1", 5)                         # locked
    s.num("C1", 7, style=1)                # unlocked input cell
    s.text("A2", "الحقل المقفول")
    s.text("C2", "خلية مفتوحة", style=1)
    s.formula("D1", "B1*2", 10, "n")
    s.formula("D2", "C1+B1", 12, "n")
    s.tail = '<sheetProtection sheet="1" objects="1" scenarios="1"/>'
    return s


def password_sheet():
    s = Sheet("Locked with password")
    s.text("A1", "Value")
    s.num("B1", 9)
    s.formula("C1", "B1+1", 10, "n")
    s.tail = '<sheetProtection password="CC1A" sheet="1" objects="1" scenarios="1"/>'
    return s


def main():
    os.makedirs(OUT, exist_ok=True)
    write_book(os.path.join(OUT, "formulas_en.xlsx"), [english_sales()])
    write_book(os.path.join(OUT, "formulas_ar.xlsx"), [arabic_sales(), arabic_summary()])
    write_book(os.path.join(OUT, "mixed_ar_en.xlsx"), [mixed_report(), mixed_arabic_sheet()])
    write_book(os.path.join(OUT, "locked_sheet.xlsx"), [locked_sheet()])
    write_book(os.path.join(OUT, "locked_password.xlsx"), [password_sheet()])
    # A file encrypted by Office is an OLE container, not a zip: the header alone is enough to test it.
    with open(os.path.join(OUT, "encrypted.xlsx"), "wb") as f:
        f.write(bytes([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]) + bytes(504))

    books = {
        "formulas_en.xlsx": [english_sales()],
        "formulas_ar.xlsx": [arabic_sales(), arabic_summary()],
        "mixed_ar_en.xlsx": [mixed_report(), mixed_arabic_sheet()],
        "locked_sheet.xlsx": [locked_sheet()],
        "locked_password.xlsx": [password_sheet()],
    }
    with open(os.path.join(OUT, "expected.tsv"), "w", encoding="utf-8") as f:
        f.write("# file\tsheet\tref\tkind\tvalue  (v = text shown in the grid, f = formula text)\n")
        for name, sheets in books.items():
            for s in sheets:
                for ref, kind, value in s.expect:
                    f.write(f"{name}\t{s.name}\t{ref}\t{kind}\t{value}\n")


if __name__ == "__main__":
    main()
