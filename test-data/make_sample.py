# Builds sample.xlsx for the tests: Arabic and English text, numbers, a date, a merge, a formula with a cached value.
import datetime, re, sys, zipfile, io
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Color
from openpyxl.styles.colors import COLOR_INDEX

out = sys.argv[1]
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "عربي"
ws["A1"] = "مرحبا بالعالم"
ws["B1"] = "Hello"
ws["A2"] = 12.5
ws["B2"] = 1234567
ws["C2"] = "=A2*2"
ws["A3"] = datetime.datetime(2026, 12, 7)
ws["A3"].number_format = "dd/mm/yyyy"
ws["A4"] = "دمج"
ws.merge_cells("A4:B4")
ws["A5"] = 0.25
ws["A5"].number_format = "0%"
ws["A6"] = "عنوان"
ws["A6"].font = Font(bold=True)
ws["A6"].fill = PatternFill("solid", fgColor="FFFF00")
ws.column_dimensions["A"].width = 24
ws.row_dimensions[6].height = 30
# Hidden column D (text inside, must not show) and a hidden row 8.
ws["D1"] = "عمود مخفي"
ws.column_dimensions["D"].hidden = True
ws["A8"] = "صف مخفي"
ws.row_dimensions[8].hidden = True
ws["A9"] = "بعد الصف المخفي"
# Tinted theme fill and font, fill and distributed alignment, indexed colours with a custom palette entry.
ws["A7"] = "لون مبهم"
ws["A7"].fill = PatternFill("solid", fgColor=Color(theme=4, tint=0.4))
ws["A7"].font = Font(color=Color(theme=1, tint=0.5))
ws["A10"] = "أحمر"
ws["A10"].font = Font(color=Color(indexed=10))
ws["B10"] = "green"
ws["B10"].font = Font(color=Color(indexed=2))
ws["A11"] = "-"
ws["A11"].alignment = Alignment(horizontal="fill")
ws["A12"] = "مرحبا بالعالم"
ws["A12"].alignment = Alignment(horizontal="distributed")
ws["B12"] = "spread"
ws["B12"].alignment = Alignment(horizontal="distributed")
# Wrapped justified text: every line but the last is spread to the full cell width.
ws["A14"] = "نص طويل يلتف على عدة أسطر لاختبار المحاذاة بالتبرير في الخلية"
ws["A14"].alignment = Alignment(horizontal="justify", wrap_text=True)
ws.row_dimensions[14].height = 60
ws2 = wb.create_sheet("Sheet2")
ws2.sheet_view.rightToLeft = True
ws2["A1"] = "English text"
ws2["A2"] = 3
ws2["A4"] = "نص ملون"
ws2["A4"].fill = PatternFill("solid", fgColor=Color(theme=5, tint=-0.25))
ws2["A5"] = "="
ws2["A5"].alignment = Alignment(horizontal="fill")
# Custom palette: entry 2 (red by default) becomes green; openpyxl writes the whole list.
palette = list(COLOR_INDEX)
palette[2] = "00008000"
wb._colors = palette
buf = io.BytesIO()
wb.save(buf)
# openpyxl writes no cached value for formulas; add the value Excel would store.
src = zipfile.ZipFile(io.BytesIO(buf.getvalue()))
with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
    for info in src.infolist():
        data = src.read(info.filename)
        if info.filename == "xl/worksheets/sheet1.xml":
            s = data.decode("utf-8")
            s, n = re.subn(r'(<c r="C2"[^>]*>)<f>A2\*2</f>(\s*<v\s*/>|<v></v>)?', r'\1<f>A2*2</f><v>25</v>', s)
            assert n == 1, "formula cell not found"
            data = s.encode("utf-8")
        z.writestr(info.filename, data)
print("wrote", out)
