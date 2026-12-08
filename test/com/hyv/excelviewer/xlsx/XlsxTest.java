package com.hyv.excelviewer.xlsx;

import java.io.File;
import java.io.FileOutputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;

/** Host-JVM tests for the workbook engine. Run with test.sh (args: sample.xlsx, output path). */
public final class XlsxTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    /** Bytes of one part of a zip file, or an empty array when the part is missing. */
    static byte[] entry(byte[] zip, String part) throws Exception {
        try (ZipInputStream z = new ZipInputStream(new java.io.ByteArrayInputStream(zip))) {
            ZipEntry e;
            while ((e = z.getNextEntry()) != null) {
                if (e.getName().equals(part)) {
                    java.io.ByteArrayOutputStream out = new java.io.ByteArrayOutputStream();
                    byte[] buf = new byte[8192];
                    int n;
                    while ((n = z.read(buf)) > 0) out.write(buf, 0, n);
                    return out.toByteArray();
                }
            }
        }
        return new byte[0];
    }

    static List<String> names(byte[] zip) throws Exception {
        List<String> out = new ArrayList<>();
        try (ZipInputStream z = new ZipInputStream(new java.io.ByteArrayInputStream(zip))) {
            ZipEntry e;
            while ((e = z.getNextEntry()) != null) out.add(e.getName());
        }
        return out;
    }

    static String joinInts(List<Integer> xs) {
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < xs.size(); i++) {
            if (i > 0) sb.append(',');
            sb.append(xs.get(i));
        }
        return sb.toString();
    }

    public static void main(String[] args) throws Exception {
        String sample = args[0];
        String outPath = args[1];
        byte[] data = Files.readAllBytes(new File(sample).toPath());

        // CellFormat unit checks.
        check("grouping", "1,234,567.89", CellFormat.formatNumber(1234567.891, "#,##0.00", false));
        check("percent", "25%", CellFormat.formatNumber(0.25, "0%", false));
        check("date", "07/12/2026", CellFormat.formatNumber(CellFormat.parseDate("2026-12-07"), "dd/mm/yyyy", false));
        check("date day-first", "07/12/2026", CellFormat.formatNumber(CellFormat.parseDate("07/12/2026"), "dd/mm/yyyy", false));
        check("date serial", 46363.0, CellFormat.parseDate("2026-12-07"));
        check("date 1904", "07/12/2026", CellFormat.formatNumber(CellFormat.parseDate("2026-12-07") - 1462, "dd/mm/yyyy", true));
        check("arabic digits", 123.5, CellFormat.parseNumber("١٢٣٫٥"));
        check("comma decimal", 12.5, CellFormat.parseNumber("12,5"));
        check("grouped input", 1234.5, CellFormat.parseNumber("1,234.5"));
        check("percent input", 0.5, CellFormat.parseNumber("50%"));
        check("not a number", null, CellFormat.parseNumber("abc"));
        check("general", "12.5", CellFormat.general(12.5));
        check("plain", "0.1", CellFormat.plainNumber(0.1));
        check("is date", true, CellFormat.isDateCode("dd/mm/yyyy h:mm"));
        check("is not date", false, CellFormat.isDateCode("#,##0.00"));
        check("neg section", "(1,000)", CellFormat.formatNumber(-1000, "#,##0;(#,##0)", false));
        check("date time", "07/12/2026 13:05", CellFormat.formatNumber(46363 + 13.0 / 24 + 5.0 / 1440, "dd/mm/yyyy h:mm", false));
        check("month name", "Dec", CellFormat.formatNumber(46363, "mmm", false));
        check("mm alone is month", "12", CellFormat.formatNumber(46363, "mm", false));
        check("minute with hour", "13:05", CellFormat.formatNumber(46363 + 13.0 / 24 + 5.0 / 1440, "h:mm", false));
        // Elapsed codes count the total: 1.5 days is 36 hours, not the clock time 12.
        check("elapsed hours over 24", "36:00", CellFormat.formatNumber(1.5, "[h]:mm", false));
        check("elapsed hours with seconds", "36:05:07", CellFormat.formatNumber(1.5 + 5.0 / 1440 + 7.0 / 86400, "[h]:mm:ss", false));
        check("clock hours still wrap", "12:00", CellFormat.formatNumber(1.5, "h:mm", false));
        check("elapsed minutes total", "1500", CellFormat.formatNumber(1.0 + 1.0 / 24, "[mm]", false));
        check("elapsed seconds total", "90000", CellFormat.formatNumber(1.0 + 1.0 / 24, "[ss]", false));
        // Early 1900 as Excel shows it: serial 1 is a Sunday, serial 60 is the fake 29 Feb 1900, serial 61 is 1 Mar.
        check("1900 serial 1 weekday", "Sun", CellFormat.formatNumber(1, "ddd", false));
        check("1900 serial 2 weekday", "Mon", CellFormat.formatNumber(2, "ddd", false));
        check("1900 serial 60 is 29 Feb", "29/02/1900", CellFormat.formatNumber(60, "dd/mm/yyyy", false));
        check("1900 serial 60 weekday", "Wed", CellFormat.formatNumber(60, "ddd", false));
        check("1900 serial 61 is 1 Mar", "01/03/1900", CellFormat.formatNumber(61, "dd/mm/yyyy", false));
        check("1900 serial 61 weekday", "Thu", CellFormat.formatNumber(61, "ddd", false));

        Workbook wb = Workbook.load(data);
        check("sheet count", 2, wb.sheets.size());
        Workbook.Sheet s1 = wb.sheets.get(0), s2 = wb.sheets.get(1);
        check("sheet name", "عربي", s1.name);
        check("sheet2 rtl", true, s2.rtl);
        check("sheet1 ltr", false, s1.rtl);
        check("arabic text", "مرحبا بالعالم", wb.displayText(s1.cell(0, 0)));
        check("english text", "Hello", wb.displayText(s1.cell(0, 1)));
        check("decimal", "12.5", wb.displayText(s1.cell(1, 0)));
        check("decimal edit", "12.5", wb.editText(s1.cell(1, 0)));
        check("integer general", "1234567", wb.displayText(s1.cell(1, 1)));
        check("formula kept", "A2*2", s1.cell(1, 2).formula);
        check("formula cached value", "25", wb.displayText(s1.cell(1, 2)));
        check("date display", "07/12/2026", wb.displayText(s1.cell(2, 0)));
        check("date edit", "07/12/2026", wb.editText(s1.cell(2, 0)));
        check("percent", "25%", wb.displayText(s1.cell(4, 0)));
        check("merge count", 1, s1.merges.size());
        check("merge bounds", "3,0,3,1", s1.merges.get(0)[0] + "," + s1.merges.get(0)[1] + "," + s1.merges.get(0)[2] + "," + s1.merges.get(0)[3]);
        check("col width", 24.0, s1.colWidths.get(0));
        check("row height", 30.0, s1.rowHeights.get(5));
        check("bold", true, wb.styleOf(s1.cell(5, 0)).bold);
        check("fill", 0xFFFFFF00, wb.styleOf(s1.cell(5, 0)).fillColor);
        check("english sheet2", "English text", wb.displayText(s2.cell(0, 0)));
        check("ref parse", "3,1", Workbook.refToRowCol("B4")[0] + "," + Workbook.refToRowCol("B4")[1]);
        check("col name", "AA", Workbook.colName(26));

        // Edits.
        check("formula cell read-only", "formula", wb.setValue(s1, 1, 2, "7"));
        check("set text", null, wb.setValue(s1, 0, 1, "عالم"));
        check("set number", null, wb.setValue(s1, 1, 0, "١٢٣٫٥"));
        check("set date", null, wb.setValue(s1, 2, 0, "15/01/2027"));
        check("set new cell", null, wb.setValue(s1, 9, 3, "جديد"));
        check("cleared", null, wb.setValue(s1, 9, 3, ""));
        check("display after set text", "عالم", wb.displayText(s1.cell(0, 1)));
        check("display after set number", "123.5", wb.displayText(s1.cell(1, 0)));
        check("display after set date", "15/01/2027", wb.displayText(s1.cell(2, 0)));
        // Typed (100) is the negative number -100, as Excel reads it; plain text in brackets stays text.
        check("set accounting negative", null, wb.setValue(s1, 9, 7, "(100)"));
        check("accounting negative is number", Workbook.T_NUM, s1.cell(9, 7).type);
        check("accounting negative value", -100.0, s1.cell(9, 7).num);
        check("accounting negative shows", "-100", wb.displayText(s1.cell(9, 7)));
        check("set bracket text", null, wb.setValue(s1, 9, 8, "(ملاحظة)"));
        check("bracket text stays text", Workbook.T_STR, s1.cell(9, 8).type);
        // Typed TRUE or FALSE becomes a boolean in a cell that is not text; text cells keep the text.
        check("set TRUE", null, wb.setValue(s1, 9, 4, "TRUE"));
        check("TRUE is boolean", Workbook.T_BOOL, s1.cell(9, 4).type);
        check("TRUE shows", "TRUE", wb.displayText(s1.cell(9, 4)));
        check("set false lowercase", null, wb.setValue(s1, 9, 5, "false"));
        check("false is boolean", Workbook.T_BOOL, s1.cell(9, 5).type);
        check("false shows", "FALSE", wb.displayText(s1.cell(9, 5)));
        check("set note text", null, wb.setValue(s1, 9, 6, "ملاحظة"));
        check("set TRUE over text", null, wb.setValue(s1, 9, 6, "TRUE"));
        check("TRUE in text cell stays text", Workbook.T_STR, s1.cell(9, 6).type);
        check("text cell shows TRUE", "TRUE", wb.displayText(s1.cell(9, 6)));
        check("dirty", true, wb.isDirty());

        byte[] saved = wb.toBytes();
        try (FileOutputStream fo = new FileOutputStream(outPath)) {
            fo.write(saved);
        }
        check("same parts", names(data), names(saved));

        Workbook re = Workbook.load(saved);
        Workbook.Sheet r1 = re.sheets.get(0);
        check("reload text", "عالم", re.displayText(r1.cell(0, 1)));
        check("reload number", "123.5", re.displayText(r1.cell(1, 0)));
        check("reload date", "15/01/2027", re.displayText(r1.cell(2, 0)));
        check("reload formula", "A2*2", r1.cell(1, 2).formula);
        check("reload formula value", "25", re.displayText(r1.cell(1, 2)));
        check("reload merge", 1, r1.merges.size());
        check("reload bold", true, re.styleOf(r1.cell(5, 0)).bold);
        check("reload boolean", "TRUE,FALSE", re.displayText(r1.cell(9, 4)) + "," + re.displayText(r1.cell(9, 5)));
        check("reload boolean type", Workbook.T_BOOL, r1.cell(9, 4).type);
        check("reload rtl", true, re.sheets.get(1).rtl);
        check("reload sheet2", "3", re.displayText(re.sheets.get(1).cell(1, 0)));
        check("reload width", 24.0, r1.colWidths.get(0));

        // Hidden columns and rows.
        check("hidden col in sample", true, s1.isColHidden(3));
        check("shown col A", false, s1.isColHidden(0));
        check("shown col C", false, s1.isColHidden(2));
        check("visible cols skip hidden D", "0,1,2,4", joinInts(s1.visibleCols(5)));
        check("hidden row in sample", true, s1.isRowHidden(7));
        check("row after hidden shown", false, s1.isRowHidden(8));
        check("hidden row text still stored", "صف مخفي", wb.displayText(s1.cell(7, 0)));
        Workbook.Sheet zero = new Workbook.Sheet();
        zero.colWidths.put(2, 0.0);
        zero.rowHeights.put(3, 0.0);
        check("zero width col hidden", true, zero.isColHidden(2));
        check("zero width col neighbour shown", false, zero.isColHidden(1));
        check("zero height row hidden", true, zero.isRowHidden(3));
        check("zero width visible list", "0,1,3", joinInts(zero.visibleCols(4)));
        check("reload hidden col", true, re.sheets.get(0).isColHidden(3));
        check("reload hidden row", true, re.sheets.get(0).isRowHidden(7));

        // Value entry: a save is needed only when the typed text differs from the cell.
        check("needsSave same text", false, wb.needsSave(s1, 0, 1, "عالم"));
        check("needsSave new text", true, wb.needsSave(s1, 0, 1, "Hi"));
        check("needsSave empty cell", true, wb.needsSave(s1, 9, 5, "x"));
        check("edit round trip set", null, wb.setValue(s1, 0, 1, "تجربة"));
        check("edit round trip read", "تجربة", wb.editText(s1.cell(0, 1)));
        check("edit round trip no resave", false, wb.needsSave(s1, 0, 1, "تجربة"));
        check("edit round trip formula", "formula", wb.setValue(s1, 1, 2, "9"));
        check("edit round trip formula kept", "A2*2", s1.cell(1, 2).formula);
        byte[] again = wb.toBytes();
        Workbook re2 = Workbook.load(again);
        check("edit round trip saved", "تجربة", re2.displayText(re2.sheets.get(0).cell(0, 1)));
        check("edit round trip saved formula", "A2*2", re2.sheets.get(0).cell(1, 2).formula);

        // Round 2: scientific formats, currency symbols, text cells keep text, huge numbers.
        check("sci positive", "1.23E+04", CellFormat.formatNumber(12345, "0.00E+00", false));
        check("sci small", "1.23E-03", CellFormat.formatNumber(0.00123, "0.00E+00", false));
        check("sci zero", "0.00E+00", CellFormat.formatNumber(0, "0.00E+00", false));
        check("sci rounds up to next power", "1.00E+01", CellFormat.formatNumber(9.999, "0.00E+00", false));
        check("sci negative", "-1.50E+02", CellFormat.formatNumber(-150, "0.00E+00", false));
        check("sci engineering", "12.3E+3", CellFormat.formatNumber(12345, "##0.0E+0", false));
        check("sci plain sign form", "1.5E-04", CellFormat.formatNumber(0.00015, "0.0E-00", false));
        check("currency symbol", "€ 1,234.50", CellFormat.formatNumber(1234.5, "[$€-2] #,##0.00", false));
        check("currency arabic", "ر.س. 12.00", CellFormat.formatNumber(12, "[$ر.س.-429] 0.00", false));
        check("currency lcid only", "12.00", CellFormat.formatNumber(12, "[$-409]0.00", false));
        check("currency negative section", "(€ 5.00)", CellFormat.formatNumber(-5, "[$€-2] 0.00;([$€-2] 0.00)", false));
        check("parse rejects infinity", null, CellFormat.parseNumber("1e400"));
        check("parse rejects overflow sign", null, CellFormat.parseNumber("-1e400"));
        Workbook fresh = Workbook.load(data);
        Workbook.Sheet f1 = fresh.sheets.get(0);
        check("text cell gets text", null, fresh.setValue(f1, 0, 1, "123"));
        check("text cell stays text type", Workbook.T_STR, f1.cell(0, 1).type);
        check("text cell shows typed digits", "123", fresh.displayText(f1.cell(0, 1)));
        check("text cell keeps leading zero", null, fresh.setValue(f1, 0, 1, "0042"));
        check("text cell keeps leading zero shown", "0042", fresh.displayText(f1.cell(0, 1)));
        check("number cell still number", Workbook.T_NUM, f1.cell(1, 0).type);
        check("empty cell takes number", null, fresh.setValue(f1, 20, 0, "42"));
        check("empty cell number type", Workbook.T_NUM, f1.cell(20, 0).type);
        check("huge number does not crash", null, fresh.setValue(f1, 20, 1, "1e400"));
        check("huge number stored as text", Workbook.T_STR, f1.cell(20, 1).type);
        check("huge number text shown", "1e400", fresh.displayText(f1.cell(20, 1)));
        byte[] fresh2 = fresh.toBytes();
        Workbook re3 = Workbook.load(fresh2);
        check("reload kept text digits", "0042", re3.displayText(re3.sheets.get(0).cell(0, 1)));
        check("reload kept huge text", "1e400", re3.displayText(re3.sheets.get(0).cell(20, 1)));

        // Round 3: month-name dates, date system of the file, currency symbols in date formats.
        double dec7 = 46363.0;
        check("month name d-Mon-yy", dec7, CellFormat.parseDate("7-Dec-26"));
        check("month name d-Mon-yyyy", dec7, CellFormat.parseDate("7-Dec-2026"));
        check("month name Mon d, yyyy", dec7, CellFormat.parseDate("Dec 7, 2026"));
        check("month name d Month yyyy", dec7, CellFormat.parseDate("7 December 2026"));
        check("month name Month dth, yyyy", dec7, CellFormat.parseDate("December 7th, 2026"));
        check("month name with dot", dec7, CellFormat.parseDate("7-Dec.-2026"));
        check("month name sept", 46270.0, CellFormat.parseDate("5 Sept 2026"));
        check("month name bad word", null, CellFormat.parseDate("7-Xyz-2026"));
        check("month name bad day", null, CellFormat.parseDate("Dec 45, 2026"));
        check("month name no year", null, CellFormat.parseDate("Dec 7"));
        check("month name 1904 system", 44901.0, CellFormat.parseDate("Dec 7, 2026", true));
        check("numeric 1904 system", 44901.0, CellFormat.parseDate("2026-12-07", true));
        check("month name shows d-mmm-yy", "07-Dec-26", CellFormat.formatNumber(dec7, "dd-mmm-yy", false));
        check("currency before date", "€ 07/12/2026", CellFormat.formatNumber(dec7, "[$€-2] dd/mm/yyyy", false));
        check("currency glued to date", "€07/12/2026", CellFormat.formatNumber(dec7, "[$€-2]dd/mm/yyyy", false));
        check("currency arabic before date", "ر.س. 7 Dec 2026", CellFormat.formatNumber(dec7, "[$ر.س.-429] d mmm yyyy", false));
        check("locale only before date", "07/12/2026", CellFormat.formatNumber(dec7, "[$-409]dd/mm/yyyy", false));
        // Elapsed hours from the start of the serial, as Excel shows them: 46363 days * 24 + 13 hours.
        check("time bracket is elapsed hours", "1112725:05", CellFormat.formatNumber(dec7 + 13.0 / 24 + 5.0 / 1440, "[h]:mm", false));
        Workbook dates = Workbook.load(data);
        Workbook.Sheet dsh = dates.sheets.get(0);
        check("month name typed into date cell", null, dates.setValue(dsh, 2, 0, "Dec 7, 2026"));
        check("month name typed is number", Workbook.T_NUM, dsh.cell(2, 0).type);
        check("month name typed value", dec7, dsh.cell(2, 0).num);
        check("month name typed shows", "07/12/2026", dates.displayText(dsh.cell(2, 0)));
        dates.date1904 = true;
        check("typed date uses 1904 system", 44901.0, (dates.setValue(dsh, 2, 0, "7-Dec-2026") == null) ? dsh.cell(2, 0).num : -1);
        check("typed 1904 date shows", "07/12/2026", dates.displayText(dsh.cell(2, 0)));

        // Round 4: column widths in pixels, theme tints, alignment on right-to-left sheets.
        check("pixels zero width", 0, Workbook.columnPixels(0));
        check("pixels one char", 7, Workbook.columnPixels(1));
        check("pixels default width", 64, Workbook.columnPixels(9.140625));
        check("pixels 13 chars", 91, Workbook.columnPixels(13));
        check("pixels 24 chars", 168, Workbook.columnPixels(24));
        check("pixels small width", 19, Workbook.columnPixels(2.7109375));
        check("sample column pixels", 168, Workbook.columnPixels(s1.colWidths.get(0)));
        check("pixels zero hidden", 0, Workbook.columnPixels(0.0));

        check("theme parse custom accent", 0xFF00FF00, Workbook.parseTheme(
                ("<?xml version=\"1.0\"?><a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">"
                + "<a:clrScheme name=\"x\"><a:dk1><a:sysClr val=\"windowText\" lastClr=\"000000\"/></a:dk1>"
                + "<a:lt1><a:sysClr val=\"window\" lastClr=\"FFFFFF\"/></a:lt1>"
                + "<a:dk2><a:srgbClr val=\"1F497D\"/></a:dk2><a:lt2><a:srgbClr val=\"EEECE1\"/></a:lt2>"
                + "<a:accent1><a:srgbClr val=\"00FF00\"/></a:accent1></a:clrScheme></a:theme>").getBytes(StandardCharsets.UTF_8))[4]);
        check("theme parse lt1 slot", 0xFFFFFFFF, Workbook.parseTheme(
                ("<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:clrScheme name=\"x\">"
                + "<a:lt1><a:sysClr val=\"window\" lastClr=\"FFFFFF\"/></a:lt1></a:clrScheme></a:theme>").getBytes(StandardCharsets.UTF_8))[0]);
        check("theme without scheme uses default", 0xFF4472C4, Workbook.parseTheme("<a:theme/>".getBytes(StandardCharsets.UTF_8))[4]);
        check("no tint keeps colour", 0xFF4472C4, Workbook.themeColor(Workbook.parseTheme("<a:theme/>".getBytes(StandardCharsets.UTF_8)), 4, 0));
        // Excel's "Blue, Accent 1, Lighter 40%" is 8FAADC; "Darker 25%" is 2F5597.
        check("tint lighter 40 percent", 0xFF8FAADC, Workbook.applyTint(0xFF4472C4, 0.39997558519241921));
        check("tint darker 25 percent", 0xFF2F5597, Workbook.applyTint(0xFF4472C4, -0.249977111117893));
        check("tint white darker 25 percent", 0xFFBFBFBF, Workbook.applyTint(0xFFFFFFFF, -0.249977111117893));
        check("tint black lighter 50 percent", 0xFF7F7F7F, Workbook.applyTint(0xFF000000, 0.499984740745262));
        check("tint font theme 1 lighter", 0xFF7F7F7F, Workbook.themeColor(Workbook.parseTheme("<a:theme/>".getBytes(StandardCharsets.UTF_8)), 1, 0.499984740745262));

        // Fill and distributed alignment.
        java.util.function.ToDoubleFunction<String> chars = t -> t.length();
        check("fill repeats to width", "ababab", CellFormat.fillText("ab", chars, 7));
        check("fill exact fit", "abc", CellFormat.fillText("abc", chars, 3));
        check("fill narrow shows once", "abcd", CellFormat.fillText("abcd", chars, 2));
        check("fill empty stays empty", "", CellFormat.fillText("", chars, 9));
        check("fill dash line", "-----", CellFormat.fillText("-", chars, 5.5));
        check("distributed words units", "3", "" + CellFormat.distributedUnits("one two three").size());
        check("distributed chars units", "[a, b, c]", CellFormat.distributedUnits("abc").toString());
        check("distributed arabic word stays whole", "[مرحبا]", CellFormat.distributedUnits("مرحبا").toString());
        check("distributed starts even", "[0.0, 4.0, 8.0]", Arrays.toString(CellFormat.distributedStarts(new double[]{1, 1, 1}, 9)));
        check("distributed starts two words", "[0.0, 9.0]", Arrays.toString(CellFormat.distributedStarts(new double[]{1, 1}, 10)));
        check("distributed single centred", "[3.0]", Arrays.toString(CellFormat.distributedStarts(new double[]{2}, 8)));
        check("distributed no room", "[0.0, 1.0]", Arrays.toString(CellFormat.distributedStarts(new double[]{1, 1}, 1)));
        // Indexed colours.
        check("indexed 10 is red", 0xFFFF0000, Workbook.indexedColor(10, null));
        check("indexed 8 is black", 0xFF000000, Workbook.indexedColor(8, null));
        check("indexed 9 is white", 0xFFFFFFFF, Workbook.indexedColor(9, null));
        check("indexed 51 is gold", 0xFFFFCC00, Workbook.indexedColor(51, null));
        check("indexed 64 system foreground", 0xFF000000, Workbook.indexedColor(64, null));
        check("indexed 65 system background", 0xFFFFFFFF, Workbook.indexedColor(65, null));
        int[] pal = Workbook.parsePalette(("<styleSheet><colors><indexedColors>"
                + "<rgbColor rgb=\"FF102030\"/><rgbColor rgb=\"00ABCDEF\"/></indexedColors></colors></styleSheet>").getBytes(StandardCharsets.UTF_8));
        check("custom palette entry 0", 0xFF102030, Workbook.indexedColor(0, pal));
        check("custom palette entry 1 opaque", 0xFFABCDEF, Workbook.indexedColor(1, pal));
        check("custom palette beyond entries uses legacy", 0xFFFF0000, Workbook.indexedColor(10, pal));
        check("no custom palette in file", null, Workbook.parsePalette("<styleSheet/>".getBytes(StandardCharsets.UTF_8)));
        // Sample rows for the alignment, tint and indexed colour fixes.
        check("sample fill align", "fill", wb.styleOf(s1.cell(10, 0)).halign);
        check("sample fill text", "-", wb.displayText(s1.cell(10, 0)));
        check("sample distributed align", "distributed", wb.styleOf(s1.cell(11, 0)).halign);
        check("sample distributed text", "مرحبا بالعالم", wb.displayText(s1.cell(11, 0)));
        check("sample indexed 10 font red", 0xFFFF0000, wb.styleOf(s1.cell(9, 0)).fontColor);
        check("sample custom palette font green", 0xFF008000, wb.styleOf(s1.cell(9, 1)).fontColor);
        check("sample theme tint fill", 0xFF95B3D7, wb.styleOf(s1.cell(6, 0)).fillColor);
        check("sample rtl sheet tint fill", 0xFF953735, wb.styleOf(s2.cell(3, 0)).fillColor);
        check("sample rtl sheet fill align", "fill", wb.styleOf(s2.cell(4, 0)).halign);
        check("align left on rtl sheet is left edge", 0, CellFormat.alignSide("left", true, false, false));
        check("align right on rtl sheet is right edge", 2, CellFormat.alignSide("right", true, false, false));
        check("align left on ltr sheet", 0, CellFormat.alignSide("left", false, false, true));
        check("align right on ltr sheet arabic", 2, CellFormat.alignSide("right", false, false, true));
        check("align center", 1, CellFormat.alignSide("center", true, false, true));
        check("arabic text default right", 2, CellFormat.alignSide("general", false, false, true));
        check("english text default left", 0, CellFormat.alignSide("general", false, false, false));
        check("text on rtl sheet default right", 2, CellFormat.alignSide("general", true, false, false));
        check("number on rtl sheet default left", 0, CellFormat.alignSide("general", true, true, false));
        check("number on ltr sheet default right", 2, CellFormat.alignSide("general", false, true, false));
        check("start on rtl sheet is right", 2, CellFormat.alignSide("start", true, false, false));
        check("end on rtl sheet is left", 0, CellFormat.alignSide("end", true, false, false));
        check("start on ltr english is left", 0, CellFormat.alignSide("start", false, false, false));

        // Round 5: justified wrapped text, theme font tints.
        check("justify three words even", "[0.0, 4.0, 8.0]", Arrays.toString(CellFormat.justifyStarts(new double[]{1, 1, 1}, 9)));
        check("justify two words reach the far edge", "[0.0, 9.0]", Arrays.toString(CellFormat.justifyStarts(new double[]{1, 1}, 10)));
        check("justify lone word stays at start", "[0.0]", Arrays.toString(CellFormat.justifyStarts(new double[]{2}, 8)));
        check("justify no room keeps gap zero", "[0.0, 3.0]", Arrays.toString(CellFormat.justifyStarts(new double[]{3, 3}, 5)));
        check("justify no words", "[]", Arrays.toString(CellFormat.justifyStarts(new double[0], 5)));
        check("line words skip spaces", "[مرحبا, بالعالم]", CellFormat.lineWords("  مرحبا   بالعالم  ").toString());
        check("line words of a blank line", "[]", CellFormat.lineWords("   ").toString());
        check("line words of a null line", "[]", CellFormat.lineWords(null).toString());
        check("line words with tabs", "[a, b, c]", CellFormat.lineWords("a\tb c ").toString());
        check("sample justify align", "justify", wb.styleOf(s1.cell(13, 0)).halign);
        check("sample justify wraps", true, wb.styleOf(s1.cell(13, 0)).wrap);
        check("sample justify text", "نص طويل يلتف على عدة أسطر لاختبار المحاذاة بالتبرير في الخلية", wb.displayText(s1.cell(13, 0)));
        check("sample justify words", 11, CellFormat.lineWords(wb.displayText(s1.cell(13, 0))).size());
        // Theme font colour with a tint: the sample's A7 font is theme 1 (dk1, black in the generator's theme)
        // with tint exactly 0.5, which gives mid grey 808080. Excel stores 0.4999847 for its "50%" option,
        // which gives 7F7F7F (checked above as "tint black lighter 50 percent").
        int[] sampleTheme = Workbook.parseTheme(entry(data, "xl/theme/theme1.xml"));
        check("sample theme dk1 is black", 0xFF000000, sampleTheme[1]);
        check("sample theme accent1 is 4F81BD", 0xFF4F81BD, sampleTheme[4]);
        check("sample theme accent2 is C0504D", 0xFFC0504D, sampleTheme[5]);
        check("sample theme tint font", 0xFF808080, wb.styleOf(s1.cell(6, 0)).fontColor);
        check("sample theme tint font from dk1", 0xFF808080, Workbook.themeColor(sampleTheme, 1, 0.5));
        check("sample theme tint font text kept", "لون مبهم", wb.displayText(s1.cell(6, 0)));

        // Round 6: wrapped justify and distributed lines, and very long words. Width of a character = 1, a word = its length.
        java.util.function.ToDoubleFunction<String> len = t -> t.length();
        check("justify middle line spreads", "[alpha@0.0, beta@8.0, gamma@15.0]",
                CellFormat.wrappedLinePieces("alpha beta gamma", false, false, false, 20, len).toString());
        check("justify last line stays at start", "[alpha beta gamma@0.0]",
                CellFormat.wrappedLinePieces("alpha beta gamma", true, false, false, 20, len).toString());
        check("justify paragraph end stays at start", "[alpha beta@0.0]",
                CellFormat.wrappedLinePieces("alpha beta\n", false, true, false, 20, len).toString());
        check("justify one word stays at start", "[alpha@0.0]",
                CellFormat.wrappedLinePieces("alpha", false, false, false, 20, len).toString());
        check("justify trailing spaces ignored", "[alpha@0.0, beta@16.0]",
                CellFormat.wrappedLinePieces("alpha beta   ", false, false, false, 20, len).toString());
        check("justify blank line draws nothing", "[]",
                CellFormat.wrappedLinePieces("   ", false, false, false, 20, len).toString());
        check("justify arabic middle line", "[مرحبا@0.0, بالعالم@8.0]",
                CellFormat.wrappedLinePieces("مرحبا بالعالم", false, false, false, 15, len).toString());
        check("distributed wrapped last line spreads", "[alpha@0.0, beta@16.0]",
                CellFormat.wrappedLinePieces("alpha beta", true, false, true, 20, len).toString());
        check("distributed wrapped paragraph end spreads", "[alpha@0.0, beta@16.0]",
                CellFormat.wrappedLinePieces("alpha beta\n", false, true, true, 20, len).toString());
        check("distributed wrapped single latin word by letters", "[a@0.0, b@4.0, c@8.0]",
                CellFormat.wrappedLinePieces("abc", false, false, true, 9, len).toString());
        check("distributed wrapped single arabic word stays whole", "[مرحبا@2.0]",
                CellFormat.wrappedLinePieces("مرحبا", false, false, true, 9, len).toString());
        check("distributed wrapped blank line", "[]",
                CellFormat.wrappedLinePieces("", true, false, true, 9, len).toString());
        check("long justify word kept whole", "[Supercalifragilistic@0.0]",
                CellFormat.wrappedLinePieces("Supercalifragilistic", false, false, false, 10, len).toString());
        check("long justify word beside short word not dropped", "[Supercalifragilistic@0.0, is@20.0]",
                CellFormat.wrappedLinePieces("Supercalifragilistic is", false, false, false, 10, len).toString());
        check("long distributed word keeps every letter", 20,
                CellFormat.wrappedLinePieces("Supercalifragilistic", true, false, true, 10, len).size());
        java.util.List<CellFormat.Piece> longPieces = CellFormat.wrappedLinePieces("Supercalifragilistic", true, false, true, 10, len);
        check("long distributed word keeps its width", 20.0,
                longPieces.get(longPieces.size() - 1).start + 1.0);
        check("long arabic distributed word not dropped", "[مرحبا@0.0]",
                CellFormat.wrappedLinePieces("مرحبا", false, false, true, 2, len).toString());

        // Round 7: typed currency and percent values keep the cell's format; mixed Arabic and Latin lines.
        check("currency typed before number", 12.5, CellFormat.parseNumber("€12.50"));
        check("currency typed after number", 12.5, CellFormat.parseNumber("12.50 €"));
        check("currency code after number", 12.0, CellFormat.parseNumber("12 ر.س."));
        check("currency code before number", 12.0, CellFormat.parseNumber("SAR 12"));
        check("currency minus before sign", -5.0, CellFormat.parseNumber("-€5"));
        check("currency sign then minus", -5.0, CellFormat.parseNumber("$-5"));
        check("currency alone is not a number", null, CellFormat.parseNumber("€"));
        check("word with currency is not a number", null, CellFormat.parseNumber("abc €"));
        check("currency mark found", true, CellFormat.hasCurrencyMark("€1"));
        check("no currency mark in plain number", false, CellFormat.hasCurrencyMark("1,5"));
        check("arabic percent sign", 0.15, CellFormat.parseNumber("15٪"));

        Workbook money = Workbook.load(data);
        Workbook.Sheet ms = money.sheets.get(0);
        // A currency-formatted style added to the workbook in memory (the sample has none).
        java.lang.reflect.Field stylesField = Workbook.class.getDeclaredField("styles");
        stylesField.setAccessible(true);
        @SuppressWarnings("unchecked")
        List<Workbook.Style> styleList = (List<Workbook.Style>) stylesField.get(money);
        Workbook.Style euro = new Workbook.Style();
        euro.numFmtCode = "[$€-2] #,##0.00";
        styleList.add(euro);
        int euroIdx = styleList.size() - 1;
        Workbook.Cell priceCell = new Workbook.Cell(30, 0);
        priceCell.styleIdx = euroIdx;
        ms.cells.put(Workbook.key(30, 0), priceCell);
        check("currency typed into currency cell", null, money.setValue(ms, 30, 0, "€12.50"));
        check("currency typed is number", Workbook.T_NUM, ms.cell(30, 0).type);
        check("currency typed value", 12.5, ms.cell(30, 0).num);
        check("currency typed shows in cell format", "€ 12.50", money.displayText(ms.cell(30, 0)));
        check("currency typed after number shows in cell format", "€ 7.00", (money.setValue(ms, 30, 0, "7 €") == null) ? money.displayText(ms.cell(30, 0)) : "error");
        Workbook.Cell plainCell = ms.cell(1, 0);
        check("general cell keeps typed currency as text", null, money.setValue(ms, 1, 0, "€12.50"));
        check("general cell currency stays text", Workbook.T_STR, ms.cell(1, 0).type);
        check("general cell shows typed currency", "€12.50", money.displayText(ms.cell(1, 0)));
        check("general cell plain number still number", null, money.setValue(ms, 31, 0, "12.50"));
        check("general cell plain number type", Workbook.T_NUM, ms.cell(31, 0).type);
        check("percent cell typed 30 means 30 percent", null, money.setValue(ms, 4, 0, "30"));
        check("percent cell typed 30 shows 30%", "30%", money.displayText(ms.cell(4, 0)));
        check("percent cell typed 0.3 shows 30%", null, money.setValue(ms, 4, 0, "0.3"));
        check("percent cell typed 0.3 shows 30%", "30%", money.displayText(ms.cell(4, 0)));
        check("percent cell typed 50% shows 50%", null, money.setValue(ms, 4, 0, "50%"));
        check("percent cell typed 50% shows 50%", "50%", money.displayText(ms.cell(4, 0)));
        check("percent cell typed arabic 15 shows 15%", null, money.setValue(ms, 4, 0, "١٥٪"));
        check("percent cell typed arabic 15 shows 15%", "15%", money.displayText(ms.cell(4, 0)));
        check("percent cell keeps format code", "0%", money.styleOf(ms.cell(4, 0)).numFmtCode);
        // Round 12: a cell formatted as Text keeps typed digits as text, so leading zeros stay.
        Workbook.Style textFmt = new Workbook.Style();
        textFmt.numFmtCode = "@";
        styleList.add(textFmt);
        Workbook.Cell codeCell = new Workbook.Cell(32, 0);
        codeCell.styleIdx = styleList.size() - 1;
        ms.cells.put(Workbook.key(32, 0), codeCell);
        check("text format cell typed digits stay text", null, money.setValue(ms, 32, 0, "0042"));
        check("text format cell type", Workbook.T_STR, ms.cell(32, 0).type);
        check("text format cell shows leading zero", "0042", money.displayText(ms.cell(32, 0)));
        check("text format cell edit text", "0042", money.editText(ms.cell(32, 0)));
        check("general cell still makes 0042 a number", null, money.setValue(ms, 33, 0, "0042"));
        check("general cell 0042 is number", Workbook.T_NUM, ms.cell(33, 0).type);
        byte[] moneyBytes = money.toBytes();
        Workbook moneyText = Workbook.load(moneyBytes);
        check("reload text format keeps leading zero", "0042", moneyText.displayText(moneyText.sheets.get(0).cell(32, 0)));
        check("reload general cell shows 42", "42", moneyText.displayText(moneyText.sheets.get(0).cell(33, 0)));
        Workbook moneyRe = Workbook.load(moneyBytes);
        check("reload percent shows 15%", "15%", moneyRe.displayText(moneyRe.sheets.get(0).cell(4, 0)));
        check("reload general currency text", "€12.50", moneyRe.displayText(moneyRe.sheets.get(0).cell(1, 0)));

        // Mixed Arabic words with Latin numbers on one line: order is kept and the spread ends at the far edge.
        java.util.function.ToDoubleFunction<String> mlen = t -> t.length();
        List<CellFormat.Piece> mixJ = CellFormat.wrappedLinePieces("مرحبا 2026 بالعالم", false, false, false, 20, mlen);
        check("mixed justify order", "[مرحبا@0.0, 2026@7.0, بالعالم@13.0]", mixJ.toString());
        check("mixed justify reaches far edge", 20.0, mixJ.get(2).start + mlen.applyAsDouble(mixJ.get(2).text));
        check("mixed justify number stays whole", "2026", mixJ.get(1).text);
        List<CellFormat.Piece> mixD = CellFormat.wrappedLinePieces("abc 123 مرحبا", true, false, true, 20, mlen);
        check("mixed distributed order", "[abc@0.0, 123@7.5, مرحبا@15.0]", mixD.toString());
        check("mixed distributed reaches far edge", 20.0, mixD.get(2).start + mlen.applyAsDouble(mixD.get(2).text));
        check("mixed distributed number units", "3", "" + CellFormat.distributedUnits("مرحبا 2026 بالعالم").size());
        check("mixed single token stays whole", "[مرحبا2026]", CellFormat.distributedUnits("مرحبا2026").toString());
        check("mixed justify ltr-first keeps order", "[Sales@0.0, 2026@7.5, مبيعات@14.0]",
                CellFormat.wrappedLinePieces("Sales 2026 مبيعات", false, false, false, 20, mlen).toString());

        // Round 8: a saved copy written to disk opens again with the typed Arabic text and percent in place.
        Workbook disk = Workbook.load(data);
        Workbook.Sheet dk = disk.sheets.get(0);
        check("disk text typed", null, disk.setValue(dk, 0, 1, "نص عربي"));
        check("disk percent typed", null, disk.setValue(dk, 4, 0, "١٥٪"));
        check("disk percent typed 15 shows", "15%", disk.displayText(dk.cell(4, 0)));
        java.io.File diskFile = java.io.File.createTempFile("excel-copy", ".xlsx");
        try (FileOutputStream fo = new FileOutputStream(diskFile)) {
            fo.write(disk.toBytes());
        }
        Workbook reopened = Workbook.load(Files.readAllBytes(diskFile.toPath()));
        Workbook.Sheet rk = reopened.sheets.get(0);
        check("reopened file arabic text", "نص عربي", reopened.displayText(rk.cell(0, 1)));
        check("reopened file arabic text is text", Workbook.T_STR, rk.cell(0, 1).type);
        check("reopened file percent value", 0.15, rk.cell(4, 0).num);
        check("reopened file percent shows", "15%", reopened.displayText(rk.cell(4, 0)));
        check("reopened file percent edit text", "15%", reopened.editText(rk.cell(4, 0)));
        check("reopened file currency edit text", "€12.50", moneyRe.editText(moneyRe.sheets.get(0).cell(1, 0)));
        check("reopened file currency reads back", 12.5, CellFormat.parseNumber(moneyRe.editText(moneyRe.sheets.get(0).cell(1, 0))));
        check("percent edit text unchanged by save", false, reopened.needsSave(rk, 4, 0, "15%"));
        check("percent edit typed 15 is saved", true, reopened.needsSave(rk, 4, 0, "15"));
        check("style copy keeps bold", true, disk.styleOf(dk.cell(5, 0)).copy().bold);
        check("reopened file keeps other sheet", "English text", reopened.displayText(reopened.sheets.get(1).cell(0, 0)));
        diskFile.delete();

        // Round 9: the original bytes stay as they were after edits and saves; the save goes to a separate file.
        byte[] before = data.clone();
        Workbook guard = Workbook.load(data);
        guard.setValue(guard.sheets.get(0), 0, 1, "حفظ آخر");
        guard.toBytes();
        check("original array unchanged after save", true, Arrays.equals(before, data));
        check("original file on disk unchanged", true, Arrays.equals(before, Files.readAllBytes(new File(sample).toPath())));
        check("save target is not the original", false,
                new File(outPath).getCanonicalPath().equals(new File(sample).getCanonicalPath()));
        check("saved copy differs from original", false, Arrays.equals(before, saved));

        // Round 10: a combining mark stays with the letter it belongs to in distributed text.
        check("distributed combining mark kept with letter", "[c, a, f, e\u0301]",
                CellFormat.distributedUnits("cafe\u0301").toString());
        check("distributed combining mark piece count", 4,
                CellFormat.wrappedLinePieces("cafe\u0301", true, false, true, 10, len).size());
        check("distributed fragment with hyphen keeps every letter", 9,
                CellFormat.wrappedLinePieces("Supercal-", false, false, true, 10, len).size());

        // Round 11: every letter of a long word split across wrapped lines is still drawn, in order.
        String fragLetters = "";
        for (CellFormat.Piece pc : CellFormat.wrappedLinePieces("Supercalif", false, false, true, 10, len)) fragLetters += pc.text;
        check("distributed fragment letters in order", "Supercalif", fragLetters);
        check("justify fragment stays whole", "[Supercalif@0.0]",
                CellFormat.wrappedLinePieces("Supercalif", false, false, false, 10, len).toString());
        check("justify last fragment stays whole", "[ragilistic@0.0]",
                CellFormat.wrappedLinePieces("ragilistic", true, false, false, 10, len).toString());

        System.out.println("passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
