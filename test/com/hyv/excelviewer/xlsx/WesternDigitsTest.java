package com.hyv.excelviewer.xlsx;

import com.hyv.excelviewer.PrintHtml;

import java.nio.file.Files;
import java.nio.file.Paths;
import java.util.Arrays;
import java.util.List;

/**
 * Host-JVM tests for the digits shown on screen and in print: normal 0 to 9 everywhere, typed Arabic-Indic digits
 * still read as numbers, and stored text is not rewritten. Takes the path of sample.xlsx. Run with test.sh.
 */
public final class WesternDigitsTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    /** True when the text has an Arabic-Indic or Persian digit. */
    static boolean hasEasternDigit(String s) {
        for (int i = 0; i < s.length(); i++) {
            char c = s.charAt(i);
            if ((c >= '٠' && c <= '٩') || (c >= '۰' && c <= '۹')) return true;
        }
        return false;
    }

    public static void main(String[] args) throws Exception {
        byte[] data = Files.readAllBytes(Paths.get(args[0]));
        Workbook wb = Workbook.load(data);
        Workbook.Sheet sh = wb.sheets.get(0);

        // Digit mapping.
        check("eastern to western", "0123456789", CellFormat.westernDigits("٠١٢٣٤٥٦٧٨٩"));
        check("persian to western", "0123456789", CellFormat.westernDigits("۰۱۲۳۴۵۶۷۸۹"));
        check("latin stays", "a1 b2", CellFormat.westernDigits("a1 b2"));
        check("null stays null", null, CellFormat.westernDigits(null));

        // A number 12345 shows as 12345 in the cell, the value bar and the search.
        wb.setValue(sh, 100, 0, "12345");
        Workbook.Cell num = sh.cell(100, 0);
        check("number cell text", "12345", wb.displayText(num));
        check("number value bar", "12345", wb.viewText(num));
        check("number cell has no eastern digits", false, hasEasternDigit(wb.displayText(num)));

        // Typed Arabic-Indic digits are still read as a number, and the number shows with normal digits.
        wb.setValue(sh, 100, 1, "١٢٣٤٥");
        Workbook.Cell typed = sh.cell(100, 1);
        check("typed arabic digits stored as number", 12345.0, typed.num);
        check("typed arabic digits shown normal", "12345", wb.displayText(typed));
        check("parse still reads arabic digit", 5.0, CellFormat.parseNumber("٥"));

        // A text cell with Arabic-Indic digits shows normal digits, keeps its stored text for editing.
        wb.setValue(sh, 101, 0, "٣٧ قطعة");
        Workbook.Cell text = sh.cell(101, 0);
        check("text cell stored as text", Workbook.T_STR, text.type);
        check("text cell shows normal digits", "37 قطعة", wb.displayText(text));
        check("text cell value bar normal digits", "37 قطعة", wb.viewText(text));
        check("text cell edit keeps stored digits", "٣٧ قطعة", wb.editText(text));
        check("stored text unchanged", "٣٧ قطعة", text.text);

        // Row and column headers: row numbers are normal digits, column titles are letters.
        check("row header 1", "1", CellFormat.headerNumber(1));
        check("row header 3", "3", CellFormat.headerNumber(3));
        check("row header 12345", "12345", CellFormat.headerNumber(12345));
        check("column header A", "A", Workbook.colName(0));
        check("column header AA", "AA", Workbook.colName(26));

        // Search finds the same text whichever digits are typed.
        check("search western finds eastern", true, CellSearch.matches("37 قطعة", "٣٧"));
        check("search eastern finds western", true, CellSearch.matches("٣٧ قطعة", "37"));
        check("search eastern finds eastern", true, CellSearch.matches("٣٧ قطعة", "٣٧"));
        check("search other number misses", false, CellSearch.matches("37 قطعة", "38"));

        // Replace changes the text in its stored form and keeps the other digits as they are stored.
        CellReplace.Change ch = CellReplace.replaceIn(wb, sh, 101, 0, "قطعة", "وحدة");
        check("replace reports change", true, ch != null);
        if (ch != null) {
            check("replace before", "٣٧ قطعة", ch.before);
            check("replace after keeps stored digits", "٣٧ وحدة", ch.after);
        }
        check("replace stored text", "٣٧ وحدة", wb.editText(sh.cell(101, 0)));
        check("replace shown text", "37 وحدة", wb.displayText(sh.cell(101, 0)));
        check("replace did not touch number", "12345", wb.displayText(sh.cell(100, 0)));

        // Print output: rows as the screen shows them, normal digits only.
        List<String> heads = Arrays.asList(Workbook.colName(0), Workbook.colName(1));
        List<List<String>> rows = Arrays.asList(
                Arrays.asList(wb.displayText(num), wb.displayText(typed)),
                Arrays.asList(wb.displayText(sh.cell(101, 0)), ""));
        String page = PrintHtml.page("اختبار", heads, rows);
        check("print has no eastern digits in table", false, hasEasternDigit(page.substring(page.indexOf("<table>"))));
        check("print shows 12345", true, page.contains("<td>12345</td>"));
        check("print shows text with normal digits", true, page.contains("37 وحدة"));

        System.out.println("western digits passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
