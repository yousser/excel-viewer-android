package com.hyv.excelviewer;

import java.util.Arrays;

/** Host-JVM tests for the selection, fill and copy rules: rectangles, whole rows and columns, series and formula shifts. Run with test.sh. */
public final class SelectionEditTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static String rectText(int[] r) { return r == null ? "null" : Arrays.toString(r); }

    static String seriesText(Object[] v) {
        StringBuilder sb = new StringBuilder();
        for (Object o : v) sb.append(o == null ? "_" : o instanceof Double ? trim((Double) o) : "'" + o + "'").append(' ');
        return sb.toString().trim();
    }

    static String trim(double d) {
        return d == Math.rint(d) ? String.valueOf((long) d) : String.valueOf(d);
    }

    public static void main(String[] args) {
        // Rectangles come out top-left first, from any two corners.
        check("rect from bottom-right corner", "[1, 2, 3, 4]", rectText(SelectionEdit.rect(3, 4, 1, 2)));
        check("rect single cell", "[5, 5, 5, 5]", rectText(SelectionEdit.rect(5, 5, 5, 5)));
        check("whole column", "[0, 2, 99, 2]", rectText(SelectionEdit.wholeColumn(2, 100)));
        check("whole row", "[7, 0, 7, 25]", rectText(SelectionEdit.wholeRow(7, 26)));
        check("whole column of an empty grid", "[0, 0, 0, 0]", rectText(SelectionEdit.wholeColumn(0, 0)));
        check("cell count", 6L, SelectionEdit.cellCount(SelectionEdit.rect(0, 0, 1, 2)));
        check("fits the limit", true, SelectionEdit.fits(SelectionEdit.rect(0, 0, 99, 199), 20000));
        check("too big for the limit", false, SelectionEdit.fits(SelectionEdit.rect(0, 0, 999, 999), 20000));

        // Fill area: the rows under the selection up to the finger; nothing when the finger is not below it.
        int[] sel = SelectionEdit.rect(2, 1, 4, 3);
        check("fill area down", "[5, 1, 8, 3]", rectText(SelectionEdit.fillArea(sel, 8)));
        check("fill area one row", "[5, 1, 5, 3]", rectText(SelectionEdit.fillArea(sel, 5)));
        check("finger inside the selection fills nothing", null, SelectionEdit.fillArea(sel, 4));
        check("finger above fills nothing", null, SelectionEdit.fillArea(sel, 0));
        check("finger past the last row fills nothing", null, SelectionEdit.fillArea(sel, SelectionEdit.MAX_ROWS));

        // Values: one number repeats, a simple number pattern continues, anything else repeats the last value.
        check("one number repeats", "5 5 5", seriesText(SelectionEdit.fillSeries(new Object[]{5.0}, 3)));
        check("one text repeats", "'abc' 'abc'", seriesText(SelectionEdit.fillSeries(new Object[]{"abc"}, 2)));
        check("counting up continues", "4 5 6", seriesText(SelectionEdit.fillSeries(new Object[]{1.0, 2.0, 3.0}, 3)));
        check("step of two continues", "5 7", seriesText(SelectionEdit.fillSeries(new Object[]{1.0, 3.0}, 2)));
        check("counting down continues", "4 2 0", seriesText(SelectionEdit.fillSeries(new Object[]{10.0, 8.0, 6.0}, 3)));
        check("uneven numbers repeat the last", "7 7", seriesText(SelectionEdit.fillSeries(new Object[]{1.0, 2.0, 7.0}, 2)));
        check("text after numbers repeats the last", "'x' 'x'", seriesText(SelectionEdit.fillSeries(new Object[]{2.0, 5.0, "x"}, 2)));
        check("blank last repeats blank", "_ _", seriesText(SelectionEdit.fillSeries(new Object[]{1.0, 2.0, null}, 2)));
        check("no rows to fill", 0, SelectionEdit.fillSeries(new Object[]{1.0}, 0).length);
        check("decimal step stays clean", "0.3 0.4", seriesText(SelectionEdit.fillSeries(new Object[]{0.1, 0.2}, 2)));

        // Formula shifts: relative references move with the offset, $ references stay.
        check("plain references move", "A2+B3", SelectionEdit.shiftFormula("A1+B2", 1, 0));
        check("column locked, row moves", "$A2", SelectionEdit.shiftFormula("$A1", 1, 0));
        check("row locked, column moves", "C$1", SelectionEdit.shiftFormula("A$1", 0, 2));
        check("both locked stay", "$A$1", SelectionEdit.shiftFormula("$A$1", 5, 5));
        check("range moves both ends", "SUM(A3:A5)", SelectionEdit.shiftFormula("SUM(A1:A3)", 2, 0));
        check("offset up", "A1*2", SelectionEdit.shiftFormula("A2*2", -1, 0));
        check("text literal is kept", "\"A1\"&B2", SelectionEdit.shiftFormula("\"A1\"&B1", 1, 0));
        check("doubled quote inside text", "\"a\"\"A1\"&B2", SelectionEdit.shiftFormula("\"a\"\"A1\"&B1", 1, 0));
        check("function name is not a reference", "LOG10(A2)", SelectionEdit.shiftFormula("LOG10(A1)", 1, 0));
        check("function with a cell", "ROUND(A2,2)", SelectionEdit.shiftFormula("ROUND(A1,2)", 1, 0));
        check("column offset on a plain reference", "D1", SelectionEdit.shiftFormula("B1", 0, 2));
        check("two letter column", "AB10", SelectionEdit.shiftFormula("AA9", 1, 1));
        check("no move is the same text", "A1+B2", SelectionEdit.shiftFormula("A1+B2", 0, 0));

        // Unsafe shifts are refused: another sheet, a table, a whole column or row, or a reference off the sheet.
        check("other sheet refused", null, SelectionEdit.shiftFormula("Sheet2!A1", 1, 0));
        check("quoted other sheet refused", null, SelectionEdit.shiftFormula("'Q1 data'!A1+1", 1, 0));
        check("table reference refused", null, SelectionEdit.shiftFormula("Table1[Col]", 1, 0));
        check("whole column refused", null, SelectionEdit.shiftFormula("SUM(A:A)", 1, 0));
        check("whole column with $ refused", null, SelectionEdit.shiftFormula("SUM($B:$C)", 1, 0));
        check("whole row refused", null, SelectionEdit.shiftFormula("SUM(1:1)", 1, 0));
        check("error literal refused", null, SelectionEdit.shiftFormula("#REF!+1", 1, 0));
        check("move above row 1 refused", null, SelectionEdit.shiftFormula("A1", -1, 0));
        check("move left of column A refused", null, SelectionEdit.shiftFormula("A1", 0, -1));
        check("move past the last row refused", null, SelectionEdit.shiftFormula("A1", SelectionEdit.MAX_ROWS, 0));
        check("empty formula refused", null, SelectionEdit.shiftFormula("", 1, 0));
        check("missing formula refused", null, SelectionEdit.shiftFormula(null, 1, 0));
        check("copyable plain formula", true, SelectionEdit.copyable("A1*B1"));
        check("not copyable with a table", false, SelectionEdit.copyable("Table1[Col]"));

        // Column letters from their name.
        check("letters A", 0, SelectionEdit.colIndex("A"));
        check("letters Z", 25, SelectionEdit.colIndex("Z"));
        check("letters AA", 26, SelectionEdit.colIndex("AA"));
        check("letters bad", -1, SelectionEdit.colIndex("A1"));

        System.out.println("SelectionEditTest: " + passes + " passed, " + failures + " failed");
        if (failures > 0) System.exit(1);
    }
}
