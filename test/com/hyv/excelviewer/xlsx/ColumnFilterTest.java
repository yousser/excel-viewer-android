package com.hyv.excelviewer.xlsx;

import java.util.Arrays;
import java.util.List;

/** Checks the one-column filter: header kept, values exact after trimming, blanks never offered, nothing written. */
public final class ColumnFilterTest {

    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAIL: " + what);
        }
    }

    private static void text(Workbook.Sheet sh, int r, int c, String s) {
        Workbook.Cell cell = new Workbook.Cell(r, c);
        cell.type = Workbook.T_STR;
        cell.text = s;
        sh.cells.put(Workbook.key(r, c), cell);
    }

    private static void num(Workbook.Sheet sh, int r, int c, double v) {
        Workbook.Cell cell = new Workbook.Cell(r, c);
        cell.type = Workbook.T_NUM;
        cell.num = v;
        sh.cells.put(Workbook.key(r, c), cell);
    }

    public static void main(String[] args) {
        Workbook wb = new Workbook();
        Workbook.Sheet sh = new Workbook.Sheet();
        text(sh, 0, 0, "المدينة");
        text(sh, 0, 1, "الاسم");
        text(sh, 1, 0, "جدة");
        text(sh, 1, 1, "أحمد");
        text(sh, 2, 0, "الرياض");
        text(sh, 2, 1, "سارة");
        text(sh, 3, 1, "خالد");           // blank city: never offered, never shown for a city
        text(sh, 4, 0, "جدة ");           // trailing space: same value as جدة
        text(sh, 5, 0, "الدمام");
        text(sh, 6, 1, "منى");            // blank city again
        int before = sh.cells.size();

        // Header names.
        check(ColumnFilter.headerName(wb, sh, 0).equals("المدينة"), "header name is the header text");
        check(ColumnFilter.headerName(wb, sh, 2).equals("عمود " + Workbook.colName(2)),
                "blank header falls back to the column letter");

        // Values: distinct, in top-to-bottom order, blanks left out, trimmed.
        List<String> vals = ColumnFilter.values(wb, sh, 0);
        check(vals.equals(Arrays.asList("جدة", "الرياض", "الدمام")), "city values are distinct, ordered and trimmed, got " + vals);
        List<String> names = ColumnFilter.values(wb, sh, 1);
        check(names.equals(Arrays.asList("أحمد", "سارة", "خالد", "منى")), "name values skip blanks, got " + names);
        check(ColumnFilter.values(wb, sh, 5).isEmpty(), "an empty column offers no values");
        check(ColumnFilter.values(wb, null, 0).isEmpty(), "no sheet offers no values");

        // No filter: nothing hidden.
        boolean[] none = ColumnFilter.hiddenRows(wb, sh, 0, null, 8);
        boolean anyNone = false;
        for (boolean h : none) anyNone |= h;
        check(none.length == 8 && !anyNone, "no value means no row is hidden");

        // Filter on جدة: header and both جدة rows (one with a trailing space) stay, the rest hide.
        boolean[] jed = ColumnFilter.hiddenRows(wb, sh, 0, "جدة", 8);
        check(!jed[0], "header is never hidden");
        check(!jed[1], "matching row stays");
        check(jed[2] && jed[3] && jed[5] && jed[6] && jed[7], "other rows and blank rows are hidden");
        check(!jed[4], "a value with a trailing space still matches");
        check(ColumnFilter.countShownDataRows(jed) == 2, "two data rows show, got " + ColumnFilter.countShownDataRows(jed));

        // The value passed in may carry spaces too.
        boolean[] padded = ColumnFilter.hiddenRows(wb, sh, 0, "  الرياض  ", 8);
        check(!padded[2] && ColumnFilter.countShownDataRows(padded) == 1, "padded value matches its own row");

        // A value not in the column hides every data row.
        boolean[] miss = ColumnFilter.hiddenRows(wb, sh, 0, "مكة", 8);
        check(ColumnFilter.countShownDataRows(miss) == 0 && !miss[0], "a missing value shows no data rows");

        // A grid shorter than the sheet is safe.
        boolean[] short4 = ColumnFilter.hiddenRows(wb, sh, 0, "الدمام", 4);
        check(short4.length == 4 && !short4[0] && short4[1] && ColumnFilter.countShownDataRows(short4) == 0,
                "cells past the grid are ignored");

        // Degenerate inputs.
        check(ColumnFilter.hiddenRows(wb, null, 0, "جدة", 3).length == 3, "no sheet keeps the array size");
        check(ColumnFilter.hiddenRows(wb, sh, 0, "جدة", 0).length == 0, "zero rows gives an empty array");
        check(ColumnFilter.countShownDataRows(null) == 0, "no flags counts zero");

        // Columns: every column up to the last used one.
        sh.maxCol = 2;
        List<Integer> cols = ColumnFilter.columns(sh);
        check(cols.equals(Arrays.asList(0, 1, 2)), "columns run from 0 to the last used column, got " + cols);
        check(ColumnFilter.columns(null).isEmpty(), "no sheet has no columns");

        // The value list is capped.
        Workbook.Sheet big = new Workbook.Sheet();
        for (int r = 1; r <= ColumnFilter.MAX_VALUES + 5; r++) text(big, r, 0, "v" + r);
        check(ColumnFilter.values(wb, big, 0).size() == ColumnFilter.MAX_VALUES, "values are capped at the maximum");

        // A number cell shows its text too.
        Workbook.Sheet nums = new Workbook.Sheet();
        num(nums, 1, 0, 7);
        num(nums, 2, 0, 7);
        boolean[] seven = ColumnFilter.hiddenRows(wb, nums, 0, ColumnFilter.shownText(wb, nums.cell(1, 0)), 3);
        check(!seven[1] && !seven[2] && !seven[0], "number cells match on what they show");

        // Nothing in the file is changed by filtering.
        check(sh.cells.size() == before, "the sheet is not changed by the filter");

        System.out.println("ColumnFilterTest: " + failed + " failed");
        if (failed > 0) System.exit(1);
    }
}
