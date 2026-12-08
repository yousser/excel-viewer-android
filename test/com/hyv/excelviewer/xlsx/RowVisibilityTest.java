package com.hyv.excelviewer.xlsx;

import java.io.File;
import java.nio.file.Files;

/**
 * Host-JVM test for hidden and zero-height rows. A row with height 0 stays hidden, a hidden row stays hidden, and
 * with zeroHeight set in the sheet format every row the file does not list is hidden too. Run with test.sh;
 * the argument is the test-data/standard folder.
 */
public final class RowVisibilityTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static Workbook open(File dir, String name) throws Exception {
        return Workbook.load(Files.readAllBytes(new File(dir, name).toPath()));
    }

    static int visibleIn(Workbook.Sheet sh, int count) {
        int n = 0;
        for (int r = 0; r < count; r++) if (!sh.isRowHidden(r)) n++;
        return n;
    }

    public static void main(String[] args) throws Exception {
        File dir = new File(args.length > 0 ? args[0] : "test-data/standard");

        // Explicit zero height: row 3 (index 2) has height 0 and is hidden; row 5 (index 4) is hidden in the file.
        Workbook.Sheet heights = open(dir, "zero_height_rows.xlsx").sheets.get(0);
        check("zero height row keeps its 0 height", 0.0, heights.rowHeights.get(2));
        check("zero height row is hidden", true, heights.isRowHidden(2));
        check("hidden row is hidden", true, heights.isRowHidden(4));
        check("row 1 is shown", false, heights.isRowHidden(0));
        check("row 2 is shown", false, heights.isRowHidden(1));
        check("row 4 is shown", false, heights.isRowHidden(3));
        check("row past the data is shown (no zero height)", false, heights.isRowHidden(150));
        check("visible rows of first 10 (rows 3 and 5 hidden)", 8, visibleIn(heights, 10));

        // Zero height by default: only rows 1, 2 and 4 are listed in the file, every other row is hidden.
        Workbook.Sheet dflt = open(dir, "zero_height_default.xlsx").sheets.get(0);
        check("default zero height is set", true, dflt.zeroHeight);
        check("listed row 1 is shown", false, dflt.isRowHidden(0));
        check("listed row 2 is shown", false, dflt.isRowHidden(1));
        check("unlisted row 3 is hidden", true, dflt.isRowHidden(2));
        check("listed row 4 with height is shown", false, dflt.isRowHidden(3));
        check("unlisted row 5 is hidden", true, dflt.isRowHidden(4));
        check("unlisted row past the data is hidden", true, dflt.isRowHidden(500));
        check("visible rows of first 100", 3, visibleIn(dflt, 100));

        // A normal sheet hides nothing that the file does not hide: hidden rows of an earlier sample stay hidden.
        Workbook.Sheet plain = open(dir, "hidden_rows_cols.xlsx").sheets.get(0);
        check("plain sheet has no zero height", false, plain.zeroHeight);
        check("hidden row 2 in plain sheet", true, plain.isRowHidden(1));
        check("row past the data in plain sheet is shown", false, plain.isRowHidden(300));

        System.out.println("row visibility passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
