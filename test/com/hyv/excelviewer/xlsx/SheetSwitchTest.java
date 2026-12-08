package com.hyv.excelviewer.xlsx;

import java.io.File;
import java.nio.file.Files;

/**
 * Host-JVM test for switching sheets at the engine level. Each sheet keeps its own values and its own hidden rows,
 * and a change on one sheet does not show on the other. Run with test.sh; the argument is the test-data/standard folder.
 */
public final class SheetSwitchTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    public static void main(String[] args) throws Exception {
        File dir = new File(args.length > 0 ? args[0] : "test-data/standard");
        Workbook wb = Workbook.load(Files.readAllBytes(new File(dir, "two_sheets_hidden.xlsx").toPath()));
        check("two sheets", 2, wb.sheets.size());
        Workbook.Sheet alpha = wb.sheets.get(0), beta = wb.sheets.get(1);

        // Values as each sheet holds them.
        check("Alpha A1", "ألف", alpha.cell(0, 0).text);
        check("Alpha B2", 10.0, alpha.cell(1, 1).num);
        check("Beta A1", "باء", beta.cell(0, 0).text);
        check("Beta C1", 5.0, beta.cell(0, 2).num);
        check("Alpha has no value of Beta", null, alpha.cell(0, 2));
        check("Beta has no value of Alpha", null, beta.cell(1, 1));

        // Hidden rows as each sheet holds them: Alpha hides row 2, Beta hides its zero-height row 3.
        check("Alpha row 2 hidden", true, alpha.isRowHidden(1));
        check("Alpha row 3 shown", false, alpha.isRowHidden(2));
        check("Beta row 2 shown", false, beta.isRowHidden(1));
        check("Beta zero-height row 3 hidden", true, beta.isRowHidden(2));
        check("Beta row 2 is not hidden by Alpha", false, beta.isRowHidden(1));

        // A change on Beta stays on Beta, and Beta's hidden row stays hidden.
        check("set on Beta", null, wb.setValue(beta, 0, 3, "9"));
        check("Beta D1 is 9", 9.0, beta.cell(0, 3).num);
        check("Alpha D1 untouched", null, alpha.cell(0, 3));
        check("Alpha B2 untouched", 10.0, alpha.cell(1, 1).num);
        check("Beta zero-height row still hidden after edit", true, beta.isRowHidden(2));
        check("Alpha hidden row still hidden after edit", true, alpha.isRowHidden(1));

        // A change on Alpha stays on Alpha.
        check("set on Alpha", null, wb.setValue(alpha, 2, 0, "جديد"));
        check("Alpha A3 is the new text", "جديد", alpha.cell(2, 0).text);
        check("Beta A3 untouched", "صف بارتفاع صفر", beta.cell(2, 0).text);
        check("Beta D1 still 9", 9.0, beta.cell(0, 3).num);

        System.out.println("sheet switch passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
