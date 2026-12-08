package com.hyv.excelviewer.xlsx;

/**
 * Host-JVM test for reading defined names. A name counts only when it points at one rectangle of one sheet;
 * anything else (whole columns, formulas, lists of areas, errors) is left out. Run with test.sh.
 */
public final class NamedRangeTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static String where(Workbook.Name n) {
        if (n == null) return null;
        return n.sheet + " " + n.r1 + "," + n.c1 + " " + n.r2 + "," + n.c2;
    }

    public static void main(String[] args) {
        check("block", "Sheet1 0,0 4,2", where(Workbook.parseName("Totals", null, "Sheet1!$A$1:$C$5")));
        check("single cell", "Sheet1 1,1 1,1", where(Workbook.parseName("One", null, "Sheet1!$B$2")));
        check("quoted sheet", "My sheet 1,1 1,1", where(Workbook.parseName("Q", null, "'My sheet'!$B$2")));
        check("doubled quote", "It's 0,0 0,0", where(Workbook.parseName("D", null, "'It''s'!$A$1")));
        check("corners swapped", "Sheet1 0,0 4,2", where(Workbook.parseName("S", null, "Sheet1!$C$5:$A$1")));
        check("unquoted without $", "Data 2,0 3,0", where(Workbook.parseName("N", null, "Data!A3:A4")));
        check("scope kept", "Sales", Workbook.parseName("L", "Sales", "Sheet1!$A$1").scope);
        check("workbook scope", null, Workbook.parseName("W", null, "Sheet1!$A$1").scope);
        check("address block", "A1:C5", Workbook.parseName("A", null, "Sheet1!$A$1:$C$5").address());
        check("address cell", "B2", Workbook.parseName("B", null, "Sheet1!$B$2").address());

        check("whole column", null, Workbook.parseName("C", null, "Sheet1!$A:$A"));
        check("formula", null, Workbook.parseName("F", null, "SUM(Sheet1!$A$1:$A$2)"));
        check("list of areas", null, Workbook.parseName("M", null, "Sheet1!$A$1,Sheet1!$B$2"));
        check("error", null, Workbook.parseName("E", null, "#REF!"));
        check("no sheet part", null, Workbook.parseName("P", null, "$A$1"));
        check("empty name", null, Workbook.parseName("", null, "Sheet1!$A$1"));
        check("null refers", null, Workbook.parseName("Z", null, null));

        System.out.println("NamedRangeTest: " + passes + " passed, " + failures + " failed");
        if (failures > 0) System.exit(1);
    }
}
