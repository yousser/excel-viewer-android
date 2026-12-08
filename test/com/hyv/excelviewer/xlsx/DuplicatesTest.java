package com.hyv.excelviewer.xlsx;

/**
 * Checks the duplicate finder: header never counts, case and spaces at the ends do not matter, blanks never count,
 * numbers compare by what they show, and nothing in the sheet changes. Run with test.sh.
 */
public final class DuplicatesTest {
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
        sh.name = "Sheet1";
        wb.sheets.add(sh);

        text(sh, 0, 0, "Ali");      // header: never marked, never the first value
        text(sh, 1, 0, "Ali");      // first data value: kept
        text(sh, 2, 0, " ali ");    // same value once trimmed and lower-cased: marked
        text(sh, 3, 0, "Sara");     // kept
        text(sh, 5, 0, "ALI");      // marked; row 4 is blank and is not counted
        text(sh, 6, 1, "other");    // another column does not matter here

        boolean[] m = Duplicates.repeats(wb, sh, 0);
        check(!m[0], "header is never marked");
        check(!m[1], "first value is kept");
        check(m[2], "trimmed, lower-case repeat is marked");
        check(!m[3], "different value is kept");
        check(!m[4], "blank cell is not marked");
        check(m[5], "upper-case repeat is marked");
        check(Duplicates.count(m) == 2, "two repeats counted");

        // Numbers compare by what they show.
        Workbook.Sheet nums = new Workbook.Sheet();
        nums.name = "Nums";
        num(nums, 1, 0, 7);
        num(nums, 2, 0, 7);
        num(nums, 3, 0, 8);
        boolean[] n = Duplicates.repeats(wb, nums, 0);
        check(!n[1] && n[2] && !n[3], "equal numbers repeat, others do not");

        // A column with no values, and a missing sheet, give nothing.
        check(Duplicates.count(Duplicates.repeats(wb, sh, 9)) == 0, "empty column has no repeats");
        check(Duplicates.count(Duplicates.repeats(wb, null, 0)) == 0, "no sheet has no repeats");

        // Nothing in the sheet is changed.
        check(sh.cells.size() == 6, "the sheet keeps its cells");
        check("ALI".equals(sh.cells.get(Workbook.key(5, 0)).text), "the sheet keeps its text");

        System.out.println("DuplicatesTest: " + failed + " failed");
        if (failed > 0) System.exit(1);
    }
}
