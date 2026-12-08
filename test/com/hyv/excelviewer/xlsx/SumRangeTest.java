package com.hyv.excelviewer.xlsx;

/** Checks the total of a marked range: numbers only, inside the range, corners in any order, nothing written. */
public final class SumRangeTest {

    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAIL: " + what);
        }
    }

    private static void put(Workbook.Sheet sh, int r, int c, int type, double num, String text, String formula) {
        Workbook.Cell cell = new Workbook.Cell(r, c);
        cell.type = type;
        cell.num = num;
        cell.text = text;
        cell.formula = formula;
        sh.cells.put(Workbook.key(r, c), cell);
    }

    public static void main(String[] args) {
        Workbook.Sheet sh = new Workbook.Sheet();
        put(sh, 0, 0, Workbook.T_NUM, 1, null, null);
        put(sh, 1, 0, Workbook.T_NUM, 2, null, null);
        put(sh, 2, 0, Workbook.T_NUM, 3.5, null, null);
        put(sh, 3, 0, Workbook.T_STR, 0, "نص", null);          // text is left out
        put(sh, 4, 0, Workbook.T_ERR, 0, "#DIV/0!", null);     // error is left out
        put(sh, 5, 0, Workbook.T_NUM, 100, null, null);        // outside the range below
        put(sh, 0, 1, Workbook.T_NUM, 10, null, null);         // outside the column below
        put(sh, 1, 1, Workbook.T_NUM, 4, null, "B1*2");        // formula with a cached value counts

        double[] s = Workbook.sumRange(sh, 0, 0, 4, 0);
        check(s[0] == 6.5, "sum of the column is 6.5, got " + s[0]);
        check(s[1] == 3, "three numbers are counted, got " + s[1]);

        double[] back = Workbook.sumRange(sh, 4, 0, 0, 0);
        check(back[0] == 6.5 && back[1] == 3, "corners in any order give the same sum");

        double[] wide = Workbook.sumRange(sh, 0, 0, 1, 1);
        check(wide[0] == 1 + 2 + 10 + 4 && wide[1] == 4, "a block of two columns adds up, got " + wide[0]);

        double[] empty = Workbook.sumRange(sh, 20, 20, 25, 25);
        check(empty[0] == 0 && empty[1] == 0, "a blank block gives zero");

        double[] none = Workbook.sumRange(null, 0, 0, 1, 1);
        check(none[0] == 0 && none[1] == 0, "no sheet gives zero");

        check(sh.cells.size() == 8, "the sheet is not changed by a sum");

        System.out.println("SumRangeTest: " + failed + " failed");
        if (failed > 0) System.exit(1);
    }
}
