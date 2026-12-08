package com.hyv.excelviewer.xlsx;

/** Checks the screen-only range figures, the bar column values and the conditional row marks. Changes nothing. */
public final class RangeStatsTest {

    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAIL: " + what);
        }
    }

    private static void put(Workbook.Sheet sh, int r, int c, int type, double num, String text) {
        Workbook.Cell cell = new Workbook.Cell(r, c);
        cell.type = type;
        cell.num = num;
        cell.text = text;
        sh.cells.put(Workbook.key(r, c), cell);
    }

    public static void main(String[] args) {
        Workbook.Sheet sh = new Workbook.Sheet();
        put(sh, 0, 0, Workbook.T_NUM, 2, null);
        put(sh, 1, 0, Workbook.T_NUM, 4, null);
        put(sh, 2, 0, Workbook.T_NUM, 9, null);
        put(sh, 3, 0, Workbook.T_STR, 0, "نص");          // text is left out of every figure
        put(sh, 4, 0, Workbook.T_ERR, 0, "#DIV/0!");     // errors too
        put(sh, 0, 1, Workbook.T_NUM, 100, null);        // a column outside the range below
        put(sh, 1, 1, Workbook.T_NUM, Double.NaN, null); // not a real number, left out

        check(RangeStats.compute(sh, RangeStats.SUM, 0, 0, 4, 0) == 15.0, "sum of 2, 4, 9 is 15");
        check(RangeStats.compute(sh, RangeStats.AVERAGE, 0, 0, 4, 0) == 5.0, "average of 2, 4, 9 is 5");
        check(RangeStats.compute(sh, RangeStats.COUNT, 0, 0, 4, 0) == 3.0, "count of numbers is 3");
        check(RangeStats.compute(sh, RangeStats.MIN, 0, 0, 4, 0) == 2.0, "smallest is 2");
        check(RangeStats.compute(sh, RangeStats.MAX, 0, 0, 4, 0) == 9.0, "largest is 9");
        check(RangeStats.compute(sh, RangeStats.SUM, 4, 0, 0, 0) == 15.0, "corners in any order give the same sum");
        check(RangeStats.compute(sh, RangeStats.SUM, 0, 0, 1, 1) == 2 + 4 + 100, "two columns add up, NaN left out");

        check(RangeStats.compute(sh, RangeStats.AVERAGE, 20, 20, 25, 25) == null, "no numbers gives no average");
        check(RangeStats.compute(sh, RangeStats.MAX, 20, 20, 25, 25) == null, "no numbers gives no largest");
        check(RangeStats.compute(sh, RangeStats.COUNT, 20, 20, 25, 25) == 0.0, "no numbers counts zero");
        check(RangeStats.compute(null, RangeStats.SUM, 0, 0, 1, 1) == null, "no sheet gives no figure");

        check(RangeStats.format(15.0).equals("15"), "whole number has no decimals");
        check(RangeStats.format(10.0 / 3).equals("3.3333"), "long decimal is cut to four places");
        check(RangeStats.format(2.5).equals("2.5"), "trailing zeros are dropped");

        double[] col = RangeStats.column(sh, 0, 0, 4);
        check(col.length == 5, "one value per row");
        check(col[0] == 2 && col[1] == 4 && col[2] == 9, "numbers are read in order");
        check(Double.isNaN(col[3]) && Double.isNaN(col[4]), "text and errors are NaN");

        // Conditional marks: rows are indexed from 0 so the grid can use the array as it is.
        boolean[] gt = ConditionMark.mark(sh, 0, 0, 4, ConditionMark.GREATER, 3);
        check(gt.length == 5, "mark array runs to the last row");
        check(!gt[0] && gt[1] && gt[2] && !gt[3] && !gt[4], "greater than 3 marks rows 1 and 2 only");
        check(ConditionMark.count(gt) == 2, "two rows are marked");

        boolean[] lt = ConditionMark.mark(sh, 0, 0, 4, ConditionMark.LESS, 4);
        check(lt[0] && !lt[1] && !lt[2], "less than 4 marks row 0 only");

        boolean[] eq = ConditionMark.mark(sh, 0, 0, 4, ConditionMark.EQUAL, 4);
        check(!eq[0] && eq[1] && !eq[2] && ConditionMark.count(eq) == 1, "equal to 4 marks row 1 only");

        boolean[] part = ConditionMark.mark(sh, 0, 1, 2, ConditionMark.GREATER, 0);
        check(!part[0] && part[1] && part[2], "rows before the range are not marked");

        check(ConditionMark.count(ConditionMark.mark(sh, 0, 0, 4, ConditionMark.GREATER, 1000)) == 0,
                "nothing above a huge value");
        check(sh.cells.size() == 7, "the sheet is not changed by any figure or mark");

        System.out.println("RangeStatsTest: " + failed + " failed");
        if (failed > 0) System.exit(1);
    }
}
