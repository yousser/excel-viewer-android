package com.hyv.excelviewer.xlsx;

import java.util.List;

/** Checks the screen-only pivot: labels, row counts, sums and averages, the blank label and the header row. Changes nothing. */
public final class SheetPivotTest {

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

    private static void text(Workbook.Sheet sh, int r, int c, String s) {
        put(sh, r, c, Workbook.T_STR, 0, s);
    }

    private static void number(Workbook.Sheet sh, int r, int c, double v) {
        put(sh, r, c, Workbook.T_NUM, v, null);
    }

    private static SheetPivot.Group find(List<SheetPivot.Group> groups, String label) {
        for (SheetPivot.Group g : groups) if (g.label.equals(label)) return g;
        return null;
    }

    public static void main(String[] args) {
        Workbook.Sheet sh = new Workbook.Sheet();
        text(sh, 0, 0, "نوع");          // header row: never a line of the pivot
        text(sh, 0, 1, "مبلغ");
        text(sh, 1, 0, "شاي");
        number(sh, 1, 1, 2);
        text(sh, 2, 0, "قهوة");
        number(sh, 2, 1, 5);
        text(sh, 3, 0, " شاي ");        // spaces around a label do not split it
        number(sh, 3, 1, 3);
        text(sh, 4, 0, "شاي");
        text(sh, 4, 1, "5");            // a figure written as text is left out of the sums
        number(sh, 5, 1, 7);            // an empty label is the blank line
        text(sh, 6, 0, "قهوة");
        number(sh, 6, 1, Double.NaN);   // not a real number, left out

        List<SheetPivot.Group> groups = SheetPivot.build(sh, 0, 0, 6, 1);
        check(groups.size() == 3, "three lines: tea, coffee, blank; got " + groups.size());
        check(find(groups, "نوع") == null, "the header row is not a line");

        SheetPivot.Group tea = find(groups, "شاي");
        check(tea != null, "tea line exists");
        if (tea != null) {
            check(tea.rows == 3, "tea has three rows, got " + tea.rows);
            check(tea.numbers == 2, "tea has two numbers, got " + tea.numbers);
            check(tea.sum == 5.0, "tea sum is 5, got " + tea.sum);
            check(tea.average() != null && tea.average() == 2.5, "tea average is 2.5");
        }

        SheetPivot.Group coffee = find(groups, "قهوة");
        check(coffee != null && coffee.rows == 2 && coffee.numbers == 1 && coffee.sum == 5.0,
                "coffee: two rows, one number, sum 5");

        SheetPivot.Group blank = find(groups, SheetPivot.BLANK);
        check(blank != null && blank.rows == 0 + 1 && blank.sum == 7.0, "blank label gives its own line with sum 7");
        check(blank != null && blank.average() == 7.0, "blank average is 7");

        // Lines appear in the order the labels first appear.
        check(groups.get(0).label.equals("شاي") && groups.get(1).label.equals("قهوة"), "lines keep first-appearance order");

        SheetPivot.Group all = SheetPivot.total(groups);
        check(all.rows == 6 && all.numbers == 4 && all.sum == 2 + 5 + 3 + 7, "total rows 6, numbers 4, sum 17");

        // A corner pair in the other order gives the same lines.
        List<SheetPivot.Group> reversed = SheetPivot.build(sh, 6, 1, 0, 0);
        check(reversed.size() == groups.size() && reversed.get(0).sum == groups.get(0).sum,
                "reversed corners give the same lines");

        // A single column only counts rows: no figures.
        List<SheetPivot.Group> one = SheetPivot.build(sh, 0, 0, 3, 0);
        check(one.size() == 2 && one.get(0).numbers == 0 && one.get(0).average() == null,
                "a single column has labels and row counts, but no figures");

        // A range of only the header has no lines; a missing sheet gives none.
        check(SheetPivot.build(sh, 0, 0, 0, 1).isEmpty(), "header-only range gives no lines");
        check(SheetPivot.build(null, 0, 0, 6, 1).isEmpty(), "missing sheet gives no lines");

        System.out.println("SheetPivotTest: " + failed + " failed");
        if (failed > 0) System.exit(1);
    }
}
