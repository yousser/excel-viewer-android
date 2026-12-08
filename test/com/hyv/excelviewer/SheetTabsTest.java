package com.hyv.excelviewer;

/**
 * Host-JVM checks for the sheet tabs: exactly one tab is marked as the shown sheet, the selected tab and the others
 * look different, a step to the next sheet wraps around, and a bad index is refused. Run with test.sh.
 */
public final class SheetTabsTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    public static void main(String[] args) {
        // Exactly one tab is selected: the shown one, for a row of three sheets.
        int count = 3, shown = 1, marked = 0;
        for (int i = 0; i < count; i++) if (SheetTabs.isSelected(i, shown)) marked++;
        check("one tab marked", 1, marked);
        check("tab 1 selected", true, SheetTabs.isSelected(1, shown));
        check("tab 0 not selected", false, SheetTabs.isSelected(0, shown));

        // The selected tab looks different from the others: colour of the text and of the marker line.
        check("text colour differs", false, SheetTabs.textColour(true) == SheetTabs.textColour(false));
        check("marker shows only when selected", false, SheetTabs.markColour(false) == SheetTabs.markColour(true));
        check("plain tab has no marker", 0x00000000, SheetTabs.markColour(false));
        check("selected marker is visible", true, (SheetTabs.markColour(true) >>> 24) == 0xFF);

        // Next sheet: steps forward and wraps from the last sheet to the first.
        check("next from first", 1, SheetTabs.next(0, count));
        check("next from middle", 2, SheetTabs.next(1, count));
        check("next wraps to first", 0, SheetTabs.next(2, count));
        check("next with one sheet", 0, SheetTabs.next(0, 1));
        check("next with no sheets", -1, SheetTabs.next(0, 0));

        // A bad index is refused; a real one is kept.
        check("valid first", 0, SheetTabs.valid(0, count));
        check("valid last", 2, SheetTabs.valid(2, count));
        check("valid past end", -1, SheetTabs.valid(3, count));
        check("valid negative", -1, SheetTabs.valid(-1, count));

        // The tab size is a thin strip.
        check("tab height is thin", true, SheetTabs.HEIGHT_DP <= 40 && SheetTabs.MARK_DP < SheetTabs.HEIGHT_DP);

        System.out.println("sheet tabs passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
