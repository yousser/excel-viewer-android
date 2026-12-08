package com.hyv.excelviewer;

/** Host-JVM tests for the grid height rule: the grid is re-measured when it is 0 or when the bars moved. Run with test.sh. */
public final class GridSizeTest {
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
        // A sheet loaded with the grid measured as 0 needs the fallback: this is the blank grid in view mode.
        check("zero height with a sheet needs fallback", true, GridSize.needsFallback(0, true));
        check("negative height with a sheet needs fallback", true, GridSize.needsFallback(-5, true));
        check("zero height without a sheet does not", false, GridSize.needsFallback(0, false));
        check("measured height needs nothing", false, GridSize.needsFallback(1200, true));

        // The bars above the grid measured after it: the bars moved, so the grid is drawn again.
        check("bars moved with a sheet remeasure", true, GridSize.needsRemeasure(900, 180, 190, true));
        check("bars unchanged do not remeasure", false, GridSize.needsRemeasure(900, 180, 180, true));
        check("bars moved without a sheet do not remeasure", false, GridSize.needsRemeasure(900, 180, 190, false));
        check("zero height with a sheet remeasures", true, GridSize.needsRemeasure(0, 180, 180, true));
        check("nothing loaded and zero height does not remeasure", false, GridSize.needsRemeasure(0, 180, 180, false));

        // The first pass has no earlier bars (-1): that counts as moved and is harmless.
        check("first pass counts as moved", true, GridSize.barsMoved(-1, 180));

        // Fallback height: the screen minus the bars and the room under the grid.
        check("fallback is screen minus bars and padding", 1436, GridSize.fallbackHeight(2000, 300, 264, 120));
        check("fallback keeps the minimum on a tiny screen", 120, GridSize.fallbackHeight(100, 300, 264, 120));
        check("fallback is never 0 with a minimum", true, GridSize.fallbackHeight(0, 5000, 5000, 1) > 0);

        // The bars are the children except the grid, so a grid with no height does not make them the whole screen.
        check("bars are the children except the grid", 600, GridSize.barsHeight(new int[]{200, 100, 0, 300}, 2));
        check("hidden children count as 0 and negatives are ignored", 300, GridSize.barsHeight(new int[]{300, 0, -1, 0}, 1));
        check("bars with no grid index sum every child", 600, GridSize.barsHeight(new int[]{200, 100, 0, 300}, -1));
        // With the grid at 0 on a 2000 px screen, 600 px of bars and 264 px of room: the grid gets the 1136 px left.
        check("fallback with measured bars leaves the room", 1136, GridSize.fallbackHeight(2000, 600, 264, 120));

        // Sweep: the fallback is above 0 whenever the minimum is, so a fallback applied once never triggers again.
        boolean allPositive = true;
        for (int screen = 0; screen <= 3000; screen += 150) {
            for (int bars = 0; bars <= 3000; bars += 150) {
                for (int pad = 0; pad <= 600; pad += 100) {
                    int h = GridSize.fallbackHeight(screen, bars, pad, 120);
                    if (h <= 0 || GridSize.needsFallback(h, true)) allPositive = false;
                }
            }
        }
        check("fallback is positive for every size", true, allPositive);

        // A stale layout (made for another size) is laid out again before drawing, only when a sheet is loaded.
        check("size changed with a sheet needs layout", true, GridSize.needsLayout(0, 0, 720, 420, true));
        check("same size needs no layout", false, GridSize.needsLayout(720, 420, 720, 420, true));
        check("height change needs layout", true, GridSize.needsLayout(720, 400, 720, 420, true));
        check("no sheet needs no layout", false, GridSize.needsLayout(0, 0, 720, 420, false));

        // The grey line in view mode: screen size in px, rows and columns drawn, in Darija.
        check("view info line", "الإصدار 0054 · الشاشة: 720 × 420 · الصفوف: 30 · الأعمدة: 8", ViewInfo.line("0054", 720, 420, 30, 8));
        check("view info line with zero size", "الإصدار 0054 · الشاشة: 0 × 0 · الصفوف: 1 · الأعمدة: 1", ViewInfo.line("0054", 0, 0, 1, 1));

        System.out.println("grid size passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
