package com.hyv.excelviewer;

/**
 * When the grid needs a new height. The grid is the last weighted child of the screen, so it gets whatever height
 * is left under the bars. If it is measured as 0 while a sheet is loaded, nothing is drawn until some other change
 * resizes it (in edit mode the keyboard did that). If the bars change size after the grid was laid out, the grid must
 * be drawn again. Pure Java, so the rule can be checked on the host JVM.
 */
public final class GridSize {

    private GridSize() {}

    /** True when a sheet is loaded but the grid is measured with no height: the fallback height is needed. */
    public static boolean needsFallback(int gridHeightPx, boolean sheetLoaded) {
        return sheetLoaded && gridHeightPx <= 0;
    }

    /** True when the bars above the grid changed height since the last pass. */
    public static boolean barsMoved(int lastBarsPx, int barsPx) {
        return lastBarsPx != barsPx;
    }

    /** True when the grid must be drawn again: the fallback is needed, or the bars moved while a sheet is loaded. */
    public static boolean needsRemeasure(int gridHeightPx, int lastBarsPx, int barsPx, boolean sheetLoaded) {
        if (!sheetLoaded) return false;
        return needsFallback(gridHeightPx, true) || barsMoved(lastBarsPx, barsPx);
    }

    /**
     * The grid height when it cannot be measured: the screen height minus the bars and the room kept under the grid.
     * Never less than minPx, so the result is above 0 whenever minPx is above 0.
     */
    public static int fallbackHeight(int screenHeightPx, int barsPx, int bottomPadPx, int minPx) {
        return Math.max(minPx, screenHeightPx - barsPx - bottomPadPx);
    }
}
