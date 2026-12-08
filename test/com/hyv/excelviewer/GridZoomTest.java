package com.hyv.excelviewer;

/** Checks pinch zoom rules: the limits, the scroll that keeps the pinch point still, and cell lookup at every scale. */
public final class GridZoomTest {

    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAIL: " + what);
        }
    }

    public static void main(String[] args) {
        // Limits: inside the range the zoom is kept, outside it is held at the ends.
        check(GridZoom.clamp(1f) == 1f, "normal zoom kept");
        check(GridZoom.clamp(0.1f) == GridZoom.MIN, "too small held at the minimum");
        check(GridZoom.clamp(9f) == GridZoom.MAX, "too large held at the maximum");
        check(GridZoom.clamp(Float.NaN) == GridZoom.START, "not a number gives the start zoom");
        check(GridZoom.MIN < GridZoom.START && GridZoom.START < GridZoom.MAX, "limits are ordered");

        // The point under the pinch stays under the fingers after a zoom change.
        float[][] cases = {{100f, 150f, 1.5f}, {0f, 40f, 2f}, {300f, 10f, 0.5f}, {55f, 0f, 1.25f}};
        for (float[] c : cases) {
            float scroll = c[0], focus = c[1], ratio = c[2];
            float before = (scroll + focus);           // content position under the focus, before
            float after = before * ratio;              // the same content position after the zoom
            float s2 = GridZoom.scrollFor(scroll, focus, ratio);
            check(Math.abs((after - s2) - focus) < 0.001f, "pinch point kept for " + scroll + "," + focus + "," + ratio);
        }
        check(GridZoom.scrollFor(0f, 0f, 2f) == 0f, "pinch at the top left edge keeps the origin");

        // Cell lookup at each scale: widths scale with the zoom, and points inside a cell give that cell.
        float[] base = {60f, 80f, 50f, 120f};
        for (float z : new float[]{GridZoom.MIN, 0.75f, 1f, 2f, GridZoom.MAX}) {
            float[] starts = new float[base.length + 1];
            for (int i = 0; i < base.length; i++) starts[i + 1] = starts[i] + base[i] * z;
            int n = base.length;
            for (int c = 0; c < n; c++) {
                float mid = (starts[c] + starts[c + 1]) / 2f;
                check(GridZoom.indexAt(starts, n, mid) == c, "cell " + c + " found at zoom " + z);
                check(GridZoom.indexAt(starts, n, starts[c] + 0.01f) == c, "left edge of " + c + " at zoom " + z);
            }
            check(GridZoom.indexAt(starts, n, -5f) == 0, "before the sheet gives the first cell");
            check(GridZoom.indexAt(starts, n, starts[n] + 500f) == n - 1, "past the sheet gives the last cell");
        }

        // Zooming in moves a point that was in cell 2 at scale 1 to the same cell at scale 2 only after the scroll moves.
        float[] s1 = {0f, 60f, 140f, 190f, 310f};
        float x = 150f;                                    // inside cell 2 at scale 1
        check(GridZoom.indexAt(s1, 4, x) == 2, "unzoomed lookup");
        float z2 = 2f;
        float[] s2z = new float[5];
        for (int i = 0; i < 5; i++) s2z[i] = s1[i] * z2;
        float scroll2 = GridZoom.scrollFor(0f, x, z2);     // the pinch point at x stays at x
        check(GridZoom.indexAt(s2z, 4, scroll2 + x) == 2, "pinch point still in its cell at scale 2");

        System.out.println(failed == 0 ? "GridZoomTest passed" : "GridZoomTest failed: " + failed);
        if (failed != 0) System.exit(1);
    }
}
