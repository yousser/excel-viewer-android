package com.hyv.excelviewer.xlsx;

/** Host-JVM checks for fit to screen: the column scale is never below 1 and never above 1.5. Run with test.sh. */
public final class FitViewTest {
    static int failures = 0, passes = 0;

    static void check(String name, float expected, float actual) {
        if (Math.abs(expected - actual) < 1e-4f) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    public static void main(String[] args) {
        // A narrow sheet grows to fill the view, up to 1.5 times.
        check("narrow sheet fills the view", 1.2f, FitView.scale(300f, 360f));
        check("very narrow sheet is capped at 1.5", 1.5f, FitView.scale(100f, 360f));
        check("exactly 1.5 is allowed", 1.5f, FitView.scale(240f, 360f));
        // A wide sheet is never shrunk.
        check("wide sheet keeps scale 1", 1f, FitView.scale(500f, 360f));
        check("sheet equal to the view keeps scale 1", 1f, FitView.scale(360f, 360f));
        // Unknown widths give 1.
        check("zero sheet width gives 1", 1f, FitView.scale(0f, 360f));
        check("zero view width gives 1", 1f, FitView.scale(360f, 0f));
        check("negative width gives 1", 1f, FitView.scale(-5f, 360f));
        // The limits are the constants.
        check("minimum is 1", 1f, FitView.MIN_SCALE);
        check("maximum is 1.5", 1.5f, FitView.MAX_SCALE);
        // The result is always inside the limits.
        for (float sheet = 1f; sheet <= 2000f; sheet += 37f) {
            float s = FitView.scale(sheet, 360f);
            if (s < 1f || s > 1.5f) {
                failures++;
                System.out.println("FAIL scale out of range at sheet " + sheet + ": " + s);
            } else passes++;
        }

        System.out.println("fit view passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
