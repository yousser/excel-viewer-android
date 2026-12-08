package com.hyv.excelviewer;

/** Checks the phone-fit sizes on the three reference screens and the touch size rule. */
public final class PhoneFitTest {
    private static int failures = 0;

    private static void check(String what, boolean ok) {
        System.out.println((ok ? "ok   " : "FAIL ") + what);
        if (!ok) failures++;
    }

    public static void main(String[] args) {
        // Touch targets: at least 48 dp at every density used.
        check("touch 48 dp at density 1", PhoneFit.touchPx(1f) == 48);
        check("touch 48 dp at density 2", PhoneFit.touchPx(2f) == 96);
        check("touch 48 dp at density 3", PhoneFit.touchPx(3f) == 144);
        check("touch 48 dp at density 2.625", PhoneFit.touchPx(2.625f) == 126);

        // Portrait 360x640 dp at density 2: the share is 45 percent, which is 288 dp, above the minimum.
        int portraitSmall = PhoneFit.panelHeightPx(640 * 2, 2f);
        check("360x640 portrait panel is 45 percent (576 px)", portraitSmall == 576);

        // Portrait 412x915 dp at density 2.625: 45 percent is 411 dp, under the 90 percent cap.
        int portraitLarge = PhoneFit.panelHeightPx(Math.round(915 * 2.625f), 2.625f);
        check("412x915 portrait panel is 45 percent", portraitLarge == ToolsPanel.heightPx(Math.round(915 * 2.625f)));
        check("412x915 portrait panel is under 90 percent", portraitLarge <= Math.round(915 * 2.625f) * 90 / 100);

        // Landscape 915x412 dp at density 2: 45 percent would be 185 dp, so the panel is raised to the 260 dp minimum.
        int landscape = PhoneFit.panelHeightPx(412 * 2, 2f);
        check("915x412 landscape panel reaches 260 dp (520 px)", landscape == 520);
        check("915x412 landscape panel stays under 90 percent", landscape <= 412 * 2 * 90 / 100);

        // A very short screen: the 90 percent cap wins over the minimum.
        int tiny = PhoneFit.panelHeightPx(200, 2f);
        check("short screen panel is capped at 90 percent (180 px)", tiny == 180);

        // A higher density gives the same panel in dp: 412 dp at density 3 is 1236 px, and the minimum is 260 dp (780 px).
        check("landscape panel at density 3 is 780 px",
                PhoneFit.panelHeightPx(412 * 3, 3f) == 780);

        if (failures > 0) {
            System.out.println(failures + " check(s) failed");
            System.exit(1);
        }
        System.out.println("PhoneFitTest passed");
    }
}
