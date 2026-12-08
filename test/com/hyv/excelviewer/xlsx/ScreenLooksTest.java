package com.hyv.excelviewer.xlsx;

/** Host-JVM tests for the screen-only bold and colours. Run with test.sh. */
public final class ScreenLooksTest {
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
        ScreenLooks sl = new ScreenLooks();
        Workbook.Style file = new Workbook.Style();
        file.fontColor = 0xFF000000;
        file.fillColor = 0xFFFFFF00;
        file.bold = false;

        // No change: the file's style shows as it is.
        check("no look keeps file style", file, ScreenLooks.apply(file, sl.get(0, 1, 1)));
        check("no look bold is file bold", false, sl.isBold(0, 1, 1, false));

        // Bold toggles on and off, per cell and per sheet.
        check("toggle bold on", true, sl.toggleBold(0, 1, 1, false));
        check("bold shows on", true, sl.isBold(0, 1, 1, false));
        check("other cell not bold", false, sl.isBold(0, 2, 1, false));
        check("other sheet not bold", false, sl.isBold(1, 1, 1, false));
        check("toggle bold off", false, sl.toggleBold(0, 1, 1, false));
        check("bold off overrides a bold file", false, sl.isBold(0, 1, 1, true));

        // Colours are applied to the screen copy only; the file's style object stays as it was.
        sl.setFillColour(0, 3, 3, 0xFFA5D6A7);
        sl.setFontColour(0, 3, 3, 0xFFE53935);
        Workbook.Style shown = ScreenLooks.apply(file, sl.get(0, 3, 3));
        check("fill shows", 0xFFA5D6A7, shown.fillColor);
        check("font shows", 0xFFE53935, shown.fontColor);
        check("file fill unchanged", 0xFFFFFF00, file.fillColor);
        check("file font unchanged", 0xFF000000, file.fontColor);
        check("bold kept when only colours changed", false, shown.bold);

        // No fill is a choice of its own: 0 clears the fill on screen.
        sl.setFillColour(0, 4, 4, 0);
        check("no fill shows as zero", 0, ScreenLooks.apply(file, sl.get(0, 4, 4)).fillColor);

        // Bold on screen from a bold change, with the file bold turned off.
        Workbook.Style boldShown = ScreenLooks.apply(file, sl.get(0, 1, 1));
        check("bold shows in copy", false, boldShown.bold);
        sl.toggleBold(0, 5, 5, false);
        check("bold copy", true, ScreenLooks.apply(file, sl.get(0, 5, 5)).bold);

        // Clear drops everything.
        sl.clear();
        check("clear drops bold", null, sl.get(0, 5, 5));
        check("clear drops fill", null, sl.get(0, 3, 3));

        // Palettes match in size and the first fill is no fill.
        check("fill palette size", ScreenLooks.FILL_COLOURS.length, ScreenLooks.FILL_NAMES.length);
        check("font palette size", ScreenLooks.FONT_COLOURS.length, ScreenLooks.FONT_NAMES.length);
        check("first fill is no fill", 0, ScreenLooks.FILL_COLOURS[0]);

        System.out.println("screen looks passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
