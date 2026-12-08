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

        // Alignment, wrap and fill over a range: every cell in it, none outside, the file untouched.
        ScreenLooks rs = new ScreenLooks();
        Workbook.Style plain = new Workbook.Style();
        plain.halign = "general";
        plain.wrap = false;
        plain.fillColor = 0;
        check("range align set", true, rs.setRange(2, 5, 3, 4, 2, l -> l.halign = "center"));
        check("range align top-left", "center", ScreenLooks.apply(plain, rs.get(2, 4, 2)).halign);
        check("range align bottom-right", "center", ScreenLooks.apply(plain, rs.get(2, 5, 3)).halign);
        check("range align outside", null, rs.get(2, 6, 3));
        check("range align other sheet", null, rs.get(3, 4, 2));
        check("file align unchanged", "general", plain.halign);
        check("align kept on shown copy only", "general", ScreenLooks.apply(plain, null).halign);

        check("range wrap set", true, rs.setRange(2, 1, 1, 1, 1, l -> l.wrap = true));
        check("wrap shows", true, ScreenLooks.apply(plain, rs.get(2, 1, 1)).wrap);
        check("wrap file unchanged", false, plain.wrap);

        // Fill over a range; 0 is a real no-fill on screen that overrides a file fill.
        Workbook.Style filled = new Workbook.Style();
        filled.halign = "general";
        filled.fillColor = 0xFFFFFF00;
        rs.setRange(2, 10, 1, 11, 1, l -> l.fillColor = ScreenLooks.FILL_COLOURS[4]);
        check("range fill shows", ScreenLooks.FILL_COLOURS[4], ScreenLooks.apply(filled, rs.get(2, 11, 1)).fillColor);
        rs.setRange(2, 10, 1, 10, 1, l -> l.fillColor = 0);
        check("no fill overrides file fill", 0, ScreenLooks.apply(filled, rs.get(2, 10, 1)).fillColor);
        check("file fill still there", 0xFFFFFF00, filled.fillColor);

        // Clear drops the screen changes in the range only, and gives the file's look back.
        check("clear range", true, rs.clearRange(2, 10, 1, 11, 1));
        check("cleared cell has no look", null, rs.get(2, 10, 1));
        check("cleared cell shows file fill", 0xFFFFFF00, ScreenLooks.apply(filled, rs.get(2, 10, 1)).fillColor);
        check("cell outside clear kept", "center", ScreenLooks.apply(plain, rs.get(2, 4, 2)).halign);

        // Ranges over the limit are refused and change nothing.
        check("huge range refused", false, rs.setRange(2, 0, 0, 1000, 1000, l -> l.wrap = true));
        check("huge range left alone", null, rs.get(2, 500, 500));
        check("huge clear refused", false, rs.clearRange(2, 0, 0, 1000, 1000));

        // Italic, underline, strike, vertical alignment and font size: shown on the copy only.
        ScreenLooks vs = new ScreenLooks();
        Workbook.Style base = new Workbook.Style();
        check("italic file off", false, base.italic);
        check("look italic set", true, vs.setRange(4, 2, 2, 2, 2, l -> l.italic = true));
        check("italic shows", true, ScreenLooks.apply(base, vs.get(4, 2, 2)).italic);
        check("italic not in file", false, base.italic);
        check("underline and strike set", true, vs.setRange(4, 2, 2, 2, 2, l -> { l.underline = true; l.strike = true; }));
        Workbook.Style us = ScreenLooks.apply(base, vs.get(4, 2, 2));
        check("underline shows", true, us.underline);
        check("strike shows", true, us.strike);
        check("range valign set", true, vs.setRange(4, 3, 3, 3, 4, l -> l.valign = "center"));
        check("valign center shows", "center", ScreenLooks.apply(base, vs.get(4, 3, 4)).valign);
        check("valign file kept", "bottom", base.valign);
        check("size set", true, vs.setRange(4, 5, 5, 5, 5, l -> l.fontSize = 18f));
        check("size shows", 18f, ScreenLooks.apply(base, vs.get(4, 5, 5)).fontSize);
        check("size file kept", 11f, base.fontSize);
        check("size untouched cell", 11f, ScreenLooks.apply(base, vs.get(4, 6, 5)).fontSize);

        // Format painter: the source's display format goes to the target; the file's number format and borders stay.
        Workbook.Style srcStyle = new Workbook.Style();
        srcStyle.bold = true;
        srcStyle.italic = true;
        srcStyle.fontColor = 0xFFE53935;
        srcStyle.fillColor = 0xFFFFF176;
        srcStyle.halign = "center";
        srcStyle.valign = "top";
        srcStyle.fontSize = 14f;
        srcStyle.numFmtCode = "0.00";
        srcStyle.borders = 15;
        ScreenLooks.Look painted = new ScreenLooks.Look();
        ScreenLooks.copyLook(srcStyle, painted);
        Workbook.Style target = new Workbook.Style();
        target.numFmtCode = "0%";
        target.borders = 0;
        Workbook.Style out = ScreenLooks.apply(target, painted);
        check("painter bold", true, out.bold);
        check("painter italic", true, out.italic);
        check("painter font colour", 0xFFE53935, out.fontColor);
        check("painter fill", 0xFFFFF176, out.fillColor);
        check("painter align", "center", out.halign);
        check("painter valign", "top", out.valign);
        check("painter size", 14f, out.fontSize);
        check("painter keeps number format", "0%", out.numFmtCode);
        check("painter keeps borders", 0, out.borders);

        System.out.println("screen looks passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
