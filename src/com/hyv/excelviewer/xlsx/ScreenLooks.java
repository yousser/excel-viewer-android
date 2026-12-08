package com.hyv.excelviewer.xlsx;

import java.util.HashMap;
import java.util.Map;

/**
 * Bold, font colour and fill colour that the member sets on the screen only. They are shown in the grid
 * and never written into the file. Pure Java, so it can be checked on the host JVM.
 */
public final class ScreenLooks {

    /** Fill colours to pick from. 0 means no fill. */
    public static final int[] FILL_COLOURS = {0, 0xFFFFF176, 0xFFFFCC80, 0xFFA5D6A7, 0xFF90CAF9, 0xFFCE93D8, 0xFFEF9A9A, 0xFFBDBDBD};
    public static final String[] FILL_NAMES = {"بدون لون", "أصفر", "برتقالي", "أخضر", "أزرق", "بنفسجي", "أحمر", "رمادي"};

    /** Font colours to pick from. */
    public static final int[] FONT_COLOURS = {0xFF000000, 0xFFE53935, 0xFF43A047, 0xFF1E88E5, 0xFFFB8C00, 0xFF8E24AA, 0xFF757575, 0xFFFFFFFF};
    public static final String[] FONT_NAMES = {"أسود", "أحمر", "أخضر", "أزرق", "برتقالي", "بنفسجي", "رمادي", "أبيض"};

    /** The screen-only changes for one cell. A null field means the file's own value is shown. */
    public static final class Look {
        public Boolean bold;
        public Integer fontColor;
        public Integer fillColor;
    }

    private final Map<Long, Look> looks = new HashMap<>();

    // Workbook.key takes up to 34 bits (rows go to 2^20, columns to 2^14), so the sheet starts above bit 40.
    static long key(int sheet, int r, int c) {
        return ((long) sheet << 40) | Workbook.key(r, c);
    }

    /** The changes for a cell, or null when there are none. */
    public Look get(int sheet, int r, int c) {
        return looks.get(key(sheet, r, c));
    }

    private Look make(int sheet, int r, int c) {
        return looks.computeIfAbsent(key(sheet, r, c), k -> new Look());
    }

    public void clear() {
        looks.clear();
    }

    /** Bold as shown: the change when there is one, else the file's own bold. */
    public boolean isBold(int sheet, int r, int c, boolean fileBold) {
        Look l = get(sheet, r, c);
        return l != null && l.bold != null ? l.bold : fileBold;
    }

    /** Flips bold for a cell and returns the new state. fileBold is the state shown before the flip. */
    public boolean toggleBold(int sheet, int r, int c, boolean fileBold) {
        boolean now = !isBold(sheet, r, c, fileBold);
        make(sheet, r, c).bold = now;
        return now;
    }

    public void setFontColour(int sheet, int r, int c, int colour) {
        make(sheet, r, c).fontColor = colour;
    }

    /** Sets the fill; 0 means no fill. */
    public void setFillColour(int sheet, int r, int c, int colour) {
        make(sheet, r, c).fillColor = colour;
    }

    /** The style as shown on screen: the file's style with the changes for this cell applied. Never changes the original. */
    public static Workbook.Style apply(Workbook.Style base, Look look) {
        if (look == null) return base;
        Workbook.Style s = base.copy();
        if (look.bold != null) s.bold = look.bold;
        if (look.fontColor != null) s.fontColor = look.fontColor;
        if (look.fillColor != null) s.fillColor = look.fillColor;
        return s;
    }
}
