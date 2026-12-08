package com.hyv.excelviewer;

/**
 * The grey diagnostic line above the sheet: the app version, the grid's size in pixels and how many rows and columns
 * it draws. It is shown only while MainActivity.DEBUG_VIEW_INFO is true. Pure Java, so the text is checked on the host JVM.
 */
public final class ViewInfo {

    private ViewInfo() {}

    /** The line in Darija, with plain digits: version, screen width x height, rows and columns drawn. */
    public static String line(String version, int widthPx, int heightPx, int rows, int cols) {
        return "الإصدار " + version
                + " · الشاشة: " + widthPx + " × " + heightPx
                + " · الصفوف: " + rows
                + " · الأعمدة: " + cols;
    }
}
