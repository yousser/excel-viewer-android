package com.hyv.excelviewer;

/**
 * The rules of the tools panel in view mode, kept apart from the views so the host tests can check them:
 * how tall the panel may be, which tabs and sections it shows, and which controls the app can already do.
 * A control that is not supported is shown greyed out, in the same place, and tapping it says it is not yet supported.
 */
public final class ToolsPanel {

    private ToolsPanel() {}

    /** The text shown when a greyed control is tapped. */
    public static final String NOT_YET = "ما مدعومش بعد";

    /** The panel is never taller than this share of the screen height, so the sheet stays visible above it. */
    public static final int MAX_PERCENT = 45;

    /** The tabs from left to right; the last one is the Home tab, which is the open one. */
    public static final String[] TABS = {"البيانات", "إدراج", "عرض", "الصفحة الرئيسية"};
    public static final int HOME_TAB = TABS.length - 1;

    /** The sections of the Home tab, top to bottom. */
    public static final String[] SECTIONS = {
            "تنسيق الخط", "نسخ التنسيق", "لون التعبئة", "محاذاة النص", "حدود",
            "تنسيقات الأرقام", "تنسيق الخلايا", "ضبط الصف والعمود", "ضبط الجدول"};

    /** Every control on the panel. */
    public enum Control {
        SUBSCRIPT, SUPERSCRIPT, BOLD, ITALIC, UNDERLINE, STRIKE,
        FONT_NAME, FONT_SIZE_UP, FONT_SIZE_DOWN,
        COLOUR_MORE, COLOUR_BLUE, COLOUR_GREEN, COLOUR_ORANGE, COLOUR_RED, COLOUR_BLACK,
        FORMAT_PAINTER, FILL_COLOUR,
        ALIGN_LEFT, ALIGN_CENTER, ALIGN_RIGHT, ALIGN_TOP, ALIGN_MIDDLE, ALIGN_BOTTOM, INDENT_LESS, INDENT_MORE,
        BORDER_NONE, BORDER_ALL, BORDER_OUTER, BORDER_MORE,
        NUMBER_CURRENCY, NUMBER_PERCENT, NUMBER_COMMA, DECIMAL_LESS, DECIMAL_MORE, NUMBER_MORE,
        CELL_FORMAT_MORE, WRAP, MERGE,
        ROW_ADD, ROW_DELETE, COLUMN_ADD, COLUMN_DELETE,
        TABLE_FILTER, TABLE_SORT,
        KEYBOARD, CLOSE, TAB_HOME, RANGE_MARK, RANGE_CLEAR
    }

    /** The panel height for a screen: the share allowed by the rule, never more. */
    public static int heightPx(int screenHeightPx) {
        if (screenHeightPx <= 0) return 0;
        return screenHeightPx * MAX_PERCENT / 100;
    }

    /** True when the app can do the control now. */
    public static boolean supported(Control c) {
        switch (c) {
            case BOLD: case ITALIC: case UNDERLINE: case STRIKE:
            case FONT_SIZE_UP: case FONT_SIZE_DOWN:
            case COLOUR_MORE: case COLOUR_BLUE: case COLOUR_GREEN: case COLOUR_ORANGE: case COLOUR_RED: case COLOUR_BLACK:
            case BORDER_NONE: case BORDER_ALL: case BORDER_OUTER: case BORDER_MORE:
            case NUMBER_CURRENCY: case NUMBER_PERCENT: case NUMBER_COMMA: case DECIMAL_LESS: case DECIMAL_MORE: case NUMBER_MORE:
            case WRAP: case MERGE:
            case KEYBOARD: case CLOSE: case TAB_HOME: case RANGE_MARK: case RANGE_CLEAR:
                return true;
            default:
                return false;
        }
    }

    /** True when a tab can be opened: only the Home tab for now. */
    public static boolean tabSupported(int index) {
        return index == HOME_TAB;
    }
}
