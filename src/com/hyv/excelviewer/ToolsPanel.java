package com.hyv.excelviewer;

/**
 * The rules of the tools panel in view mode, kept apart from the views so the host tests can check them:
 * how tall the panel may be, which tabs and sections it shows, and which controls the app can already do.
 * A control that is not supported is shown greyed out, in the same place, and tapping it says it is not yet supported.
 */
public final class ToolsPanel {

    private ToolsPanel() {}

    /** The text shown when a greyed control is tapped. */
    public static final String NOT_YET = "غير مدعوم بعد";

    /** The panel is never taller than this share of the screen height, so the sheet stays visible above it. */
    public static final int MAX_PERCENT = 45;

    /** The tabs from left to right, as in the reference; the Home tab is the last one, at the right end. */
    public static final String[] TABS = {"البيانات", "إدراج", "عرض", "الصفحة الرئيسية"};
    public static final int DATA_TAB = 0, INSERT_TAB = 1, VIEW_TAB = 2, HOME_TAB = 3;

    /** The sections of the Home tab, top to bottom, as in the reference. */
    public static final String[] SECTIONS = {
            "تنسيق الخط", "نسخ التنسيق", "لون التعبئة", "محاذاة النص", "حدود",
            "تنسيقات الأرقام", "تنسيق الخلايا", "ضبط الصف والعمود"};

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
        DELETE_CELL, CELL_STYLE, CELL_CLEAR, CELL_PROTECT,
        ROW_ADD, ROW_DELETE, COLUMN_ADD, COLUMN_DELETE,
        TABLE_FILTER,
        KEYBOARD, CLOSE, TAB_HOME, RANGE_MARK, RANGE_CLEAR,
        // View tab
        VIEW_FULL_SCREEN, VIEW_ROTATE, VIEW_FILTER, VIEW_SEARCH, VIEW_TOTALS, VIEW_GO_TO, VIEW_HIGHLIGHT,
        VIEW_FREEZE, VIEW_HIDE_GRID, VIEW_HIDE_HEADINGS, VIEW_SHOW_SHEET,
        // Insert tab
        INSERT_CELL, INSERT_SCAN, INSERT_PICTURE_CELL, INSERT_PICTURE_OVER, INSERT_SHAPE, INSERT_TEXTBOX, INSERT_CHART,
        INSERT_NOTE, INSERT_FUNCTION, INSERT_PIVOT, INSERT_SIGNATURE, INSERT_HYPERLINK,
        // Data tab
        SORT_ASC, SORT_DESC, DUPLICATES, CONDITIONAL_FORMAT, TEXT_TO_COLUMNS, VALIDATION, AUTO_SUM, DATA_RECALC, DATA_NAME
    }

    /** The panel height for a screen: the share allowed by the rule, never more. */
    public static int heightPx(int screenHeightPx) {
        if (screenHeightPx <= 0) return 0;
        return screenHeightPx * MAX_PERCENT / 100;
    }

    /**
     * The one plain line shown when a greyed control is tapped: why it does not work here yet.
     * Every control that is not supported has a reason; a supported control has none.
     */
    public static String reason(Control c) {
        if (supported(c)) return "";
        switch (c) {
            case SUBSCRIPT: case SUPERSCRIPT: return "لا يمكن تغيير الخط هنا";
            case FONT_NAME: return "لا يمكن تغيير نوع الخط هنا، والخطوط متاحة في الجهاز فقط";
            case CELL_FORMAT_MORE: return "خيارات تنسيق الخلية الكاملة غير متاحة هنا بعد";
            case ROW_ADD: case ROW_DELETE: case COLUMN_ADD: case COLUMN_DELETE: case DELETE_CELL: case INSERT_CELL:
                return "تغيير الصفوف والأعمدة يُكتب في الملف، والتطبيق لا يكتب فيه";
            case CELL_STYLE: return "الأنماط الجاهزة تحتاج تعديل الملف، وهي غير مدعومة الآن";
            case CELL_PROTECT: return "حماية الخلايا تحتاج تعديل الملف، وهي غير مدعومة الآن";
            case INSERT_SCAN: return "المسح بالكاميرا ما هوش متاح هنا";
            case INSERT_PICTURE_CELL: case INSERT_PICTURE_OVER: return "لا يمكن إضافة الصور هنا، فالتطبيق لا يرسم الصور";
            case INSERT_SHAPE: case INSERT_TEXTBOX: return "هذا الخيار يحتاج رسم كامل للأشكال، وهو غير مدعوم الآن";
            case INSERT_CHART: return "الرسوم البيانية تحتاج رسماً كاملاً، وهي غير مدعومة الآن";
            case INSERT_NOTE: return "الملاحظات لا تُكتب في الملف، وعرض قراءتها غير متاح هنا بعد";
            case INSERT_FUNCTION: return "لا تُحسب الدوال هنا، فالتطبيق لا يملك محرك حساب كاملا";
            case INSERT_PIVOT: return "الجدول المحوري الكامل يحتاج عملا كبيرا، وهو غير مدعوم الآن";
            case INSERT_SIGNATURE: return "التوقيع يحتاج إضافة صورة للملف، وهو غير مدعوم الآن";
            case INSERT_HYPERLINK: return "لا يمكن إضافة الارتباطات هنا، وعرضها غير متاح بعد";
            case CONDITIONAL_FORMAT: return "التنسيق الشرطي يحتاج تعديل الملف، وهو غير مدعوم الآن";
            case TEXT_TO_COLUMNS: return "تقسيم النص لأعمدة يُكتب في الملف، وهو غير مدعوم الآن";
            case VALIDATION: return "قواعد إدخال البيانات غير قابلة للتغيير هنا بعد";
            case DATA_RECALC: return "إعادة الحساب تحتاج محرك حساب، وهي غير مدعومة الآن";
            default: return NOT_YET;
        }
    }

    /** True when the app can do the control now. */
    public static boolean supported(Control c) {
        switch (c) {
            case BOLD: case ITALIC: case UNDERLINE: case STRIKE:
            case ALIGN_TOP: case ALIGN_MIDDLE: case ALIGN_BOTTOM: case FORMAT_PAINTER:
            case FONT_SIZE_UP: case FONT_SIZE_DOWN:
            case COLOUR_MORE: case COLOUR_BLUE: case COLOUR_GREEN: case COLOUR_ORANGE: case COLOUR_RED: case COLOUR_BLACK:
            case BORDER_NONE: case BORDER_ALL: case BORDER_OUTER: case BORDER_MORE:
            case NUMBER_CURRENCY: case NUMBER_PERCENT: case NUMBER_COMMA: case DECIMAL_LESS: case DECIMAL_MORE: case NUMBER_MORE:
            case WRAP: case MERGE:
            case FILL_COLOUR: case ALIGN_LEFT: case ALIGN_CENTER: case ALIGN_RIGHT: case CELL_CLEAR: case INDENT_LESS: case INDENT_MORE:
            case KEYBOARD: case CLOSE: case TAB_HOME: case RANGE_MARK: case RANGE_CLEAR:
            case VIEW_FULL_SCREEN: case VIEW_ROTATE: case VIEW_SEARCH: case VIEW_GO_TO: case VIEW_HIGHLIGHT: case VIEW_HIDE_GRID:
            case SORT_ASC: case SORT_DESC:
            case VIEW_TOTALS: case VIEW_HIDE_HEADINGS: case AUTO_SUM: case VIEW_FREEZE:
            case VIEW_FILTER: case TABLE_FILTER: case DATA_NAME: case VIEW_SHOW_SHEET: case DUPLICATES:
                return true;
            default:
                return false;
        }
    }

    /**
     * True when a tap on the control closes the panel. On the Home tab a pick never closes it, so the panel stays open.
     * On the other tabs only a working control closes it, as before.
     */
    public static boolean closesOnPick(int tab, Control c) {
        return tab != HOME_TAB && supported(c);
    }

    /** True when a tab can be opened: all four tabs open, the Home tab first. */
    public static boolean tabSupported(int index) {
        return index >= 0 && index < TABS.length;
    }
}
