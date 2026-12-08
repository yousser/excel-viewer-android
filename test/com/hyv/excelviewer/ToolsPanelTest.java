package com.hyv.excelviewer;

import com.hyv.excelviewer.ToolsPanel.Control;

/** Checks the rules of the view-mode tools panel: its height, its tabs and sections, and which controls work. */
public final class ToolsPanelTest {

    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAIL: " + what);
        }
    }

    public static void main(String[] args) {
        // Height: under half the screen, and about 45 percent.
        for (int h : new int[]{1280, 1920, 2400, 800}) {
            int px = ToolsPanel.heightPx(h);
            check(px * 2 < h, "panel is under half the screen for " + h);
            check(px * 100 <= h * 45, "panel is at most 45 percent for " + h);
            check(px * 100 >= h * 44, "panel is about 45 percent for " + h);
        }
        check(ToolsPanel.heightPx(0) == 0, "no screen gives no height");

        // Tabs: four tabs in the reference order, Home is last, and every tab opens.
        check(ToolsPanel.TABS.length == 4, "four tabs");
        check(ToolsPanel.TABS[0].equals("البيانات") && ToolsPanel.TABS[1].equals("إدراج")
                && ToolsPanel.TABS[2].equals("عرض") && ToolsPanel.TABS[3].equals("الصفحة الرئيسية"), "tab order");
        check(ToolsPanel.HOME_TAB == 3 && ToolsPanel.VIEW_TAB == 2 && ToolsPanel.INSERT_TAB == 1 && ToolsPanel.DATA_TAB == 0,
                "tab indexes");
        for (int i = 0; i < ToolsPanel.TABS.length; i++) check(ToolsPanel.tabSupported(i), "tab " + i + " opens");
        check(!ToolsPanel.tabSupported(-1) && !ToolsPanel.tabSupported(ToolsPanel.TABS.length), "outside tabs do not open");

        // Sections of the Home tab in the reference order.
        String[] want = {"تنسيق الخط", "نسخ التنسيق", "لون التعبئة", "محاذاة النص", "حدود",
                "تنسيقات الأرقام", "تنسيق الخلايا", "ضبط الصف والعمود"};
        check(ToolsPanel.SECTIONS.length == want.length, "section count " + ToolsPanel.SECTIONS.length);
        for (int i = 0; i < want.length && i < ToolsPanel.SECTIONS.length; i++) {
            check(want[i].equals(ToolsPanel.SECTIONS[i]), "section " + i + " is " + want[i]);
        }

        // Controls the app can do.
        Control[] working = {Control.BOLD, Control.ITALIC, Control.UNDERLINE, Control.STRIKE,
                Control.FONT_SIZE_UP, Control.FONT_SIZE_DOWN, Control.COLOUR_MORE, Control.COLOUR_BLUE,
                Control.COLOUR_GREEN, Control.COLOUR_ORANGE, Control.COLOUR_RED, Control.COLOUR_BLACK,
                Control.BORDER_NONE, Control.BORDER_ALL, Control.BORDER_OUTER, Control.BORDER_MORE,
                Control.NUMBER_CURRENCY, Control.NUMBER_PERCENT, Control.NUMBER_COMMA, Control.DECIMAL_LESS,
                Control.DECIMAL_MORE, Control.NUMBER_MORE, Control.WRAP, Control.MERGE,
                Control.FILL_COLOUR, Control.ALIGN_LEFT, Control.ALIGN_CENTER, Control.ALIGN_RIGHT, Control.CELL_CLEAR,
                Control.INDENT_LESS, Control.INDENT_MORE,
                Control.KEYBOARD, Control.CLOSE, Control.TAB_HOME, Control.RANGE_MARK, Control.RANGE_CLEAR,
                Control.VIEW_FULL_SCREEN, Control.VIEW_ROTATE, Control.VIEW_SEARCH, Control.VIEW_GO_TO,
                Control.VIEW_HIGHLIGHT, Control.VIEW_HIDE_GRID, Control.SORT_ASC, Control.SORT_DESC,
                Control.VIEW_TOTALS, Control.VIEW_HIDE_HEADINGS, Control.AUTO_SUM, Control.VIEW_FREEZE,
                Control.VIEW_FILTER, Control.TABLE_FILTER, Control.DATA_NAME,
                Control.VIEW_SHOW_SHEET, Control.DUPLICATES,
                Control.ALIGN_TOP, Control.ALIGN_MIDDLE, Control.ALIGN_BOTTOM, Control.FORMAT_PAINTER,
                Control.INSERT_NOTE, Control.INSERT_HYPERLINK, Control.INSERT_PICTURE_CELL, Control.INSERT_PICTURE_OVER,
                Control.INSERT_SHAPE, Control.INSERT_TEXTBOX,
                Control.SUBSCRIPT, Control.SUPERSCRIPT};
        for (Control c : working) check(ToolsPanel.supported(c), c + " works");

        // Controls the app cannot do yet are greyed.
        Control[] greyed = {Control.CELL_FORMAT_MORE, Control.ROW_ADD, Control.ROW_DELETE,
                Control.COLUMN_ADD, Control.COLUMN_DELETE,
                Control.DELETE_CELL, Control.CELL_PROTECT,
                Control.INSERT_CELL, Control.INSERT_SCAN,
                Control.TEXT_TO_COLUMNS, Control.VALIDATION,
                // Added to match the reference: shown greyed until they are built.
                Control.INSERT_PIVOT, Control.INSERT_SIGNATURE,
                Control.DATA_RECALC};
        // Built this round: a device font face, the cell styles, a chart preview, the range figures and a row mark.
        Control[] built = {Control.FONT_NAME, Control.CELL_STYLE, Control.INSERT_CHART, Control.INSERT_FUNCTION,
                Control.CONDITIONAL_FORMAT};
        for (Control c : built) check(ToolsPanel.supported(c) && ToolsPanel.reason(c).isEmpty(), c + " works, no reason");
        for (Control c : greyed) check(!ToolsPanel.supported(c), c + " is greyed");

        // Every greyed control says why, in its own line; a working control has no reason.
        for (Control c : Control.values()) {
            if (ToolsPanel.supported(c)) {
                check(ToolsPanel.reason(c).isEmpty(), c + " works, so no reason");
            } else {
                String r = ToolsPanel.reason(c);
                check(r != null && !r.trim().isEmpty(), c + " greyed has a reason");
                check(!ToolsPanel.NOT_YET.equals(r), c + " greyed has its own reason, not the generic one");
                check(!r.matches(".*(parser|workflow|model|overlay|ToolsPanel|test|Toolspanel).*"), c + " reason has no internal word");
            }
        }
        check(ToolsPanel.closesOnPick(ToolsPanel.INSERT_TAB, Control.INSERT_CHART), "chart closes the Insert panel as other working picks do");
        check(!ToolsPanel.closesOnPick(ToolsPanel.HOME_TAB, Control.CELL_STYLE), "a style pick on Home keeps the panel open");
        check(ToolsPanel.supported(Control.INSERT_SHAPE) && ToolsPanel.supported(Control.INSERT_TEXTBOX), "shape and text box work");

        // A pick never closes the panel on the Home tab, a working or a greyed control; other tabs keep it open when greyed.
        check(!ToolsPanel.closesOnPick(ToolsPanel.HOME_TAB, Control.BOLD), "Home pick that works stays open");
        check(!ToolsPanel.closesOnPick(ToolsPanel.HOME_TAB, Control.UNDERLINE), "Home underline stays open");
        check(!ToolsPanel.closesOnPick(ToolsPanel.HOME_TAB, Control.BORDER_ALL), "Home borders stay open");
        check(!ToolsPanel.closesOnPick(ToolsPanel.HOME_TAB, Control.FONT_NAME), "Home greyed pick stays open");
        check(ToolsPanel.closesOnPick(ToolsPanel.VIEW_TAB, Control.VIEW_SEARCH), "View search tile closes");
        check(ToolsPanel.closesOnPick(ToolsPanel.VIEW_TAB, Control.VIEW_SHOW_SHEET), "View show-sheet tile closes");
        check(!ToolsPanel.closesOnPick(ToolsPanel.INSERT_TAB, Control.INSERT_CELL), "Insert greyed pick stays open");
        check(ToolsPanel.closesOnPick(ToolsPanel.VIEW_TAB, Control.VIEW_FILTER), "View filter tile closes");
        check(ToolsPanel.closesOnPick(ToolsPanel.DATA_TAB, Control.TABLE_FILTER), "Data filter tile closes");

        System.out.println("ToolsPanelTest: " + failed + " failed");
        if (failed > 0) System.exit(1);
    }
}
