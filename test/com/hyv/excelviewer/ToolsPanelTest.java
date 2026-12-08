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

        // Tabs: five other tabs are greyed in the reference order, Home is last and is the open one.
        check(ToolsPanel.TABS.length == 4, "four tabs");
        check(ToolsPanel.TABS[0].equals("البيانات") && ToolsPanel.TABS[1].equals("إدراج")
                && ToolsPanel.TABS[2].equals("عرض") && ToolsPanel.TABS[3].equals("الصفحة الرئيسية"), "tab order");
        check(ToolsPanel.HOME_TAB == 3, "home tab index");
        check(ToolsPanel.tabSupported(ToolsPanel.HOME_TAB), "home tab opens");
        check(!ToolsPanel.tabSupported(0) && !ToolsPanel.tabSupported(1) && !ToolsPanel.tabSupported(2), "other tabs are greyed");

        // Sections in the reference order.
        String[] want = {"تنسيق الخط", "نسخ التنسيق", "لون التعبئة", "محاذاة النص", "حدود",
                "تنسيقات الأرقام", "تنسيق الخلايا", "ضبط الصف والعمود", "ضبط الجدول"};
        check(ToolsPanel.SECTIONS.length == want.length, "section count");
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
                Control.KEYBOARD, Control.CLOSE, Control.TAB_HOME, Control.RANGE_MARK, Control.RANGE_CLEAR};
        for (Control c : working) check(ToolsPanel.supported(c), c + " works");

        // Controls the app cannot do yet are greyed.
        Control[] greyed = {Control.SUBSCRIPT, Control.SUPERSCRIPT, Control.FONT_NAME, Control.FORMAT_PAINTER,
                Control.FILL_COLOUR, Control.ALIGN_LEFT, Control.ALIGN_CENTER, Control.ALIGN_RIGHT,
                Control.ALIGN_TOP, Control.ALIGN_MIDDLE, Control.ALIGN_BOTTOM, Control.INDENT_LESS,
                Control.INDENT_MORE, Control.CELL_FORMAT_MORE, Control.ROW_ADD, Control.ROW_DELETE,
                Control.COLUMN_ADD, Control.COLUMN_DELETE, Control.TABLE_FILTER, Control.TABLE_SORT};
        for (Control c : greyed) check(!ToolsPanel.supported(c), c + " is greyed");

        System.out.println("ToolsPanelTest: " + failed + " failed");
        if (failed > 0) System.exit(1);
    }
}
