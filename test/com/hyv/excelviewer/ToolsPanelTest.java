package com.hyv.excelviewer;

import com.hyv.excelviewer.ToolsPanel.Control;

/** Checks the rules of the view-mode tools panel: its height, its tabs and sections, and which controls work. */
public final class ToolsPanelTest {

    /** The Home-tab controls of a Word file that work now: each one acts on the selection or on the whole copy. */
    static final java.util.Set<Control> WORD_HOME_WORKS = java.util.EnumSet.of(Control.STRIKE, Control.SUPERSCRIPT,
            Control.SUBSCRIPT, Control.WORD_SCRIPT_MORE, Control.FONT_NAME, Control.WORD_FONT_MORE, Control.COLOUR_MORE,
            Control.COLOUR_BLUE, Control.COLOUR_GREEN, Control.COLOUR_ORANGE, Control.COLOUR_YELLOW, Control.COLOUR_RED,
            Control.COLOUR_BLACK, Control.WORD_HIGHLIGHT_MORE, Control.WORD_HIGHLIGHT_NONE, Control.WORD_HIGHLIGHT_YELLOW,
            Control.WORD_HIGHLIGHT_GREEN, Control.WORD_HIGHLIGHT_CYAN, Control.WORD_HIGHLIGHT_MAGENTA,
            Control.WORD_STYLE_MORE, Control.WORD_STYLE_NORMAL, Control.WORD_STYLE_HEADING1, Control.WORD_STYLE_HEADING2,
            Control.WORD_STYLE_HEADING3, Control.WORD_ALIGN_JUSTIFY, Control.WORD_TEXT_DIRECTION, Control.WORD_DIR_LTR,
            Control.WORD_DIR_RTL, Control.WORD_LINE_SPACING, Control.WORD_LIST_NONE, Control.WORD_LIST_BULLET,
            Control.WORD_LIST_HOLLOW, Control.WORD_LIST_NUMBER, Control.WORD_LIST_MORE, Control.WORD_LIST_DECREASE,
            Control.WORD_LIST_INCREASE);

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
        // A Word file shows the review tab greyed where the data tab is; the sheet's data tab is unchanged.
        check(ToolsPanel.tabLabel(ToolsPanel.DATA_TAB, true).equals("مراجعة"), "Word review tab label");
        check(!ToolsPanel.tabSupportedFor(ToolsPanel.DATA_TAB, true), "Word review tab is greyed");
        check(ToolsPanel.tabSupportedFor(ToolsPanel.INSERT_TAB, true) && ToolsPanel.tabSupportedFor(ToolsPanel.HOME_TAB, true)
                && ToolsPanel.tabSupportedFor(ToolsPanel.VIEW_TAB, true), "other Word tabs open");
        check(ToolsPanel.tabLabel(ToolsPanel.DATA_TAB, false).equals("البيانات") && ToolsPanel.tabSupportedFor(ToolsPanel.DATA_TAB, false),
                "sheet data tab unchanged");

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
                Control.VIEW_SHOW_SHEET, Control.VIEW_DARK_MODE, Control.DUPLICATES,
                Control.ALIGN_TOP, Control.ALIGN_MIDDLE, Control.ALIGN_BOTTOM, Control.FORMAT_PAINTER,
                Control.INSERT_NOTE, Control.INSERT_HYPERLINK, Control.INSERT_PICTURE_CELL, Control.INSERT_PICTURE_OVER,
                Control.INSERT_SHAPE, Control.INSERT_TEXTBOX,
                Control.SUBSCRIPT, Control.SUPERSCRIPT, Control.EXPORT_PDF};
        for (Control c : working) check(ToolsPanel.supported(c), c + " works");

        // Controls the app cannot do yet are greyed.
        Control[] greyed = {Control.CELL_FORMAT_MORE,
                // Shown greyed until it is built: recalculation needs a formula engine.
                Control.DATA_RECALC};
        // Built this round: a device font face, the cell styles, a chart preview, the range figures and a row mark.
        Control[] built = {Control.FONT_NAME, Control.CELL_STYLE, Control.INSERT_CHART, Control.INSERT_FUNCTION,
                Control.CONDITIONAL_FORMAT,
                // Built with the copy-only moves: rows, columns and cells are inserted and deleted in the working copy.
                Control.ROW_ADD, Control.ROW_DELETE, Control.COLUMN_ADD, Control.COLUMN_DELETE,
                // Built on the screen only: a column or row sized by a fixed step from the menu, never written to the file.
                Control.COLUMN_WIDER, Control.COLUMN_NARROWER, Control.ROW_TALLER, Control.ROW_SHORTER,
                Control.INSERT_CELL, Control.DELETE_CELL,
                // Built on the copy: text to columns, data rules and sheet protection.
                Control.TEXT_TO_COLUMNS, Control.VALIDATION, Control.CELL_PROTECT,
                // Built on the screen: copy one cell and paste it, with its formula moved by the offset.
                Control.COPY_CELL, Control.PASTE_CELL,
                // Built as a screen-only pivot of the marked range: it is shown, never written into the file.
                Control.INSERT_PIVOT};
        for (Control c : built) check(ToolsPanel.supported(c) && ToolsPanel.reason(c).isEmpty(), c + " works, no reason");
        for (Control c : greyed) check(!ToolsPanel.supported(c), c + " is greyed");

        // Every greyed control says why, in its own line; a working control has no reason.
        for (Control c : Control.values()) {
            if (ToolsPanel.supported(c)) {
                check(ToolsPanel.reason(c).isEmpty(), c + " works, so no reason");
            } else if (!c.name().startsWith("WORD_")) {
                // The Word Insert items are sheet-greyed only; their reasons are checked for a Word file below.
                String r = ToolsPanel.reason(c);
                check(r != null && !r.trim().isEmpty(), c + " greyed has a reason");
                check(!ToolsPanel.NOT_YET.equals(r), c + " greyed has its own reason, not the generic one");
                check(!r.matches(".*(parser|workflow|model|overlay|ToolsPanel|test|Toolspanel).*"), c + " reason has no internal word");
            }
        }
        check(ToolsPanel.supported(Control.INSERT_SHAPE) && ToolsPanel.supported(Control.INSERT_TEXTBOX), "shape and text box work");

        // A pick keeps the panel open on every tab. Only the keyboard and the screen rotation close it, and only when they work.
        Control[] homeTab = {Control.BOLD, Control.UNDERLINE, Control.BORDER_ALL, Control.FONT_NAME, Control.CELL_STYLE,
                Control.COLOUR_MORE, Control.BORDER_MORE, Control.NUMBER_MORE, Control.CELL_FORMAT_MORE};
        Control[] viewTab = {Control.VIEW_FULL_SCREEN, Control.VIEW_ROTATE, Control.VIEW_FILTER, Control.VIEW_SEARCH,
                Control.VIEW_TOTALS, Control.VIEW_GO_TO, Control.VIEW_HIGHLIGHT, Control.VIEW_FREEZE,
                Control.VIEW_HIDE_GRID, Control.VIEW_HIDE_HEADINGS, Control.VIEW_SHOW_SHEET, Control.VIEW_DARK_MODE};
        Control[] insertTab = {Control.INSERT_CELL, Control.COLUMN_ADD, Control.ROW_ADD,
                Control.INSERT_PICTURE_CELL, Control.INSERT_PICTURE_OVER, Control.INSERT_SHAPE, Control.INSERT_TEXTBOX,
                Control.INSERT_CHART, Control.INSERT_NOTE, Control.INSERT_FUNCTION, Control.INSERT_PIVOT,
                Control.INSERT_HYPERLINK};
        Control[] dataTab = {Control.SORT_ASC, Control.SORT_DESC, Control.TABLE_FILTER, Control.DUPLICATES,
                Control.CONDITIONAL_FORMAT, Control.TEXT_TO_COLUMNS, Control.VALIDATION, Control.AUTO_SUM,
                Control.DATA_RECALC, Control.DATA_NAME, Control.EXPORT_PDF};
        for (Control c : homeTab) check(!ToolsPanel.closesOnPick(c), "Home " + c + " keeps the panel open");
        for (Control c : viewTab) {
            boolean closes = c == Control.VIEW_ROTATE;
            check(ToolsPanel.closesOnPick(c) == closes, "View " + c + (closes ? " closes the panel" : " keeps the panel open"));
        }
        for (Control c : insertTab) check(!ToolsPanel.closesOnPick(c), "Insert " + c + " keeps the panel open");
        for (Control c : dataTab) check(!ToolsPanel.closesOnPick(c), "Data " + c + " keeps the panel open");
        check(ToolsPanel.closesOnPick(Control.VIEW_ROTATE), "rotate closes the panel: its height is set for the old screen");
        check(ToolsPanel.closesOnPick(Control.KEYBOARD), "keyboard closes the panel: the typing box would sit under it");
        check(!ToolsPanel.closesOnPick(Control.VIEW_SEARCH), "View search keeps the panel open");
        check(!ToolsPanel.closesOnPick(Control.VIEW_FILTER) && !ToolsPanel.closesOnPick(Control.TABLE_FILTER),
                "filter keeps the panel open on View and Data");
        // Across the whole panel, exactly these two controls close it on a pick.
        for (Control c : Control.values()) {
            boolean closes = c == Control.KEYBOARD || c == Control.VIEW_ROTATE;
            check(ToolsPanel.closesOnPick(c) == closes, c + " closes the panel only when it is one of the two deliberate closes");
        }
        // A greyed control on any tab keeps the panel open, and says why.
        for (Control c : new Control[]{Control.DATA_RECALC}) {
            check(!ToolsPanel.supported(c) && !ToolsPanel.closesOnPick(c) && !ToolsPanel.reason(c).isEmpty(),
                    c + " greyed: panel stays open and the reason is shown");
        }

        // A Word file: Close, the Home tab and the controls the Word copy takes work; everything else is greyed.
        // Every Insert item of the Word file works except the scan, which stays greyed with its own reason (camera).
        // Wrap and the sheet-only View items (freeze, grid, headings) stay greyed with their own reasons.
        for (Control c : Control.values()) {
            boolean ok = c == Control.CLOSE || c == Control.TAB_HOME || c == Control.WORD_PICTURE || c == Control.WORD_TABLE
                    || c == Control.WORD_BLANK_PAGE || c == Control.WORD_NOTE || c == Control.WORD_SHAPE
                    || c == Control.WORD_TEXTBOX || c == Control.WORD_BLANK_PORTRAIT || c == Control.WORD_BLANK_LANDSCAPE
                    || c == Control.WORD_BREAKS || c == Control.WORD_PAGE_NUMBER || c == Control.WORD_HEADER_FOOTER
                    || c == Control.WORD_FOOTNOTE || c == Control.WORD_ENDNOTE
                    || c == Control.BOLD || c == Control.ITALIC
                    || c == Control.UNDERLINE || c == Control.ALIGN_LEFT || c == Control.ALIGN_CENTER || c == Control.ALIGN_RIGHT
                    || c == Control.FONT_SIZE_UP || c == Control.FONT_SIZE_DOWN || c == Control.FILL_COLOUR
                    || c == Control.BORDER_ALL || c == Control.MERGE || c == Control.VIEW_SEARCH || c == Control.VIEW_GO_TO
                    || c == Control.VIEW_DARK_MODE || c == Control.VIEW_ROTATE || c == Control.VIEW_FULL_SCREEN
                    || c == Control.WORD_BG_NONE || c == Control.WORD_PAGE_PROGRESS
                    || c == Control.WORD_BG_PEACH || c == Control.WORD_BG_BLUE || c == Control.WORD_BG_GREY
                    || c == Control.WORD_BG_BLACK || WORD_HOME_WORKS.contains(c);
            check(ToolsPanel.supportedFor(c, true) == ok, c + " for a Word file: " + (ok ? "works" : "greyed"));
            check(ToolsPanel.reasonFor(c, true).isEmpty() == ok, c + " for a Word file: reason only when greyed");
            boolean closes = c == Control.VIEW_ROTATE || c == Control.WORD_BG_PEACH || c == Control.WORD_BG_BLUE
                    || c == Control.WORD_BG_GREY || c == Control.WORD_BG_BLACK || c == Control.WORD_BG_NONE;
            check(ToolsPanel.closesOnPickFor(c, true) == closes,
                    c + " closes the panel for a Word file only when it is rotation or a page colour");
        }
        check(ToolsPanel.supportedFor(Control.STRIKE, true) && ToolsPanel.reasonFor(Control.STRIKE, true).isEmpty(), "strike works for Word");
        check(ToolsPanel.supportedFor(Control.COLOUR_YELLOW, true), "yellow colour works for Word");
        check(ToolsPanel.supportedFor(Control.WORD_HIGHLIGHT_YELLOW, true), "highlight works for Word");
        check(ToolsPanel.supportedFor(Control.WORD_LIST_BULLET, true) && !ToolsPanel.closesOnPickFor(Control.WORD_LIST_BULLET, true),
                "list works for Word and keeps the panel open");
        check(ToolsPanel.supportedFor(Control.FORMAT_PAINTER, true) == false, "format painter stays greyed for Word");
        check(ToolsPanel.reasonFor(Control.FONT_SIZE_UP, true).isEmpty() && ToolsPanel.supportedFor(Control.FONT_SIZE_UP, true),
                "font size works for Word");
        check(ToolsPanel.reasonFor(Control.WRAP, true).equals(ToolsPanel.WORD_WRAP_REASON), "wrap says Word already wraps");
        for (Control c : new Control[]{Control.VIEW_FREEZE, Control.VIEW_HIDE_GRID, Control.VIEW_HIDE_HEADINGS}) {
            check(ToolsPanel.reasonFor(c, true).equals(ToolsPanel.WORD_SHEET_REASON), c + " says it is for sheets");
        }
        check(ToolsPanel.closesOnPickFor(Control.VIEW_ROTATE, true), "rotation for Word closes the panel before the turn");
        // The View tab of a Word file: the greyed items say why, with no internal word.
        Control[] wordViewGreyed = {Control.WORD_VIEW_EYE, Control.WORD_BG_MORE, Control.WORD_PAGE_TURN, Control.WORD_BOOKMARK,
                Control.WORD_OUTLINE, Control.WORD_THUMBNAILS};
        java.util.Set<String> wordViewReasons = new java.util.HashSet<>();
        for (Control c : wordViewGreyed) {
            String r = ToolsPanel.reasonFor(c, true);
            check(!ToolsPanel.supportedFor(c, true) && r != null && !r.trim().isEmpty() && !ToolsPanel.NOT_YET.equals(r),
                    c + " for a Word file is greyed with its own reason");
            check(!r.matches(".*(parser|workflow|model|overlay|ToolsPanel|test|Toolspanel).*"), c + " reason has no internal word");
            wordViewReasons.add(r);
        }
        check(wordViewReasons.size() == 6, "greyed View items of a Word file give six distinct reasons");
        for (Control c : new Control[]{Control.WORD_PAGE_PROGRESS, Control.WORD_BG_PEACH, Control.WORD_BG_BLUE,
                Control.WORD_BG_GREY, Control.WORD_BG_BLACK}) {
            check(ToolsPanel.supportedFor(c, true) && ToolsPanel.reasonFor(c, true).isEmpty(), c + " works for a Word file");
        }
        check(ToolsPanel.supportedFor(Control.WORD_BG_NONE, true) && ToolsPanel.reasonFor(Control.WORD_BG_NONE, true).isEmpty(),
                "no-colour page background works for Word");
        check(ToolsPanel.reasonFor(Control.WORD_VIEW_EYE, true).equals(ToolsPanel.WORD_EYE_REASON), "eye protection says why it is greyed");
        // The Home tab keeps its Excel items for a Word file; the no-fill icon is greyed with the Word reason.
        check(!ToolsPanel.supportedFor(Control.WORD_FILL_NONE, true) && !ToolsPanel.closesOnPickFor(Control.WORD_FILL_NONE, true)
                && ToolsPanel.reasonFor(Control.WORD_FILL_NONE, true).equals(ToolsPanel.WORD_REASON), "no fill is greyed for a Word file");
        // The scan is the only Insert item greyed for a Word file, with its own plain reason.
        check(!ToolsPanel.supportedFor(Control.WORD_SCAN, true) && !ToolsPanel.closesOnPickFor(Control.WORD_SCAN, true),
                "scan is greyed for a Word file and keeps the panel open");
        check(ToolsPanel.reasonFor(Control.WORD_SCAN, true).equals(ToolsPanel.WORD_SCAN_REASON), "scan says why it is greyed");
        check(!ToolsPanel.WORD_SCAN_REASON.isEmpty() && ToolsPanel.reason(Control.WORD_SCAN).equals(ToolsPanel.WORD_SCAN_REASON),
                "scan reason shown on the sheet too");
        for (Control c : new Control[]{Control.WORD_PICTURE, Control.WORD_TABLE, Control.WORD_BLANK_PAGE, Control.WORD_NOTE,
                Control.WORD_SHAPE, Control.WORD_TEXTBOX, Control.WORD_BLANK_PORTRAIT, Control.WORD_BLANK_LANDSCAPE,
                Control.WORD_BREAKS, Control.WORD_PAGE_NUMBER, Control.WORD_HEADER_FOOTER, Control.WORD_FOOTNOTE,
                Control.WORD_ENDNOTE}) {
            check(ToolsPanel.supportedFor(c, true) && ToolsPanel.reasonFor(c, true).isEmpty(), c + " works for a Word file");
        }
        check(ToolsPanel.supportedFor(Control.BOLD, false) == ToolsPanel.supported(Control.BOLD), "sheet rules unchanged");
        check(ToolsPanel.reasonFor(Control.DATA_RECALC, false).equals(ToolsPanel.reason(Control.DATA_RECALC)), "sheet reasons unchanged");
        check(ToolsPanel.closesOnPickFor(Control.KEYBOARD, false) && ToolsPanel.closesOnPickFor(Control.VIEW_ROTATE, false),
                "sheet keyboard and rotation still close the panel");

        System.out.println("ToolsPanelTest: " + failed + " failed");
        if (failed > 0) System.exit(1);
    }
}
