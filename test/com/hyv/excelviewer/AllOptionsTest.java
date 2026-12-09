package com.hyv.excelviewer;

import com.hyv.excelviewer.ToolsPanel.Control;
import com.hyv.excelviewer.xlsx.ColumnFilter;
import com.hyv.excelviewer.xlsx.ConditionMark;
import com.hyv.excelviewer.xlsx.Duplicates;
import com.hyv.excelviewer.xlsx.RangeStats;
import com.hyv.excelviewer.xlsx.ScreenLooks;
import com.hyv.excelviewer.xlsx.SheetMove;
import com.hyv.excelviewer.xlsx.SheetPivot;
import com.hyv.excelviewer.xlsx.SheetRules;
import com.hyv.excelviewer.xlsx.Workbook;

import java.io.File;
import java.nio.file.Files;
import java.nio.file.Paths;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Comparator;
import java.util.EnumSet;
import java.util.List;
import java.util.Set;

/**
 * Walks every option on the tools panel once: the Home, Insert, View and Data tabs, and the bar at the top.
 *
 * For each option it checks the panel rules: a working option has no reason, a greyed option has its own plain reason,
 * and only the keyboard and the screen rotation close the panel on a pick. For each working option the host can reach,
 * it makes the same engine or screen-look call the tool makes, on the sample workbook, and checks the result.
 *
 * The tool actions live in the Android screen code, which the host cannot run, so the calls are made directly with the
 * arguments the screen passes. Options that only act on the phone screen are listed as needing a phone check. Options
 * with their own host test are listed with that test's name. Nothing here is a device test.
 *
 * Takes the path of sample.xlsx. Run with test.sh.
 */
public final class AllOptionsTest {

    static int passes = 0, failures = 0, warnings = 0;
    static final List<String> failed = new ArrayList<>();

    /** Where the test writes its cells: far from the sample data. */
    static final int R = 400, C = 30;

    static final String[] DARIJA = {"غادي", "دابا", "بزاف", "ماشي", "كاين", "واش", "ما يتكتبش"};

    /** The four tabs, as the screen code places the buttons (MainActivity tool builders). */
    static final String[] HOME = {"SUBSCRIPT", "SUPERSCRIPT", "STRIKE", "UNDERLINE", "ITALIC", "BOLD",
            "FONT_SIZE_UP", "FONT_SIZE_DOWN", "COLOUR_MORE", "COLOUR_BLUE", "COLOUR_GREEN", "COLOUR_ORANGE",
            "COLOUR_RED", "COLOUR_BLACK", "FORMAT_PAINTER", "FILL_COLOUR", "ALIGN_LEFT", "ALIGN_CENTER", "ALIGN_RIGHT",
            "ALIGN_TOP", "ALIGN_MIDDLE", "ALIGN_BOTTOM", "INDENT_LESS", "INDENT_MORE", "BORDER_MORE", "BORDER_NONE",
            "BORDER_OUTER", "BORDER_ALL", "DECIMAL_MORE", "DECIMAL_LESS", "NUMBER_COMMA", "NUMBER_PERCENT",
            "NUMBER_CURRENCY", "NUMBER_MORE", "MERGE", "WRAP", "INSERT_CELL", "DELETE_CELL", "CELL_STYLE", "CELL_CLEAR",
            "CELL_PROTECT", "COPY_CELL", "PASTE_CELL", "ROW_ADD", "ROW_DELETE", "COLUMN_ADD", "COLUMN_DELETE",
            "COLUMN_WIDER", "COLUMN_NARROWER", "ROW_TALLER", "ROW_SHORTER", "RANGE_MARK", "RANGE_CLEAR"};
    static final String[] INSERT = {"COLUMN_ADD", "ROW_ADD", "INSERT_CELL", "INSERT_PICTURE_CELL",
            "INSERT_PICTURE_OVER", "INSERT_SHAPE", "INSERT_TEXTBOX", "INSERT_CHART", "INSERT_NOTE", "INSERT_FUNCTION",
            "INSERT_PIVOT", "INSERT_HYPERLINK"};
    static final String[] VIEW = {"VIEW_FULL_SCREEN", "VIEW_ROTATE", "VIEW_FILTER", "VIEW_SEARCH", "VIEW_TOTALS",
            "VIEW_GO_TO", "VIEW_HIGHLIGHT", "VIEW_FREEZE", "VIEW_HIDE_GRID", "VIEW_HIDE_HEADINGS", "VIEW_SHOW_SHEET",
            "VIEW_DARK_MODE"};
    static final String[] DATA = {"SORT_ASC", "SORT_DESC", "TABLE_FILTER", "DUPLICATES", "CONDITIONAL_FORMAT",
            "TEXT_TO_COLUMNS", "VALIDATION", "AUTO_SUM", "DATA_RECALC", "DATA_NAME", "EXPORT_PDF"};
    /** The bar at the top of the panel, shown on every tab. */
    static final String[] BAR = {"KEYBOARD", "CLOSE"};

    /** Greyed on purpose: each shows its own reason and changes nothing. */
    static final Set<Control> GREYED_EXPECTED = EnumSet.of(Control.CELL_FORMAT_MORE, Control.DATA_RECALC,
            Control.WORD_FILL_NONE);

    /** Insert items that exist only on the Insert tab of a Word file: not sheet options, so not in the sheet greyed set. */
    static final Set<Control> WORD_ONLY = EnumSet.of(Control.WORD_PICTURE, Control.WORD_TABLE, Control.WORD_BLANK_PAGE,
            Control.WORD_NOTE, Control.WORD_SHAPE, Control.WORD_TEXTBOX, Control.WORD_SCAN, Control.WORD_BLANK_PORTRAIT,
            Control.WORD_BLANK_LANDSCAPE, Control.WORD_BREAKS, Control.WORD_PAGE_NUMBER, Control.WORD_HEADER_FOOTER,
            Control.WORD_FOOTNOTE, Control.WORD_ENDNOTE);

    /** Items that exist only on the View tab of a Word file, greyed with their own reasons (see ToolsPanel). */
    static final Set<Control> WORD_VIEW_ONLY = EnumSet.of(Control.WORD_VIEW_EYE, Control.WORD_PAGE_PROGRESS, Control.WORD_BG_MORE,
            Control.WORD_BG_PEACH, Control.WORD_BG_BLUE, Control.WORD_BG_GREY, Control.WORD_BG_BLACK, Control.WORD_BG_NONE,
            Control.WORD_PAGE_TURN, Control.WORD_BOOKMARK, Control.WORD_OUTLINE, Control.WORD_THUMBNAILS);

    /** Home items that exist only on the Home tab of a Word file, greyed with their own group reason (see ToolsPanel). */
    static final Set<Control> WORD_HOME_ONLY = EnumSet.of(Control.COLOUR_YELLOW,
            Control.WORD_SCRIPT_MORE, Control.WORD_FONT_MORE, Control.WORD_STYLE_MORE, Control.WORD_STYLE_NORMAL,
            Control.WORD_STYLE_HEADING3, Control.WORD_STYLE_HEADING2, Control.WORD_STYLE_HEADING1,
            Control.WORD_COPY_FORMAT, Control.WORD_PASTE_FORMAT, Control.WORD_HIGHLIGHT_MORE, Control.WORD_HIGHLIGHT_NONE,
            Control.WORD_HIGHLIGHT_YELLOW, Control.WORD_HIGHLIGHT_GREEN, Control.WORD_HIGHLIGHT_CYAN,
            Control.WORD_HIGHLIGHT_MAGENTA, Control.WORD_TEXT_DIRECTION, Control.WORD_ALIGN_JUSTIFY,
            Control.WORD_LINE_SPACING, Control.WORD_PARAGRAPH_LAYOUT, Control.WORD_PARAGRAPH_FORMAT,
            Control.WORD_DIR_LTR, Control.WORD_DIR_RTL, Control.WORD_LIST_NONE, Control.WORD_LIST_BULLET,
            Control.WORD_LIST_HOLLOW, Control.WORD_LIST_NUMBER, Control.WORD_LIST_MORE, Control.WORD_LIST_DECREASE,
            Control.WORD_LIST_INCREASE, Control.WORD_LIST_CONTINUE, Control.WORD_LIST_RESTART, Control.WORD_AUTO_NUMBER);

    /** Working options the host runs against the engine or the screen look. Each one has a case in engine(). */
    static final Set<Control> ENGINE = EnumSet.of(
            Control.BOLD, Control.ITALIC, Control.UNDERLINE, Control.STRIKE, Control.SUBSCRIPT, Control.SUPERSCRIPT,
            Control.FONT_SIZE_UP, Control.FONT_SIZE_DOWN, Control.FONT_NAME, Control.COLOUR_MORE, Control.COLOUR_BLUE,
            Control.COLOUR_GREEN, Control.COLOUR_ORANGE, Control.COLOUR_RED, Control.COLOUR_BLACK, Control.FILL_COLOUR,
            Control.FORMAT_PAINTER, Control.ALIGN_LEFT, Control.ALIGN_CENTER, Control.ALIGN_RIGHT, Control.ALIGN_TOP,
            Control.ALIGN_MIDDLE, Control.ALIGN_BOTTOM, Control.INDENT_LESS, Control.INDENT_MORE, Control.WRAP,
            Control.CELL_STYLE, Control.CELL_CLEAR, Control.BORDER_NONE, Control.BORDER_ALL, Control.BORDER_OUTER,
            Control.BORDER_MORE, Control.NUMBER_CURRENCY, Control.NUMBER_PERCENT, Control.NUMBER_COMMA,
            Control.NUMBER_MORE, Control.DECIMAL_MORE, Control.DECIMAL_LESS, Control.MERGE, Control.INSERT_CELL,
            Control.DELETE_CELL, Control.ROW_ADD, Control.ROW_DELETE, Control.COLUMN_ADD, Control.COLUMN_DELETE,
            Control.CELL_PROTECT, Control.TEXT_TO_COLUMNS, Control.VALIDATION, Control.DUPLICATES,
            Control.CONDITIONAL_FORMAT, Control.SORT_ASC, Control.SORT_DESC, Control.TABLE_FILTER, Control.VIEW_FILTER,
            Control.AUTO_SUM, Control.INSERT_FUNCTION, Control.INSERT_CHART, Control.INSERT_PIVOT,
            Control.VIEW_SHOW_SHEET, Control.COPY_CELL, Control.PASTE_CELL);

    /** Working options with their own host test, which test.sh runs under the name given. */
    static final String[][] OTHER_TESTS = {
            {"VIEW_SEARCH", "CellSearchTest"}, {"DATA_NAME", "NamedRangeTest"}, {"EXPORT_PDF", "PdfExportTest"},
            {"INSERT_NOTE", "NotesLinksTest"}, {"INSERT_HYPERLINK", "NotesLinksTest"},
            {"INSERT_PICTURE_CELL", "SheetPicturesTest"}, {"INSERT_PICTURE_OVER", "SheetPicturesTest"},
            {"INSERT_SHAPE", "SheetTextTest"}, {"INSERT_TEXTBOX", "SheetTextTest"},
            {"VIEW_SHOW_SHEET", "SheetSwitchTest"}, {"VIEW_DARK_MODE", "DarkModeTest"},
            {"COLUMN_WIDER", "ResizeTest"}, {"COLUMN_NARROWER", "ResizeTest"}, {"ROW_TALLER", "ResizeTest"},
            {"ROW_SHORTER", "ResizeTest"}};

    static void check(String what, String error) {
        if (error == null) passes++;
        else {
            failures++;
            failed.add(what + ": " + error);
            System.out.println("FAIL " + what + ": " + error);
        }
    }

    static void warn(String what) {
        warnings++;
        System.out.println("WARN " + what);
    }

    /** The text of a copied cell, in the form the cell tests use: n: number, s: text, f: formula. */
    static String cvText(Workbook.CellValue v) {
        if (v == null) return "null";
        if (v.formula != null) return v.formulaPlain ? "f:" + v.formula : "unsafe";
        if (v.type == Workbook.T_NUM) return "n:" + (v.num == Math.rint(v.num) ? String.valueOf((long) v.num) : String.valueOf(v.num));
        if (v.type == Workbook.T_STR) return "s:" + v.text;
        return "_";
    }

    static String eq(Object want, Object got) {
        boolean ok = want == null ? got == null : want.equals(got);
        return ok ? null : "expected [" + want + "] got [" + got + "]";
    }

    static String text(Workbook wb, Workbook.Sheet sh, int r, int c) {
        Workbook.Cell cell = sh.cell(r, c);
        return cell == null ? "" : wb.displayText(cell);
    }

    /** Sets a test cell. A refusal here is a broken test, so it stops the run rather than passing silently. */
    static void put(Workbook wb, Workbook.Sheet sh, int r, int c, String v) {
        String e = wb.setValue(sh, r, c, v);
        if (e != null) throw new IllegalStateException("test cell not set: " + e);
    }

    /** Applies one screen change to one cell. */
    static String shade(ScreenLooks looks, int r, int c, java.util.function.Consumer<ScreenLooks.Look> change) {
        return looks.setRange(0, r, c, r, c, change) ? null : "the screen change was refused";
    }

    /** The style as the phone shows it: the file's style with the screen change on top. */
    static Workbook.Style shown(Workbook wb, Workbook.Sheet sh, ScreenLooks looks, int r, int c) {
        return ScreenLooks.apply(wb.styleAt(sh, r, c), looks.get(0, r, c));
    }

    static boolean flag(Workbook.Style s, Control c) {
        switch (c) {
            case BOLD: return s.bold;
            case ITALIC: return s.italic;
            case UNDERLINE: return s.underline;
            case STRIKE: return s.strike;
            default: throw new IllegalStateException("not a text flag: " + c);
        }
    }

    static String lookEmpty(ScreenLooks.Look l) {
        boolean any = l.bold != null || l.fontColor != null || l.fillColor != null || l.wrap != null
                || l.halign != null || l.italic != null || l.underline != null || l.strike != null
                || l.valign != null || l.fontSize != null || l.indent != null || l.script != null || l.fontFace != null;
        return any ? null : "the look sets nothing";
    }

    /**
     * Runs the call the tool makes for one option on a fresh copy of the sample. Returns null when it works, else the
     * problem. An option with no case here throws, so a new working option cannot pass silently.
     */
    static String engine(Control c, byte[] bytes) throws Exception {
        byte[] before = bytes.clone();
        Workbook wb = Workbook.load(bytes);
        Workbook.Sheet sh = wb.sheets.get(0);
        ScreenLooks looks = new ScreenLooks();
        put(wb, sh, R, C, "1");
        String err = null;
        switch (c) {
            case BOLD: case ITALIC: case UNDERLINE: case STRIKE: {
                err = shade(looks, R, C, l -> {
                    if (c == Control.BOLD) l.bold = true;
                    else if (c == Control.ITALIC) l.italic = true;
                    else if (c == Control.UNDERLINE) l.underline = true;
                    else l.strike = true;
                });
                if (err == null) err = eq(true, flag(shown(wb, sh, looks, R, C), c));
                if (err == null) err = eq(false, flag(wb.styleAt(sh, R, C), c)); // the file itself is not changed
                break;
            }
            case SUBSCRIPT: case SUPERSCRIPT: {
                final String want = c == Control.SUBSCRIPT ? "sub" : "super";
                err = shade(looks, R, C, l -> l.script = want);
                if (err == null) err = eq(want, shown(wb, sh, looks, R, C).script);
                if (err == null) err = eq("none", wb.styleAt(sh, R, C).script);
                break;
            }
            case FONT_SIZE_UP: case FONT_SIZE_DOWN: {
                int cur = Math.round(wb.styleAt(sh, R, C).fontSize);
                final int next = cur + (c == Control.FONT_SIZE_UP ? 1 : -1);
                err = shade(looks, R, C, l -> l.fontSize = (float) next);
                if (err == null) err = eq(next, Math.round(shown(wb, sh, looks, R, C).fontSize));
                if (err == null) err = eq(cur, Math.round(wb.styleAt(sh, R, C).fontSize));
                break;
            }
            case FONT_NAME: {
                err = shade(looks, R, C, l -> l.fontFace = ScreenLooks.FONT_FACES[2]);
                if (err == null) err = eq(ScreenLooks.FONT_FACES[2], shown(wb, sh, looks, R, C).fontFace);
                break;
            }
            case COLOUR_MORE: case COLOUR_BLUE: case COLOUR_GREEN: case COLOUR_ORANGE: case COLOUR_RED: case COLOUR_BLACK: {
                // The "more" choice is checked with the last colour in the list (purple).
                int idx = c == Control.COLOUR_BLUE ? 3 : c == Control.COLOUR_GREEN ? 2 : c == Control.COLOUR_ORANGE ? 4
                        : c == Control.COLOUR_RED ? 1 : c == Control.COLOUR_BLACK ? 0 : 5;
                final int colour = ScreenLooks.FONT_COLOURS[idx];
                err = shade(looks, R, C, l -> l.fontColor = colour);
                if (err == null) err = eq(colour, shown(wb, sh, looks, R, C).fontColor);
                break;
            }
            case FILL_COLOUR: {
                final int fill = ScreenLooks.FILL_COLOURS[1];
                err = shade(looks, R, C, l -> l.fillColor = fill);
                if (err == null) err = eq(fill, shown(wb, sh, looks, R, C).fillColor);
                if (err == null) err = eq(0, wb.styleAt(sh, R, C).fillColor);
                break;
            }
            case FORMAT_PAINTER: {
                // Paint from the first cell to the second: the second cell takes the first cell's shown look.
                err = shade(looks, R, C, l -> { l.bold = true; l.fontColor = ScreenLooks.FONT_COLOURS[1]; });
                ScreenLooks.Look painted = new ScreenLooks.Look();
                ScreenLooks.copyLook(shown(wb, sh, looks, R, C), painted);
                put(wb, sh, R, C + 1, "2");
                if (err == null) err = shade(looks, R, C + 1, l -> { l.bold = painted.bold; l.fontColor = painted.fontColor; });
                if (err == null) err = eq(true, shown(wb, sh, looks, R, C + 1).bold);
                if (err == null) err = eq(ScreenLooks.FONT_COLOURS[1], shown(wb, sh, looks, R, C + 1).fontColor);
                break;
            }
            case ALIGN_LEFT: case ALIGN_CENTER: case ALIGN_RIGHT: {
                final String h = c == Control.ALIGN_LEFT ? "left" : c == Control.ALIGN_CENTER ? "center" : "right";
                err = shade(looks, R, C, l -> l.halign = h);
                if (err == null) err = eq(h, shown(wb, sh, looks, R, C).halign);
                break;
            }
            case ALIGN_TOP: case ALIGN_MIDDLE: case ALIGN_BOTTOM: {
                final String v = c == Control.ALIGN_TOP ? "top" : c == Control.ALIGN_MIDDLE ? "center" : "bottom";
                err = shade(looks, R, C, l -> l.valign = v);
                if (err == null) err = eq(v, shown(wb, sh, looks, R, C).valign);
                break;
            }
            case INDENT_MORE: case INDENT_LESS: {
                err = shade(looks, R, C, l -> l.indent = 2); // start at level 2 so both directions show a change
                int cur = looks.get(0, R, C).indent;
                final int next = Math.max(0, Math.min(15, cur + (c == Control.INDENT_MORE ? 1 : -1)));
                if (err == null) err = shade(looks, R, C, l -> l.indent = next);
                if (err == null) err = eq(next, shown(wb, sh, looks, R, C).indent);
                break;
            }
            case WRAP: {
                err = shade(looks, R, C, l -> l.wrap = true);
                if (err == null) err = eq(true, shown(wb, sh, looks, R, C).wrap);
                if (err == null) err = eq(false, wb.styleAt(sh, R, C).wrap);
                break;
            }
            case CELL_STYLE: {
                for (int i = 0; i < ScreenLooks.PRESET_NAMES.length && err == null; i++) {
                    ScreenLooks.Look l = new ScreenLooks.Look();
                    ScreenLooks.overlay(ScreenLooks.preset(i), l);
                    err = lookEmpty(l);
                }
                if (err == null) err = shade(looks, R, C, l -> ScreenLooks.overlay(ScreenLooks.preset(0), l));
                if (err == null) err = eq(true, shown(wb, sh, looks, R, C).bold);
                if (err == null) err = eq(18f, shown(wb, sh, looks, R, C).fontSize);
                break;
            }
            case CELL_CLEAR: {
                err = shade(looks, R, C, l -> l.bold = true);
                if (err == null && !looks.clearRange(0, R, C, R, C)) err = "the range was not cleared";
                if (err == null) err = eq(false, shown(wb, sh, looks, R, C).bold);
                break;
            }
            case BORDER_ALL: case BORDER_NONE: case BORDER_OUTER: case BORDER_MORE: {
                put(wb, sh, R, C + 1, "2");
                put(wb, sh, R + 1, C, "3");
                put(wb, sh, R + 1, C + 1, "4");
                if (c == Control.BORDER_ALL) {
                    if (!wb.setBorders(sh, R, C, R + 1, C + 1, Workbook.BorderMode.ALL)) err = "border change refused";
                    if (err == null) err = eq(15, wb.styleAt(sh, R + 1, C + 1).borders);
                } else if (c == Control.BORDER_NONE) {
                    wb.setBorders(sh, R, C, R + 1, C + 1, Workbook.BorderMode.ALL);
                    if (!wb.setBorders(sh, R, C, R + 1, C + 1, Workbook.BorderMode.NONE)) err = "border removal refused";
                    if (err == null) err = eq(0, wb.styleAt(sh, R, C).borders);
                } else if (c == Control.BORDER_OUTER) {
                    if (!wb.setBorders(sh, R, C, R + 1, C + 1, Workbook.BorderMode.OUTLINE)) err = "outline refused";
                    if (err == null) err = eq(5, wb.styleAt(sh, R, C).borders);                  // left and top
                    if (err == null) err = eq(10, wb.styleAt(sh, R + 1, C + 1).borders);         // right and bottom
                } else {
                    // The "more" choice is checked with one edge: the top border of one cell.
                    if (!wb.setBorders(sh, R, C, R, C, Workbook.BorderMode.TOP)) err = "top border refused";
                    if (err == null) err = eq(4, wb.styleAt(sh, R, C).borders);
                }
                if (err == null) {
                    Workbook back = Workbook.load(wb.toBytes());
                    err = eq(wb.styleAt(sh, R, C).borders, back.styleAt(back.sheets.get(0), R, C).borders);
                }
                break;
            }
            case NUMBER_CURRENCY: case NUMBER_PERCENT: case NUMBER_COMMA: case NUMBER_MORE: {
                String code, value, want;
                if (c == Control.NUMBER_CURRENCY) { code = "$#,##0.00"; value = "1234.5"; want = "$1,234.50"; }
                else if (c == Control.NUMBER_PERCENT) { code = "0%"; value = "0.25"; want = "25%"; }
                else if (c == Control.NUMBER_COMMA) { code = "#,##0.00"; value = "1234.5"; want = "1,234.50"; }
                else { code = "0.000"; value = "2"; want = "2.000"; } // the "more" choice
                put(wb, sh, R, C, value);
                if (!wb.setNumberFormat(sh, R, C, R, C, code)) err = "format refused";
                if (err == null) err = eq(code, wb.styleAt(sh, R, C).numFmtCode);
                if (err == null) err = eq(want, text(wb, sh, R, C));
                if (err == null) {
                    Workbook back = Workbook.load(wb.toBytes());
                    err = eq(want, text(back, back.sheets.get(0), R, C));
                }
                break;
            }
            case DECIMAL_MORE: case DECIMAL_LESS: {
                boolean more = c == Control.DECIMAL_MORE;
                put(wb, sh, R, C, "2.5");
                if (!wb.setNumberFormat(sh, R, C, R, C, more ? "0.0" : "0.00")) err = "format refused";
                if (err == null && !wb.changeDecimals(sh, R, C, R, C, more)) err = "decimal change refused";
                if (err == null) err = eq(more ? "2.50" : "2.5", text(wb, sh, R, C));
                break;
            }
            case MERGE: {
                if (!wb.mergeRange(sh, R, C, R, C + 2)) err = "merge refused";
                if (err == null) err = eq(false, Workbook.mergeAt(sh, R, C + 1) == null);
                if (err == null) {
                    Workbook back = Workbook.load(wb.toBytes());
                    err = eq(false, Workbook.mergeAt(back.sheets.get(0), R, C + 1) == null);
                }
                if (err == null && !wb.unmergeAt(sh, R, C)) err = "unmerge refused";
                if (err == null) err = eq(true, Workbook.mergeAt(sh, R, C) == null);
                break;
            }
            case INSERT_CELL: {
                put(wb, sh, R + 1, C, "b");
                err = SheetMove.move(wb, sh, SheetMove.MOVE_DOWN, R, R, C, C);
                if (err == null) err = eq("1", text(wb, sh, R + 1, C));
                if (err == null) err = eq("b", text(wb, sh, R + 2, C));
                break;
            }
            case DELETE_CELL: {
                put(wb, sh, R + 1, C, "b"); put(wb, sh, R + 2, C, "c");
                err = SheetMove.move(wb, sh, SheetMove.MOVE_UP, R + 1, R + 1, C, C);
                if (err == null) err = eq("c", text(wb, sh, R + 1, C));
                break;
            }
            case ROW_ADD: {
                put(wb, sh, R + 1, C, "b");
                err = SheetMove.move(wb, sh, SheetMove.ROWS_INSERT, R, R, 0, SheetMove.MAX_COLS - 1);
                if (err == null) err = eq("", text(wb, sh, R, C));
                if (err == null) err = eq("b", text(wb, sh, R + 2, C));
                break;
            }
            case ROW_DELETE: {
                put(wb, sh, R + 1, C, "b");
                err = SheetMove.move(wb, sh, SheetMove.ROWS_DELETE, R, R, 0, SheetMove.MAX_COLS - 1);
                if (err == null) err = eq("b", text(wb, sh, R, C));
                break;
            }
            case COLUMN_ADD: {
                put(wb, sh, R, C + 1, "b");
                err = SheetMove.move(wb, sh, SheetMove.COLS_INSERT, 0, SheetMove.MAX_ROWS - 1, C, C);
                if (err == null) err = eq("", text(wb, sh, R, C));       // the new blank column
                if (err == null) err = eq("1", text(wb, sh, R, C + 1)); // old column C moved right
                if (err == null) err = eq("b", text(wb, sh, R, C + 2)); // old column C+1 moved right
                break;
            }
            case COLUMN_DELETE: {
                put(wb, sh, R, C + 1, "b");
                err = SheetMove.move(wb, sh, SheetMove.COLS_DELETE, 0, SheetMove.MAX_ROWS - 1, C, C);
                if (err == null) err = eq("b", text(wb, sh, R, C));
                break;
            }
            case CELL_PROTECT: {
                if (SheetRules.protect(sh, true) != null) err = "protect refused";
                if (err == null) err = eq(true, SheetRules.isProtected(sh));
                // A locked sheet cannot be unprotected here: the change is refused and the sheet stays protected.
                if (err == null && SheetRules.protect(sh, false) == null) err = "unprotect should be refused";
                if (err == null) err = eq(true, SheetRules.isProtected(sh));
                break;
            }
            case TEXT_TO_COLUMNS: {
                put(wb, sh, R, C, "x,y,z");
                String why = SheetRules.splitText(wb, sh, R, R, C, C, ",");
                if (why != null) err = why;
                if (err == null) err = eq("y", text(wb, sh, R, C + 1));
                if (err == null) err = eq("z", text(wb, sh, R, C + 2));
                break;
            }
            case VALIDATION: {
                if (SheetRules.addList(sh, R, C, R, C, "a,b") != null) err = "list rule refused";
                if (err == null && SheetRules.addWhole(sh, R + 1, C, R + 1, C, "0", "5") != null) err = "number rule refused";
                break;
            }
            case DUPLICATES: {
                put(wb, sh, R - 1, C + 8, "اسم"); // header, never marked
                String[] vals = {"x", "y", "x", "y"};
                for (int i = 0; i < vals.length; i++) put(wb, sh, R + i, C + 8, vals[i]);
                err = eq(2, Duplicates.count(Duplicates.repeats(wb, sh, C + 8)));
                break;
            }
            case CONDITIONAL_FORMAT: {
                String[] vals = {"1", "5", "3", "7"};
                for (int i = 0; i < vals.length; i++) put(wb, sh, R + i, C + 9, vals[i]);
                err = eq(2, ConditionMark.count(ConditionMark.mark(sh, C + 9, R, R + 3, ConditionMark.GREATER, 3)));
                break;
            }
            case SORT_ASC: case SORT_DESC: {
                String[] keys = {"b", "a", "c"};
                for (int i = 0; i < keys.length; i++) {
                    put(wb, sh, R + 10 + i, C + 12, keys[i]);
                    put(wb, sh, R + 10 + i, C + 13, String.valueOf(i + 1));
                }
                boolean asc = c == Control.SORT_ASC;
                if (!wb.sortRows(sh, R + 10, C + 12, R + 12, C + 13, C + 12, asc)) err = "sort refused";
                if (err == null) err = eq(asc ? "a" : "c", text(wb, sh, R + 10, C + 12));
                break;
            }
            case TABLE_FILTER: case VIEW_FILTER: {
                String[] vals = {"جدة", "مكة", "جدة"};
                for (int i = 0; i < vals.length; i++) put(wb, sh, R + i, C + 14, vals[i]);
                boolean[] hidden = ColumnFilter.hiddenRows(wb, sh, C + 14, "جدة", R + 3);
                err = eq(false, hidden[R]);
                if (err == null) err = eq(true, hidden[R + 1]);
                if (err == null) err = eq(false, hidden[R + 2]);
                break;
            }
            case AUTO_SUM: {
                for (int i = 0; i < 3; i++) put(wb, sh, R + i, C + 15, String.valueOf(i + 1));
                err = eq(6.0, Workbook.sumRange(sh, R, C + 15, R + 2, C + 15)[0]);
                break;
            }
            case INSERT_FUNCTION: {
                for (int i = 0; i < 3; i++) put(wb, sh, R + i, C + 15, String.valueOf(i + 1));
                err = eq(6.0, RangeStats.compute(sh, RangeStats.SUM, R, C + 15, R + 2, C + 15));
                if (err == null) err = eq(2.0, RangeStats.compute(sh, RangeStats.AVERAGE, R, C + 15, R + 2, C + 15));
                if (err == null) err = eq(1.0, RangeStats.compute(sh, RangeStats.MIN, R, C + 15, R + 2, C + 15));
                if (err == null) err = eq(3.0, RangeStats.compute(sh, RangeStats.MAX, R, C + 15, R + 2, C + 15));
                if (err == null) err = eq(3.0, RangeStats.compute(sh, RangeStats.COUNT, R, C + 15, R + 2, C + 15));
                break;
            }
            case INSERT_CHART: {
                // Only the numbers a chart would draw are checked; the drawing itself needs a phone.
                for (int i = 0; i < 3; i++) put(wb, sh, R + i, C + 15, String.valueOf(i + 1));
                double[] col = RangeStats.column(sh, C + 15, R, R + 2);
                err = eq(3, col.length);
                if (err == null) err = eq(6.0, col[0] + col[1] + col[2]);
                break;
            }
            case INSERT_PIVOT: {
                // Row R is the header, which the pivot skips. Rows R+1..R+3 hold labels a, b, a and values 1, 2, 3.
                put(wb, sh, R, C + 16, "اسم");
                put(wb, sh, R, C + 17, "قيمة");
                String[] labels = {"a", "b", "a"};
                for (int i = 0; i < labels.length; i++) {
                    put(wb, sh, R + 1 + i, C + 16, labels[i]);
                    put(wb, sh, R + 1 + i, C + 17, String.valueOf(i + 1));
                }
                List<SheetPivot.Group> groups = SheetPivot.build(sh, R, C + 16, R + 3, C + 17);
                err = eq(2, groups.size());
                if (err == null) err = eq(6.0, SheetPivot.total(groups).sum);
                break;
            }
            case VIEW_SHOW_SHEET: {
                int hidden = wb.hiddenSheets.size();
                int shownBefore = wb.sheets.size();
                int got = wb.revealSheet(0);
                if (hidden == 0) {
                    err = eq(-1, got); // nothing to show: the tool must refuse without changing the file
                    System.out.println("NOTE the sample has no hidden sheets, so the reveal itself was not exercised");
                } else {
                    if (got < 0) err = "the hidden sheet was not shown";
                    if (err == null) err = eq(hidden - 1, wb.hiddenSheets.size());
                    if (err == null) err = eq(shownBefore + 1, wb.sheets.size());
                }
                break;
            }
            case COPY_CELL: {
                // Copy a formula cell, then paste it one row down and one column right: the references move with it.
                if (!wb.restore(sh, R, C, new Workbook.CellValue(Workbook.T_EMPTY, 0, null, "A1+B1", true))) err = "formula not set";
                Workbook.CellValue clip = wb.snapshot(sh, R, C);
                Workbook.CellValue moved = SelectionEdit.pasteValue(clip, 1, 1);
                if (moved == null) err = "paste refused for a safe formula";
                if (err == null && !wb.restore(sh, R + 1, C + 1, moved)) err = "paste not written";
                if (err == null) err = eq("f:" + "B2+C2", cvText(wb.snapshot(sh, R + 1, C + 1)));
                break;
            }
            case PASTE_CELL: {
                // A paste into a whole range fills every cell of it; a formula that cannot move safely is refused.
                if (!wb.restore(sh, R, C, new Workbook.CellValue(Workbook.T_EMPTY, 0, null, "Sheet2!A1", true))) err = "formula not set";
                Workbook.CellValue unsafe = wb.snapshot(sh, R, C);
                if (err == null && SelectionEdit.pasteRange(unsafe, R, C, new int[]{R + 1, C, R + 2, C}) != null) err = "unsafe paste was not refused";
                if (!wb.restore(sh, R, C, new Workbook.CellValue(Workbook.T_NUM, 7, null, null, false))) err = "number not set";
                Workbook.CellValue[] block = SelectionEdit.pasteRange(wb.snapshot(sh, R, C), R, C, new int[]{R + 1, C, R + 2, C + 1});
                if (err == null && (block == null || block.length != 4)) err = "paste block has the wrong size";
                if (err == null && !wb.restore(sh, R + 1, C, block[0])) err = "paste not written";
                if (err == null) err = eq("n:7", cvText(wb.snapshot(sh, R + 1, C)));
                break;
            }
            default:
                throw new IllegalStateException("no host case for " + c);
        }
        if (!Arrays.equals(before, bytes)) return "the original file changed";
        return err;
    }

    /** The row and column changes: the app refuses them on a file with formulas, so they are checked on a file without. */
    static final Set<Control> MOVES = EnumSet.of(Control.INSERT_CELL, Control.DELETE_CELL, Control.ROW_ADD,
            Control.ROW_DELETE, Control.COLUMN_ADD, Control.COLUMN_DELETE);

    static void runMove(String what, Control c, byte[] sample, File dir) {
        try {
            String onSample = engine(c, sample);
            if (SheetMove.FORMULA.equals(onSample)) {
                warn(what + ": the sample has formulas, so the change is refused with a plain reason; checked on a file without formulas");
            } else {
                check(what + " works on the sample", onSample);
            }
            File[] files = dir.listFiles((d, n) -> n.endsWith(".xlsx"));
            if (files == null) { check(what + " has a file without formulas to check on", "folder missing"); return; }
            Arrays.sort(files, Comparator.comparing(File::getName));
            for (File f : files) {
                String r = engine(c, Files.readAllBytes(f.toPath()));
                if (SheetMove.FORMULA.equals(r)) continue;
                check(what + " works on a file without formulas (" + f.getName() + ")", r);
                return;
            }
            check(what + " works on a file without formulas", "no file in the folder could be checked");
        } catch (Exception e) {
            check(what + " works on a file without formulas", "error " + e);
        }
    }

    static void runEngine(String what, Control c, byte[] bytes) {
        try {
            check(what + " works on the file", engine(c, bytes));
        } catch (Exception e) {
            check(what + " works on the file", "error " + e);
        }
    }

    /** The panel rules for one control: a reason when greyed, none when working, and the pick behaviour. */
    static void panelRules(String what, Control c) {
        if (ToolsPanel.supported(c)) {
            check(what + " has no reason", ToolsPanel.reason(c).isEmpty() ? null : "has a reason while working");
        } else {
            String r = ToolsPanel.reason(c);
            check(what + " has its own plain reason", r == null || r.trim().isEmpty() ? "no reason" : null);
            if (r != null) for (String d : DARIJA) {
                if (r.contains(d)) check(what + " reason is plain Arabic", "contains a dialect word");
            }
        }
        boolean closesExpected = supportedOrNot(c) && (c == Control.KEYBOARD || c == Control.VIEW_ROTATE);
        boolean closes = ToolsPanel.closesOnPick(c);
        check(what + (closesExpected ? " closes the panel on pick" : " keeps the panel open on pick"),
                eq(closesExpected, closes));
    }

    static boolean supportedOrNot(Control c) {
        return ToolsPanel.supported(c);
    }

    static String coveredBy(Control c) {
        for (String[] pair : OTHER_TESTS) if (pair[0].equals(c.name())) return pair[1];
        return null;
    }

    /** args[0] is sample.xlsx; args[1] is the folder of test workbooks, used for the row and column changes. */
    public static void main(String[] args) throws Exception {
        byte[] bytes = Files.readAllBytes(Paths.get(args[0]));
        String[] tabNames = {"الصفحة الرئيسية", "إدراج", "عرض", "البيانات"};
        String[][] tabLists = {HOME, INSERT, VIEW, DATA};

        Set<Control> placed = EnumSet.noneOf(Control.class);
        Set<Control> needPhone = EnumSet.noneOf(Control.class);
        Set<Control> greyed = EnumSet.noneOf(Control.class);

        for (int t = 0; t < tabLists.length; t++) {
            int work = 0, grey = 0, ran = 0, phone = 0;
            for (String name : tabLists[t]) {
                Control c = Control.valueOf(name);
                placed.add(c);
                String what = tabNames[t] + " / " + name;
                panelRules(what, c);
                if (!ToolsPanel.supported(c)) {
                    grey++;
                    greyed.add(c);
                    check(what + " is one of the expected greyed options", GREYED_EXPECTED.contains(c) ? null : "not expected");
                    continue;
                }
                work++;
                if (ENGINE.contains(c)) {
                    ran++;
                    if (MOVES.contains(c)) runMove(what, c, bytes, new File(args[1]));
                    else runEngine(what, c, bytes);
                } else {
                    phone++;
                    if (coveredBy(c) == null) needPhone.add(c);
                }
            }
            System.out.println("TAB " + tabNames[t] + ": " + tabLists[t].length + " options, " + work + " work, "
                    + grey + " greyed, " + ran + " run on the file, " + phone + " need a phone check or another test");
        }

        for (String name : BAR) {
            Control c = Control.valueOf(name);
            placed.add(c);
            String what = "bar / " + name;
            panelRules(what, c);
            if (!ToolsPanel.supported(c)) check(what + " works", "greyed");
            else if (!ENGINE.contains(c)) needPhone.add(c);
        }
        System.out.println("BAR: " + BAR.length + " options, " + BAR.length + " work, 0 greyed");

        for (Control c : Control.values()) {
            if (placed.contains(c) || WORD_ONLY.contains(c) || WORD_VIEW_ONLY.contains(c)) continue;
            if (ToolsPanel.supported(c)) {
                warn("works but has no button on any tab: " + c);
                if (ENGINE.contains(c)) runEngine("no button / " + c, c, bytes);
            } else {
                warn("greyed and has no button on any tab: " + c);
                check("no button / " + c + " has its own plain reason", ToolsPanel.reason(c).isEmpty() ? "no reason" : null);
            }
        }

        Set<Control> expectGreyed = EnumSet.noneOf(Control.class);
        for (Control c : WORD_ONLY) {
            check("Word Insert item " + c + " is not a sheet option",
                    !ToolsPanel.supported(c) && !ToolsPanel.closesOnPick(c) ? null : "is a sheet option");
            // Every Word Insert item works except the scan, which is greyed with its own reason.
            check("Word Insert item " + c + " has the right Word-file reason",
                    ToolsPanel.reasonFor(c, true).isEmpty() == (c != Control.WORD_SCAN) ? null : "wrong reason");
        }
        for (Control c : Control.values()) {
            if (WORD_ONLY.contains(c) || WORD_HOME_ONLY.contains(c) || WORD_VIEW_ONLY.contains(c)) continue;
            if (!ToolsPanel.supported(c)) expectGreyed.add(c);
            boolean closes = ToolsPanel.closesOnPick(c);
            check("closes only when deliberate: " + c,
                    eq(ToolsPanel.supported(c) && (c == Control.KEYBOARD || c == Control.VIEW_ROTATE), closes));
        }
        check("greyed set is exactly the two expected", eq(GREYED_EXPECTED, expectGreyed));

        List<String> phoneList = new ArrayList<>();
        for (Control c : needPhone) phoneList.add(c.name());
        List<String> coveredList = new ArrayList<>();
        for (String[] pair : OTHER_TESTS) coveredList.add(pair[0] + " (" + pair[1] + ")");
        System.out.println("NEEDS PHONE CHECK (screen only, not run here): " + phoneList);
        System.out.println("COVERED BY ANOTHER HOST TEST: " + coveredList);

        System.out.println("AllOptionsTest: " + passes + " passed, " + failures + " failed, " + warnings + " warnings");
        for (String f : failed) System.out.println("  " + f);
        if (failures > 0) System.exit(1);
    }
}
