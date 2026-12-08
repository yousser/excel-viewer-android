package com.hyv.excelviewer.xlsx;

/** Host-JVM tests for the number keyboard choice, number signs for wide numbers, and the grid cache key. Run with test.sh. */
public final class ValueDisplayTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    /** Every character is as wide as one unit, so widths read as character counts. */
    static final java.util.function.ToDoubleFunction<String> UNIT = t -> t.length();

    public static void main(String[] args) {
        // Keyboard: numbers, currency, percent and date cells get the number keyboard.
        check("number cell", true, EntryKeyboard.numeric(Workbook.T_NUM, "General"));
        check("empty number format", true, EntryKeyboard.numeric(Workbook.T_EMPTY, "#,##0.00"));
        check("empty currency", true, EntryKeyboard.numeric(Workbook.T_EMPTY, "[$ر.س-429] #,##0.00"));
        check("empty percent", true, EntryKeyboard.numeric(Workbook.T_EMPTY, "0%"));
        check("empty date", true, EntryKeyboard.numeric(Workbook.T_EMPTY, "dd/mm/yyyy"));
        check("empty time", true, EntryKeyboard.numeric(Workbook.T_EMPTY, "h:mm"));

        // Keyboard kinds: date cells get the date keyboard, other numbers the number keyboard.
        check("kind number", EntryKeyboard.NUMBER, EntryKeyboard.kind(Workbook.T_NUM, "#,##0.00"));
        check("kind number general", EntryKeyboard.NUMBER, EntryKeyboard.kind(Workbook.T_NUM, "General"));
        check("kind typed date", EntryKeyboard.DATE, EntryKeyboard.kind(Workbook.T_NUM, "dd/mm/yyyy"));
        check("kind empty date", EntryKeyboard.DATE, EntryKeyboard.kind(Workbook.T_EMPTY, "dd/mm/yyyy"));
        check("kind empty percent is number", EntryKeyboard.NUMBER, EntryKeyboard.kind(Workbook.T_EMPTY, "0%"));
        check("kind text date format stays text", EntryKeyboard.TEXT, EntryKeyboard.kind(Workbook.T_STR, "dd/mm/yyyy"));
        check("kind boolean is text", EntryKeyboard.TEXT, EntryKeyboard.kind(Workbook.T_BOOL, "General"));
        check("kind empty general is text", EntryKeyboard.TEXT, EntryKeyboard.kind(Workbook.T_EMPTY, "General"));
        check("kind empty no format is text", EntryKeyboard.TEXT, EntryKeyboard.kind(Workbook.T_EMPTY, null));

        // Keyboard: text, boolean, error and General or Text cells keep the normal keyboard.
        check("text cell", false, EntryKeyboard.numeric(Workbook.T_STR, "General"));
        check("text cell with number format", false, EntryKeyboard.numeric(Workbook.T_STR, "#,##0.00"));
        check("boolean cell", false, EntryKeyboard.numeric(Workbook.T_BOOL, "General"));
        check("error cell", false, EntryKeyboard.numeric(Workbook.T_ERR, "General"));
        check("empty general", false, EntryKeyboard.numeric(Workbook.T_EMPTY, "General"));
        check("empty text format", false, EntryKeyboard.numeric(Workbook.T_EMPTY, "@"));
        check("empty no format", false, EntryKeyboard.numeric(Workbook.T_EMPTY, null));
        check("empty blank format", false, EntryKeyboard.numeric(Workbook.T_EMPTY, "  "));

        // Number signs for a number that does not fit.
        check("fits stays", "1234", CellFormat.fitOrHashes("1234", UNIT, 4));
        check("fits with room", "12.5", CellFormat.fitOrHashes("12.5", UNIT, 10));
        check("too wide shows hashes", "####", CellFormat.fitOrHashes("12345", UNIT, 4));
        check("partial unit rounds down", "####", CellFormat.fitOrHashes("12345", UNIT, 4.5));
        check("too wide never clips digits", "#####", CellFormat.fitOrHashes("1234567", UNIT, 5));
        check("very narrow shows one", "#", CellFormat.fitOrHashes("12345", UNIT, 0.5));
        check("empty stays empty", "", CellFormat.fitOrHashes("", UNIT, 4));

        // Cache key: texts that share a hash code, or the same width, never share a key.
        check("same text same key", CellFormat.layoutKey(2, 3, "abc", 80, false), CellFormat.layoutKey(2, 3, "abc", 80, false));
        check("colliding hashes differ", true, !CellFormat.layoutKey(0, 0, "Aa", 80, false).equals(CellFormat.layoutKey(0, 0, "BB", 80, false)));
        check("same width different text", true, !CellFormat.layoutKey(1, 1, "عالم", 80, false).equals(CellFormat.layoutKey(1, 1, "مرحبا", 80, false)));
        check("other cell differs", true, !CellFormat.layoutKey(1, 2, "x", 80, false).equals(CellFormat.layoutKey(2, 1, "x", 80, false)));
        check("width differs", true, !CellFormat.layoutKey(1, 1, "x", 80, false).equals(CellFormat.layoutKey(1, 1, "x", 81, false)));
        check("wrap differs", true, !CellFormat.layoutKey(1, 1, "x", 80, false).equals(CellFormat.layoutKey(1, 1, "x", 80, true)));

        // Alignment: booleans centre under the general alignment, numbers and text keep their sides.
        check("boolean general centred", 1, CellFormat.alignSideFor("general", false, Workbook.T_BOOL, false));
        check("boolean general centred on rtl", 1, CellFormat.alignSideFor("general", true, Workbook.T_BOOL, false));
        check("boolean left kept", 0, CellFormat.alignSideFor("left", false, Workbook.T_BOOL, false));
        check("number general right", 2, CellFormat.alignSideFor("general", false, Workbook.T_NUM, false));
        check("text general left", 0, CellFormat.alignSideFor("general", false, Workbook.T_STR, false));

        System.out.println("value display passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
