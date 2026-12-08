package com.hyv.excelviewer.xlsx;

import java.nio.file.Files;
import java.nio.file.Paths;

/**
 * Host-JVM tests for sorting a marked range by a column: ascending and descending order, blanks last, numbers before
 * text, a stable order for equal keys, refusal of formulas, and that the sorted rows survive a save and a reload.
 * Takes the path of sample.xlsx. Run with test.sh.
 */
public final class SortTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static String show(Workbook wb, Workbook.Sheet sh, int r, int c) {
        Workbook.Cell cell = sh.cell(r, c);
        return cell == null ? "" : wb.displayText(cell);
    }

    public static void main(String[] args) throws Exception {
        Workbook wb = Workbook.load(Files.readAllBytes(Paths.get(args[0])));
        Workbook.Sheet sh = wb.sheets.get(0);
        int r = 400, c = 30; // far away from the sample data
        String[] keys = {"b", "10", "", "a", "2", "TRUE", "c", "a"};
        String[] tags = {"r1", "r2", "r3", "r4", "r5", "r6", "r7", "r8"};
        for (int i = 0; i < keys.length; i++) {
            wb.setValue(sh, r + i, c, keys[i]);
            wb.setValue(sh, r + i, c + 1, tags[i]);
        }

        check("ascending changes", true, wb.sortRows(sh, r, c, r + 7, c + 1, c, true));
        // Numbers first (2, 10), then text (a, a, b, c) in the order they were, then the boolean, blank last.
        String[] wantAsc = {"2", "10", "a", "a", "b", "c", "TRUE", ""};
        String[] wantAscTag = {"r5", "r2", "r4", "r8", "r1", "r7", "r6", "r3"};
        for (int i = 0; i < 8; i++) {
            check("asc key " + i, wantAsc[i], show(wb, sh, r + i, c));
            check("asc tag " + i, wantAscTag[i], show(wb, sh, r + i, c + 1));
        }

        check("descending changes", true, wb.sortRows(sh, r, c, r + 7, c + 1, c, false));
        // Descending: booleans first, then text Z to A, then numbers largest first; blanks still last.
        String[] wantDesc = {"TRUE", "c", "b", "a", "a", "10", "2", ""};
        for (int i = 0; i < 8; i++) check("desc key " + i, wantDesc[i], show(wb, sh, r + i, c));
        check("desc blank still last", "r3", show(wb, sh, r + 7, c + 1));

        check("sorted order already", false, wb.sortRows(sh, r, c, r + 7, c + 1, c, false));

        // Sorting by the second column moves the first column with it.
        check("sort by text column", true, wb.sortRows(sh, r, c, r + 7, c + 1, c + 1, true));
        check("tag order after sort", "r1", show(wb, sh, r, c + 1));

        // A key column outside the block is refused.
        check("key outside block", false, wb.sortRows(sh, r, c, r + 7, c + 1, c + 5, true));

        // A block with a formula is refused and nothing moves.
        Workbook.Cell f = new Workbook.Cell(r + 1, c);
        sh.cells.put(Workbook.key(r + 1, c), f);
        f.formula = "A1+1";
        String before = show(wb, sh, r, c);
        check("formula block refused", false, wb.sortRows(sh, r, c, r + 7, c + 1, c, true));
        check("formula block unchanged", before, show(wb, sh, r, c));
        sh.cells.remove(Workbook.key(r + 1, c));

        // Sorted rows survive a save and a reload.
        Workbook.Sheet sb = null;
        wb.setValue(sh, r, c, "z");
        wb.sortRows(sh, r, c, r + 7, c + 1, c, true);
        Workbook back = Workbook.load(wb.toBytes());
        sb = back.sheets.get(0);
        check("saved first key", show(wb, sh, r, c), show(back, sb, r, c));
        check("saved last key", show(wb, sh, r + 7, c), show(back, sb, r + 7, c));
        check("saved tag", show(wb, sh, r + 3, c + 1), show(back, sb, r + 3, c + 1));

        System.out.println("SortTest: " + passes + " passed, " + failures + " failed");
        if (failures > 0) System.exit(1);
    }
}
