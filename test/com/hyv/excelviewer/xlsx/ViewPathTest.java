package com.hyv.excelviewer.xlsx;

import java.io.File;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.util.ArrayList;
import java.util.List;

/**
 * Opens test-data/sample.xlsx and every workbook in test-data/standard the way the app does on open (the reader,
 * then the first sheet), and checks that the text the grid draws and the formula line shows in view mode is
 * visible for the first sheet. Run with test.sh; the arguments are the sample file and the standard folder.
 */
public final class ViewPathTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    /** The first cell of the sheet, in reading order, whose text the grid draws; null when the sheet shows nothing. */
    static Workbook.Cell firstShownCell(Workbook wb, Workbook.Sheet sh) {
        Workbook.Cell best = null;
        for (Workbook.Cell c : sh.cells.values()) {
            if (sh.isRowHidden(c.row) || sh.isColHidden(c.col)) continue;
            if (wb.displayText(c).isEmpty()) continue;
            if (best == null || c.row < best.row || (c.row == best.row && c.col < best.col)) best = c;
        }
        return best;
    }

    /** Checks the view-mode text of one workbook's first sheet; returns the number of cells the grid would draw. */
    static int checkFirstSheet(String label, Workbook wb) {
        check(label + " has a first sheet", true, !wb.sheets.isEmpty());
        if (wb.sheets.isEmpty()) return 0;
        Workbook.Sheet sh = wb.sheets.get(0);
        int drawn = 0;
        for (Workbook.Cell c : sh.cells.values()) {
            if (sh.isRowHidden(c.row) || sh.isColHidden(c.col)) continue;
            if (!wb.displayText(c).isEmpty()) drawn++;
        }
        Workbook.Cell first = firstShownCell(wb, sh);
        if (first != null) {
            String shown = wb.displayText(first);
            String view = wb.viewText(first);
            check(label + " first shown text is not blank", true, !shown.trim().isEmpty());
            // View mode shows the same content in the formula line as the grid shows, for values; formulas show with the equals sign.
            if (first.formula == null || first.formula.isEmpty()) {
                check(label + " view mode formula line matches grid text", shown, view);
            } else {
                check(label + " view mode formula line starts with equals", true, view.startsWith("="));
            }
        }
        return drawn;
    }

    /** Opens a file the way the app does: all bytes, then the reader. */
    static Workbook open(File f) throws IOException {
        return Workbook.load(Files.readAllBytes(f.toPath()));
    }

    public static void main(String[] args) throws IOException {
        File sample = new File(args[0]);
        File dir = new File(args[1]);

        Workbook s = open(sample);
        int sampleDrawn = checkFirstSheet("sample.xlsx", s);
        check("sample.xlsx draws cells on first sheet", true, sampleDrawn > 0);

        List<String> lines = Files.readAllLines(new File(dir, "expected.tsv").toPath(), StandardCharsets.UTF_8);
        List<String> seen = new ArrayList<>();
        for (int i = 1; i < lines.size(); i++) {
            String[] p = lines.get(i).split("\t", -1);
            if (p.length < 6 || !"0".equals(p[1])) continue;
            if (seen.contains(p[0])) continue;
            seen.add(p[0]);
            Workbook wb = open(new File(dir, p[0]));
            int drawn = checkFirstSheet(p[0], wb);
            int expectedCount = Integer.parseInt(p[2]);
            if (expectedCount > 0) check(p[0] + " draws cells on first sheet", true, drawn > 0);
            else check(p[0] + " first sheet is empty as expected", 0, drawn);
            // A text first cell must show the same words in view mode that the generator wrote.
            if ("s".equals(p[4]) && expectedCount > 0) {
                Workbook.Sheet sh = wb.sheets.get(0);
                Workbook.Cell c = sh.cell(parseRow(p[3]), parseCol(p[3]));
                check(p[0] + " view mode shows first text " + p[3], p[5], c == null ? null : wb.displayText(c));
            }
        }
        check("standard files checked", true, seen.size() >= 10);

        System.out.println("view path passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }

    static int parseRow(String ref) {
        return Integer.parseInt(ref.replaceAll("[A-Za-z]", "")) - 1;
    }

    static int parseCol(String ref) {
        return Workbook.colIndex(ref.replaceAll("[0-9]", "").toUpperCase());
    }
}
