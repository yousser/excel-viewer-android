package com.hyv.excelviewer.xlsx;

import java.io.File;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.util.ArrayList;
import java.util.List;

/**
 * Simulates the grid in view mode on the host JVM before and after it is measured. For sample.xlsx and every
 * workbook in test-data/standard, the fit scale is checked at a view width of 0 (not measured yet) and at 360 px
 * (a phone): it must be a number, at least 1 and at most 1.5. Every row the grid shows must have a usable height,
 * and the first shown cell of the first sheet must produce text. Run with test.sh; the arguments are the sample
 * file and the standard folder.
 */
public final class ViewScaleTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    /** Width in px of the columns the grid lays out at zoom 1, up to the last used column; hidden columns count 0. */
    static float naturalWidth(Workbook.Sheet sh) {
        float w = 0;
        for (int c = 0; c <= sh.maxCol; c++) {
            if (sh.isColHidden(c)) continue;
            Double cw = sh.colWidths.get(c);
            double chars = cw != null ? cw : sh.defaultColWidth;
            w += Workbook.columnPixels(chars);
        }
        return w;
    }

    static void checkScale(String label, Workbook.Sheet sh) {
        float nat = naturalWidth(sh);
        check(label + " natural width is finite", true, !Float.isNaN(nat) && !Float.isInfinite(nat));
        for (float view : new float[] {0f, 360f}) {
            float s = FitView.scale(nat, view);
            check(label + " scale at view " + view + " is a number", true, !Float.isNaN(s));
            check(label + " scale at view " + view + " is at least 1", true, s >= 1f);
            check(label + " scale at view " + view + " is at most 1.5", true, s <= 1.5f);
        }
    }

    /** Every row the grid shows must have a finite positive height, or its text is drawn at nothing. */
    static void checkRowHeights(String label, Workbook.Sheet sh) {
        boolean ok = true;
        int last = Math.min(sh.maxRow, 2000);
        for (int r = 0; r <= last; r++) {
            if (sh.isRowHidden(r)) continue;
            Double h = sh.rowHeights.get(r);
            double pt = h != null ? h : sh.defaultRowHeight;
            if (!(pt > 0) || Double.isInfinite(pt)) {
                ok = false;
                System.out.println("FAIL " + label + " row " + r + " has height " + pt);
                break;
            }
        }
        check(label + " shown rows have usable heights", true, ok);
    }

    /** Text in view mode: the first shown cell of the sheet gives text when the sheet has any text or numbers. */
    static void checkText(String label, Workbook.Sheet sh, Workbook wb, int expectedCount) {
        Workbook.Cell first = ViewPathTest.firstShownCell(wb, sh);
        if (expectedCount > 0) {
            check(label + " produces text in view mode", true, first != null);
            if (first != null) check(label + " first shown text is not blank", true, !wb.displayText(first).trim().isEmpty());
        } else {
            check(label + " empty sheet has no text", null, first == null ? null : wb.displayText(first));
        }
    }

    static void checkBook(String label, Workbook wb, int expectedCount) throws IOException {
        check(label + " has a sheet", true, !wb.sheets.isEmpty());
        if (wb.sheets.isEmpty()) return;
        for (Workbook.Sheet sh : wb.sheets) checkScale(label, sh);
        Workbook.Sheet first = wb.sheets.get(0);
        checkRowHeights(label, first);
        checkText(label, first, wb, expectedCount);
    }

    static Workbook open(File f) throws IOException {
        return Workbook.load(Files.readAllBytes(f.toPath()));
    }

    public static void main(String[] args) throws IOException {
        File sample = new File(args[0]);
        File dir = new File(args[1]);

        checkBook("sample.xlsx", open(sample), 1);

        List<String> lines = Files.readAllLines(new File(dir, "expected.tsv").toPath(), StandardCharsets.UTF_8);
        List<String> seen = new ArrayList<>();
        for (int i = 1; i < lines.size(); i++) {
            String[] p = lines.get(i).split("\t", -1);
            if (p.length < 6 || !"0".equals(p[1])) continue;
            if (seen.contains(p[0])) continue;
            seen.add(p[0]);
            checkBook(p[0], open(new File(dir, p[0])), Integer.parseInt(p[2]));
        }
        check("standard files checked", true, seen.size() >= 10);

        System.out.println("view scale passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
