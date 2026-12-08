package com.hyv.excelviewer;

import com.hyv.excelviewer.xlsx.Workbook;

import java.io.File;
import java.nio.file.Files;
import java.security.MessageDigest;
import java.util.ArrayList;
import java.util.List;

/**
 * Host-JVM tests for the pieces behind the grid's pinch zoom and tap-to-select, and for copy, paste, fill and
 * undo on a copy of a workbook: the original file on disk must keep the same bytes after every action.
 * Run with test.sh, with the path of test-data/sample.xlsx as the argument.
 */
public final class SelectionFillTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static void checkNear(String name, float expected, float actual) {
        if (Math.abs(expected - actual) < 0.001f) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static String sha(byte[] data) throws Exception {
        byte[] d = MessageDigest.getInstance("SHA-256").digest(data);
        StringBuilder sb = new StringBuilder();
        for (byte b : d) sb.append(String.format("%02x", b));
        return sb.toString();
    }

    /** The same text form the other tests use: n:, s:, f: (formula), _ for empty. */
    static String cv(Workbook.CellValue v) {
        if (v == null) return "null";
        if (v.formula != null) return v.formulaPlain ? "f:" + v.formula : "unsafe";
        if (v.type == Workbook.T_NUM) return "n:" + (v.num == Math.rint(v.num) ? String.valueOf((long) v.num) : String.valueOf(v.num));
        if (v.type == Workbook.T_STR) return "s:" + v.text;
        return "_";
    }

    /** Writes one cell with an undo record, as the grid's copy, paste and fill steps do. */
    static EditHistory.Edit write(Workbook wb, int sheet, Workbook.Sheet sh, int r, int c, Workbook.CellValue v) {
        String before = wb.editText(sh.cell(r, c));
        Workbook.CellValue beforeValue = wb.snapshot(sh, r, c);
        if (v == null || !wb.restore(sh, r, c, v)) return null;
        return new EditHistory.Edit(sheet, r, c, before, wb.editText(sh.cell(r, c)), beforeValue, wb.snapshot(sh, r, c));
    }

    /** Puts the before contents back for every edit of a step, the way the undo does. */
    static void undoStep(Workbook wb, Workbook.Sheet sh, List<EditHistory.Edit> step) {
        for (EditHistory.Edit e : step) wb.restore(sh, e.row, e.col, e.beforeValue);
    }

    public static void main(String[] args) throws Exception {
        // Zoom: a tap at a zoomed position lands on the same column as the same tap at normal size.
        float[] widths = {0, 100, 180, 300, 420}; // edges of four columns
        int[] expectedCol = {0, 1, 2, 3};
        for (float z : new float[]{0.5f, 1f, 2f, 3f}) {
            float[] scaled = new float[widths.length];
            for (int i = 0; i < widths.length; i++) scaled[i] = widths[i] * z;
            for (int c = 0; c < 4; c++) {
                float mid = (widths[c] + widths[c + 1]) / 2f;
                check("tap at zoom " + z + " column " + c, expectedCol[c], GridZoom.indexAt(scaled, 4, mid * z));
                check("tap at normal size column " + c + " zoom " + z, expectedCol[c], GridZoom.indexAt(widths, 4, mid));
            }
            check("tap before the first column at zoom " + z, 0, GridZoom.indexAt(scaled, 4, -5f));
            check("tap past the last column at zoom " + z, 3, GridZoom.indexAt(scaled, 4, 100000f));
        }
        // Zoom limits and the scroll that keeps the pinch point under the fingers.
        checkNear("clamp below the minimum", GridZoom.MIN, GridZoom.clamp(0.1f));
        checkNear("clamp above the maximum", GridZoom.MAX, GridZoom.clamp(9f));
        checkNear("clamp of not a number", GridZoom.START, GridZoom.clamp(Float.NaN));
        checkNear("scroll keeps the pinch point", 250f, GridZoom.scrollFor(100f, 50f, 2f));
        // The point at 150 px into the content (scroll 100 plus focus 50) doubles to 300 px after a 2x zoom.
        checkNear("pinch point stays under the fingers", 150f * 2f, GridZoom.scrollFor(100f, 50f, 2f) + 50f);

        // The original file: read once, hashed, and never written. Everything below works on an in-memory copy.
        File sample = new File(args[0]);
        byte[] original = Files.readAllBytes(sample.toPath());
        String hashBefore = sha(original);
        Workbook wb = Workbook.load(original);
        Workbook.Sheet sh = wb.sheets.get(0);
        check("copy starts unchanged", false, wb.isDirty());
        EditHistory history = new EditHistory();

        // Copy: one cell's content, taken as a snapshot.
        wb.setValue(sh, 20, 0, "5");
        // Typed text never becomes a formula here, so the formula is put in as a plain formula, as the file holds it.
        wb.restore(sh, 20, 1, new Workbook.CellValue(Workbook.T_NUM, 0, null, "A21*2", true));
        wb.setValue(sh, 21, 0, "text");
        Workbook.CellValue numClip = wb.snapshot(sh, 20, 0);
        Workbook.CellValue formulaClip = wb.snapshot(sh, 20, 1);
        check("copied number", "n:5", cv(numClip));
        check("copied formula", "f:A21*2", cv(formulaClip));
        check("original file unchanged after copy", hashBefore, sha(Files.readAllBytes(sample.toPath())));

        // Paste the number into a 2 by 2 selection: all four cells get it, as one undo step.
        int[] target = SelectionEdit.rect(30, 2, 31, 3);
        Workbook.CellValue[] block = SelectionEdit.pasteRange(numClip, 20, 0, target);
        check("paste block size", 4, block.length);
        List<EditHistory.Edit> step = new ArrayList<>();
        for (int r = target[0]; r <= target[2]; r++)
            for (int c = target[1]; c <= target[3]; c++) {
                EditHistory.Edit e = write(wb, 0, sh, r, c, block[(r - target[0]) * 2 + (c - target[1])]);
                if (e != null) step.add(e);
            }
        history.recordStep(step);
        check("paste wrote four cells", 4, step.size());
        check("pasted number shows", "n:5", cv(wb.snapshot(sh, 31, 3)));
        check("working copy is dirty after paste", true, wb.isDirty());
        check("original file unchanged after paste", hashBefore, sha(Files.readAllBytes(sample.toPath())));

        // Paste the formula one row down and one column right: its references move with it.
        int[] fTarget = SelectionEdit.rect(21, 1, 21, 1);
        Workbook.CellValue[] fBlock = SelectionEdit.pasteRange(formulaClip, 20, 1, fTarget);
        check("pasted formula moves its reference", "f:A22*2", cv(fBlock[0]));
        step = new ArrayList<>();
        EditHistory.Edit fe = write(wb, 0, sh, 21, 1, fBlock[0]);
        step.add(fe);
        history.recordStep(step);
        check("original file unchanged after formula paste", hashBefore, sha(Files.readAllBytes(sample.toPath())));

        // Fill down: a number step of 1 continues from the two selected rows.
        wb.setValue(sh, 40, 5, "1");
        wb.setValue(sh, 41, 5, "2");
        Workbook.CellValue[] src = {wb.snapshot(sh, 40, 5), wb.snapshot(sh, 41, 5)};
        int[] area = SelectionEdit.fillArea(SelectionEdit.rect(40, 5, 41, 5), 43);
        check("fill area first row", 42, area[0]);
        check("fill area last row", 43, area[2]);
        Workbook.CellValue[] filled = SelectionEdit.fillCells(src, area[2] - area[0] + 1);
        check("fill continues the step", "n:3", cv(filled[0]));
        check("fill second value", "n:4", cv(filled[1]));
        step = new ArrayList<>();
        for (int k = 0; k < filled.length; k++) {
            EditHistory.Edit e = write(wb, 0, sh, area[0] + k, 5, filled[k]);
            if (e != null) step.add(e);
        }
        history.recordStep(step);
        check("fill wrote two cells", 2, step.size());
        check("filled cell shows", "n:4", cv(wb.snapshot(sh, 43, 5)));
        check("original file unchanged after fill", hashBefore, sha(Files.readAllBytes(sample.toPath())));

        // A formula in a filled column moves by its rows, and a formula that cannot move is refused.
        // The formula sits in row 21 (A21 is its reference), so the first row under it reads A22, the next A23.
        Workbook.CellValue[] fFill = SelectionEdit.fillCells(new Workbook.CellValue[]{formulaClip}, 2);
        check("fill moves the formula by one row", "f:A22*2", cv(fFill[0]));
        check("fill moves the formula by two rows", "f:A23*2", cv(fFill[1]));
        Workbook.CellValue unsafe = new Workbook.CellValue(Workbook.T_NUM, 0, null, "Sheet2!A1", true);
        check("paste of a reference to another sheet is refused", null, SelectionEdit.pasteRange(unsafe, 0, 0, target));

        // Undo: the last steps go back to the values they had before; the original file is still the same.
        List<EditHistory.Edit> undone = history.undo();
        undoStep(wb, sh, undone);
        check("undo of fill empties the filled cell", "_", cv(wb.snapshot(sh, 43, 5)));
        check("undo of fill keeps the typed cells", "n:2", cv(wb.snapshot(sh, 41, 5)));
        undone = history.undo();
        undoStep(wb, sh, undone);
        check("undo of formula paste empties the cell", "_", cv(wb.snapshot(sh, 21, 1)));
        undone = history.undo();
        undoStep(wb, sh, undone);
        check("undo of paste empties the first pasted cell", "_", cv(wb.snapshot(sh, 30, 2)));
        check("undo keeps the copied source", "n:5", cv(wb.snapshot(sh, 20, 0)));
        check("original file unchanged after undo", hashBefore, sha(Files.readAllBytes(sample.toPath())));

        // The copy can be saved to bytes, and those bytes differ from the original file.
        byte[] saved = wb.toBytes();
        check("the copy saves to a new file", true, saved.length > 0 && !sha(saved).equals(hashBefore));
        check("original file unchanged at the end", hashBefore, sha(Files.readAllBytes(sample.toPath())));

        System.out.println("SelectionFillTest: " + passes + " passed, " + failures + " failed");
        if (failures > 0) System.exit(1);
    }
}
