package com.hyv.excelviewer.xlsx;

import com.hyv.excelviewer.EditHistory;
import java.util.ArrayList;
import java.util.List;

/** Host-JVM tests for Replace and Replace all, and for undo of them. Run with test.sh. */
public final class CellReplaceTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    static Workbook.Cell text(Workbook.Sheet sh, int r, int c, String s) {
        Workbook.Cell cell = new Workbook.Cell(r, c);
        cell.type = Workbook.T_STR;
        cell.text = s;
        sh.cells.put(Workbook.key(r, c), cell);
        return cell;
    }

    static String shown(Workbook wb, Workbook.Sheet sh, int r, int c) {
        return wb.displayText(sh.cell(r, c));
    }

    /** Puts back the before text of each edit, as undo does in the screen. */
    static void undo(Workbook wb, Workbook.Sheet sh, List<EditHistory.Edit> step) {
        for (EditHistory.Edit e : step) wb.setValue(sh, e.row, e.col, e.before);
    }

    public static void main(String[] args) {
        // The text replace keeps case-insensitive matching for Latin and exact matching for Arabic.
        check("replace text ignores case", "sum sum", CellReplace.replaceText("Total total", "TOTAL", "sum"));
        check("replace Arabic word", "المبلغ الجزئي", CellReplace.replaceText("المبلغ الكلي", "الكلي", "الجزئي"));
        check("Arabic is not matched by a different word", "المبلغ الكلي", CellReplace.replaceText("المبلغ الكلي", "الجزئي", "x"));
        check("empty query changes nothing", "abc", CellReplace.replaceText("abc", "", "x"));
        check("replace finds alef variant", "x", CellReplace.replaceText("إجزئي", "اجزئي", "x"));
        check("replace finds heh for teh marbuta", "x x", CellReplace.replaceText("مدرسه مدرسة", "مدرسة", "x"));
        check("empty replacement deletes the text", "b", CellReplace.replaceText("ab", "a", ""));
        check("replacement with a dollar sign is literal", "$5", CellReplace.replaceText("a", "a", "$5"));

        Workbook wb = new Workbook();
        Workbook.Sheet sh = new Workbook.Sheet();
        sh.name = "Sheet1";
        sh.xml = "<worksheet><sheetData/></worksheet>";
        wb.sheets.add(sh);

        // Replace one changes the matching cell only and reports before and after.
        text(sh, 0, 0, "abc abc");
        text(sh, 0, 1, "nothing");
        CellReplace.Change one = CellReplace.replaceIn(wb, sh, 0, 0, "abc", "x");
        check("replace one changes the cell", "x x", shown(wb, sh, 0, 0));
        check("replace one reports before", "abc abc", one.before);
        check("replace one reports after", "x x", one.after);
        check("replace one skips a cell with no match", null, CellReplace.replaceIn(wb, sh, 0, 1, "abc", "x"));
        check("other cell unchanged", "nothing", shown(wb, sh, 0, 1));
        check("replace with the same text is not a change", null, CellReplace.replaceIn(wb, sh, 0, 0, "x", "x"));

        // The target is the selected cell when it matches, else the next match.
        text(sh, 2, 0, "find me");
        check("target is the selected cell when it matches", "2,0", at(CellReplace.target(wb, sh, 2, 0, "find")));
        check("target moves to the next match", "2,0", at(CellReplace.target(wb, sh, 0, 0, "find")));
        check("target is null with no match", null, CellReplace.target(wb, sh, 0, 0, "zzz"));

        // Replace all: every matching cell, in sheet order; a hidden row and a formula cell are left alone.
        Workbook w2 = new Workbook();
        Workbook.Sheet s2 = new Workbook.Sheet();
        s2.name = "S2";
        s2.xml = "<worksheet><sheetData/></worksheet>";
        w2.sheets.add(s2);
        text(s2, 0, 0, "old");
        text(s2, 1, 0, "old value");
        text(s2, 2, 0, "old hidden");
        s2.hiddenRows.add(2);
        Workbook.Cell f = text(s2, 3, 0, "old formula");
        f.formula = "A1";
        text(s2, 4, 2, "no");
        CellReplace.Result res = CellReplace.replaceAll(w2, s2, "old", "new");
        check("replace all changes matches", 2, res.changes.size());
        check("replace all first cell", "new", shown(w2, s2, 0, 0));
        check("replace all second cell", "new value", shown(w2, s2, 1, 0));
        check("replace all skips hidden row", "old hidden", shown(w2, s2, 2, 0));
        check("replace all skips formula cell", "old formula", shown(w2, s2, 3, 0));
        check("replace all counts the skipped formula", 1, res.skippedFormulas);
        check("replace all keeps other cells", "no", shown(w2, s2, 4, 2));
        check("replace all change order", "0,0", res.changes.get(0).row + "," + res.changes.get(0).col);

        // A number cell is not changed by a text replace unless its shown digits match.
        Workbook w3 = new Workbook();
        Workbook.Sheet s3 = new Workbook.Sheet();
        s3.name = "S3";
        s3.xml = "<worksheet><sheetData/></worksheet>";
        w3.sheets.add(s3);
        Workbook.Cell num = new Workbook.Cell(0, 0);
        num.type = Workbook.T_NUM;
        num.num = 1250;
        s3.cells.put(Workbook.key(0, 0), num);
        check("number cell not changed by unrelated text", null, CellReplace.replaceIn(w3, s3, 0, 0, "abc", "x"));
        check("number cell still a number", Workbook.T_NUM, s3.cell(0, 0).type);
        CellReplace.Change nc = CellReplace.replaceIn(w3, s3, 0, 0, "25", "7");
        check("number cell changed when its digits match", "170", nc == null ? null : nc.after);
        check("changed number is a number", Workbook.T_NUM, s3.cell(0, 0).type);
        check("changed number value", 170.0, s3.cell(0, 0).num);

        // Undo restores the texts that replace changed, as one step for replace all.
        EditHistory h = new EditHistory();
        List<EditHistory.Edit> step = new ArrayList<>();
        for (CellReplace.Change ch : res.changes) step.add(new EditHistory.Edit(0, ch.row, ch.col, ch.before, ch.after));
        h.recordStep(step);
        check("replace all is one undo step", 1, h.size());
        undo(w2, s2, h.undo());
        check("undo restores first cell", "old", shown(w2, s2, 0, 0));
        check("undo restores second cell", "old value", shown(w2, s2, 1, 0));
        check("undo leaves the hidden cell", "old hidden", shown(w2, s2, 2, 0));
        check("after undo no more steps", false, h.canUndo());

        // A percent cell shows 50%. Replacing the percent sign gives 50, which reads back as the same 0.5:
        // the shown text does not change, so it is not a change and nothing is reported as replaced.
        Workbook pw = new Workbook();
        Workbook.Sheet ps = new Workbook.Sheet();
        ps.name = "P";
        ps.xml = "<worksheet><sheetData/></worksheet>";
        pw.sheets.add(ps);
        try {
            java.lang.reflect.Field stylesField = Workbook.class.getDeclaredField("styles");
            stylesField.setAccessible(true);
            @SuppressWarnings("unchecked")
            List<Workbook.Style> pstyles = (List<Workbook.Style>) stylesField.get(pw);
            Workbook.Style pct = new Workbook.Style();
            pct.numFmtCode = "0%";
            pstyles.add(pct);
            Workbook.Cell pc = new Workbook.Cell(0, 0);
            pc.type = Workbook.T_NUM;
            pc.num = 0.5;
            pc.styleIdx = pstyles.size() - 1;
            ps.cells.put(Workbook.key(0, 0), pc);
            check("percent cell shows percent", "50%", shown(pw, ps, 0, 0));
            check("replacing a percent sign that changes nothing is not a change", null,
                    CellReplace.replaceIn(pw, ps, 0, 0, "%", ""));
            check("percent cell keeps its value", 0.5, ps.cell(0, 0).num);
            check("percent cell still shows percent", "50%", shown(pw, ps, 0, 0));
        } catch (ReflectiveOperationException ex) {
            failures++;
            System.out.println("FAIL percent test setup: " + ex);
        }

        System.out.println("cell replace passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }

    static String at(int[] rc) {
        return rc == null ? "none" : rc[0] + "," + rc[1];
    }
}
