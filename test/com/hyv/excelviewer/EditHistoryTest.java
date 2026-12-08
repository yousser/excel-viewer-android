package com.hyv.excelviewer;

/** Host-JVM tests for undo and redo of typed value edits. Run with test.sh. */
public final class EditHistoryTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    public static void main(String[] args) {
        EditHistory h = new EditHistory();
        // Empty: nothing to undo or redo, undo and redo give nothing.
        check("empty cannot undo", false, h.canUndo());
        check("empty cannot redo", false, h.canRedo());
        check("empty undo is null", null, h.undo());
        check("empty redo is null", null, h.redo());

        // One edit: undo gives back its before text, then redo gives its after text.
        h.record(0, 1, 2, "", "12.5");
        check("after edit can undo", true, h.canUndo());
        check("after edit cannot redo", false, h.canRedo());
        EditHistory.Edit u = h.undo().get(0);
        check("undo sheet", 0, u.sheet);
        check("undo row", 1, u.row);
        check("undo col", 2, u.col);
        check("undo gives before", "", u.before);
        check("after undo cannot undo", false, h.canUndo());
        check("after undo can redo", true, h.canRedo());
        EditHistory.Edit r = h.redo().get(0);
        check("redo gives after", "12.5", r.after);
        check("after redo can undo", true, h.canUndo());
        check("after redo cannot redo", false, h.canRedo());

        // Several edits undo in reverse order.
        h.clear();
        h.record(0, 0, 0, "a", "b");
        h.record(1, 4, 1, "x", "y");
        check("second undo is the last edit", "x", h.undo().get(0).before);
        check("third undo is the earlier edit", "a", h.undo().get(0).before);
        check("nothing left to undo", false, h.canUndo());
        check("redo first again", "b", h.redo().get(0).after);

        // A new edit after an undo clears the redo list.
        h.record(0, 0, 0, "b", "c");
        check("new edit clears redo", false, h.canRedo());
        check("redo after new edit is null", null, h.redo());

        // Clear empties both lists.
        h.clear();
        check("clear empties undo", false, h.canUndo());
        check("clear empties redo", false, h.canRedo());

        // The list keeps only the latest edits.
        EditHistory many = new EditHistory();
        for (int i = 0; i < EditHistory.LIMIT + 5; i++) many.record(0, i, 0, "", "" + i);
        check("limit keeps the cap", EditHistory.LIMIT, many.size());
        String last = null;
        for (int i = 0; i < EditHistory.LIMIT; i++) last = many.undo().get(0).after;
        check("oldest kept edit is the 6th", "5", last);
        check("no more after cap", false, many.canUndo());

        // An edit with snapshots keeps them with its texts; a text-only edit has none.
        com.hyv.excelviewer.xlsx.Workbook.CellValue was = new com.hyv.excelviewer.xlsx.Workbook.CellValue(
                com.hyv.excelviewer.xlsx.Workbook.T_NUM, 4, null, null, false);
        EditHistory snap = new EditHistory();
        snap.recordStep(java.util.Collections.singletonList(
                new EditHistory.Edit(0, 3, 3, "4", "x", was, com.hyv.excelviewer.xlsx.Workbook.CellValue.EMPTY)));
        EditHistory.Edit se = snap.undo().get(0);
        check("snapshot before kept", 4.0, se.beforeValue.num);
        check("snapshot after kept", com.hyv.excelviewer.xlsx.Workbook.T_EMPTY, se.afterValue.type);
        check("text-only edit has no snapshot", null, new EditHistory.Edit(0, 0, 0, "", "1").beforeValue);

        System.out.println("edit history passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
