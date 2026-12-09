package com.hyv.excelviewer;

/** Host checks for the Word bar: the labels of its buttons, the target rules and the faded look without a target. */
public final class WordBarTest {
    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAILED: " + what);
        }
    }

    public static void main(String[] args) {
        // Labels: the edit button, and the two buttons that took the place of the paragraph add and delete buttons.
        check("تعديل".equals(WordBar.label(WordBar.Action.EDIT, false)), "edit label for a paragraph");
        check("تعديل".equals(WordBar.label(WordBar.Action.EDIT, true)), "edit label for a cell");
        check("ملائمة".equals(WordBar.FIT_LABEL), "fit label");
        check("بحث واستبدال".equals(WordBar.SEARCH_LABEL), "find and replace label");
        for (WordBar.Action a : WordBar.Action.values()) {
            check(!WordBar.label(a, false).isEmpty() && !WordBar.label(a, true).isEmpty(), "every button has a label " + a);
        }
        check(WordBar.PICK_FIRST != null && !WordBar.PICK_FIRST.isEmpty(), "a pick-first message exists");

        // Targets: nothing chosen, a paragraph, and a cell.
        WordCursor c = new WordCursor();
        check(!WordBar.hasTarget(c) && !WordBar.isCell(c), "no target at first");
        check(!WordBar.hasTarget(null) && !WordBar.isCell(null), "a missing cursor has no target");
        c.tap(2, -1, -1);
        check(WordBar.hasTarget(c) && !WordBar.isCell(c), "a paragraph is a target and not a cell");
        c.tap(5, 1, 3);
        check(WordBar.hasTarget(c) && WordBar.isCell(c), "a table cell is a cell target");
        c.keepWithin(4);
        check(!WordBar.hasTarget(c), "a target past the end of the file is dropped");

        // Without a target the buttons are faded; with one they are full.
        check(WordBar.alpha(false) < WordBar.alpha(true), "faded without a target");
        check(WordBar.alpha(true) == 1f, "full with a target");

        if (failed > 0) {
            System.out.println("WordBarTest: " + failed + " checks failed");
            System.exit(1);
        }
        System.out.println("WordBarTest: all checks passed");
    }
}
