package com.hyv.excelviewer;

/**
 * The edit buttons of the Word bar, for an editable copy: edit the text of the paragraph or table cell the cursor is in,
 * add a paragraph or a row after it, or delete it. The chosen block is the one the member last placed the cursor in,
 * and a tap in the preview never opens anything. Pure logic, so the host tests check the labels and the rules.
 */
public final class WordBar {

    /** The three edit buttons, left to right. */
    public enum Action { EDIT, ADD_AFTER, DELETE }

    /** Shown when an edit button is pressed before a paragraph or a cell is chosen. */
    public static final String PICK_FIRST = "اضغط على فقرة أو خلية أولا، ثم اختر ما تريد";

    private WordBar() {}

    /** The label under the icon. A table cell has its own words for adding and deleting a row. */
    public static String label(Action a, boolean cell) {
        switch (a) {
            case EDIT: return "تعديل";
            case ADD_AFTER: return cell ? "صف بعد" : "فقرة بعد";
            case DELETE: return cell ? "حذف الصف" : "حذف الفقرة";
            default: return "";
        }
    }

    /** True when the cursor is on a paragraph or a cell, so the edit buttons have something to act on. */
    public static boolean hasTarget(WordCursor c) {
        return c != null && c.block() >= 0;
    }

    /** True when the chosen block is a table cell: the cursor carries a row and a column. */
    public static boolean isCell(WordCursor c) {
        return hasTarget(c) && c.row() >= 0 && c.col() >= 0;
    }

    /** How much a button shows: full when there is a target, faded otherwise. */
    public static float alpha(boolean hasTarget) {
        return hasTarget ? 1f : 0.35f;
    }
}
