package com.hyv.excelviewer;

import java.util.Arrays;
import java.util.List;

/** Host checks for the Word selection dropdown: its items, their order, and the rules for paste. */
public final class WordMenuTest {
    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAILED: " + what);
        }
    }

    public static void main(String[] args) {
        // The editable copy: copy, paste and select all, in that order.
        List<WordMenu.Item> edit = WordMenu.items(true, true);
        check(edit.size() == 3, "editable copy has three items");
        check(edit.get(0).action == WordMenu.Action.COPY && edit.get(0).label.equals("نسخ"), "first item is copy");
        check(edit.get(1).action == WordMenu.Action.PASTE && edit.get(1).label.equals("لصق"), "second item is paste");
        check(edit.get(2).action == WordMenu.Action.SELECT_ALL && edit.get(2).label.equals("تحديد الكل"),
                "third item is select all");
        check(edit.get(0).enabled && edit.get(1).enabled && edit.get(2).enabled, "all enabled with text on the clipboard");

        // An empty clipboard greys paste only; copy and select all stay live.
        List<WordMenu.Item> empty = WordMenu.items(true, false);
        check(empty.size() == 3, "paste stays in the list with an empty clipboard");
        check(empty.get(1).action == WordMenu.Action.PASTE && !empty.get(1).enabled, "paste greyed when clipboard is empty");
        check(empty.get(0).enabled && empty.get(2).enabled, "copy and select all live with an empty clipboard");

        // The read-only view: no paste at all, whatever the clipboard holds.
        List<WordMenu.Item> view = WordMenu.items(false, true);
        List<WordMenu.Action> actions = new java.util.ArrayList<>();
        for (WordMenu.Item i : view) actions.add(i.action);
        check(actions.equals(Arrays.asList(WordMenu.Action.COPY, WordMenu.Action.SELECT_ALL)),
                "read-only view has copy and select all only");
        check(WordMenu.items(false, false).size() == 2, "read-only view ignores the clipboard");

        System.out.println(failed == 0 ? "WordMenuTest ok" : "WordMenuTest failed: " + failed);
        if (failed > 0) System.exit(1);
    }
}
