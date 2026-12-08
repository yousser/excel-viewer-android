package com.hyv.excelviewer;

/** Host-JVM tests for view mode and edit mode. Run with test.sh. */
public final class ViewModeTest {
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
        ViewMode m = new ViewMode();
        // A file opens in view mode: typing does nothing, a cell tap only selects, undo is off.
        check("opens in view mode", ViewMode.Mode.VIEW, m.get());
        check("view mode is not editing", false, m.isEditing());
        check("view mode typing does not change cells", false, m.typingChangesCells());
        check("view mode cell tap does not open keyboard", false, m.cellTapOpensKeyboard());
        check("view mode undo is off", false, m.undoAllowed());

        // The edit button (or a tap on the value bar) starts editing.
        m.startEdit();
        check("edit button starts editing", ViewMode.Mode.EDIT, m.get());
        check("edit mode typing changes cells", true, m.typingChangesCells());
        check("edit mode cell tap opens keyboard", true, m.cellTapOpensKeyboard());
        check("edit mode undo is on", true, m.undoAllowed());

        // The back button goes back to view mode.
        m.stopEdit();
        check("back goes to view mode", ViewMode.Mode.VIEW, m.get());

        // Opening a new file always starts in view mode, even from edit mode.
        m.startEdit();
        m.reset();
        check("new file starts in view mode", ViewMode.Mode.VIEW, m.get());
        check("after reset typing is off", false, m.typingChangesCells());

        // Pure rule: touching the sheet or the formula line only selects; the mode never changes on a tap.
        ViewMode.Mode V = ViewMode.Mode.VIEW, E = ViewMode.Mode.EDIT;
        check("tap cell in view stays in view", V, ViewMode.next(V, ViewMode.Event.TAP_CELL));
        check("tap formula line in view stays in view", V, ViewMode.next(V, ViewMode.Event.TAP_VALUE_BAR));
        check("selection change in view stays in view", V, ViewMode.next(V, ViewMode.Event.SELECTION_CHANGED));
        check("tap cell in edit stays in edit", E, ViewMode.next(E, ViewMode.Event.TAP_CELL));
        check("tap formula line in edit stays in edit", E, ViewMode.next(E, ViewMode.Event.TAP_VALUE_BAR));
        check("selection change in edit stays in edit", E, ViewMode.next(E, ViewMode.Event.SELECTION_CHANGED));
        check("edit button from view goes to edit", E, ViewMode.next(V, ViewMode.Event.EDIT_BUTTON));
        check("edit button in edit stays in edit", E, ViewMode.next(E, ViewMode.Event.EDIT_BUTTON));
        check("back from edit goes to view", V, ViewMode.next(E, ViewMode.Event.BACK));
        check("done from edit goes to view", V, ViewMode.next(E, ViewMode.Event.DONE));
        check("back in view stays in view", V, ViewMode.next(V, ViewMode.Event.BACK));
        check("new file from edit goes to view", V, ViewMode.next(E, ViewMode.Event.NEW_FILE));

        // The instance follows the same rule: a sequence of taps and selections never starts editing.
        ViewMode t = new ViewMode();
        t.on(ViewMode.Event.TAP_CELL);
        t.on(ViewMode.Event.TAP_VALUE_BAR);
        t.on(ViewMode.Event.SELECTION_CHANGED);
        check("taps and selections do not start editing", false, t.isEditing());
        check("taps do not open keyboard", false, t.cellTapOpensKeyboard());
        t.on(ViewMode.Event.EDIT_BUTTON);
        t.on(ViewMode.Event.TAP_CELL);
        check("edit then tap stays in edit", true, t.isEditing());
        t.on(ViewMode.Event.DONE);
        check("done then tap stays in view", false, t.isEditing());

        System.out.println("view mode passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
