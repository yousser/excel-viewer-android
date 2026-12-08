package com.hyv.excelviewer;

/** Host-JVM tests for what the back button does. Run with test.sh. */
public final class ViewModeBackTest {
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
        ViewMode.Mode V = ViewMode.Mode.VIEW, E = ViewMode.Mode.EDIT;
        ViewMode.BackAction EDIT_TO_VIEW = ViewMode.BackAction.EDIT_TO_VIEW;
        ViewMode.BackAction VIEW_TO_START = ViewMode.BackAction.VIEW_TO_START;
        ViewMode.BackAction EXIT = ViewMode.BackAction.EXIT;

        // Editing: back goes to view mode, whether or not a sheet is open (it is always open while editing).
        check("back in edit goes to view", EDIT_TO_VIEW, ViewMode.backAction(E, true));
        check("back in edit with no sheet goes to view", EDIT_TO_VIEW, ViewMode.backAction(E, false));

        // View mode with a sheet open: back closes the file and shows the start screen.
        check("back in view with sheet goes to start", VIEW_TO_START, ViewMode.backAction(V, true));

        // The start screen (no sheet open): back leaves the app.
        check("back on start screen exits", EXIT, ViewMode.backAction(V, false));

        // The whole sequence: edit, back to view, back to start, back exits.
        ViewMode m = new ViewMode();
        m.startEdit();
        boolean sheetOpen = true;
        check("step 1 from edit", EDIT_TO_VIEW, ViewMode.backAction(m.get(), sheetOpen));
        m.stopEdit();
        check("step 1 leaves edit mode", V, m.get());
        check("step 2 from view with sheet", VIEW_TO_START, ViewMode.backAction(m.get(), sheetOpen));
        sheetOpen = false;
        m.reset();
        check("step 3 on start screen exits", EXIT, ViewMode.backAction(m.get(), sheetOpen));

        // Back never starts editing and never changes the mode by itself: the decision is only a choice of action.
        check("back in view keeps view mode", V, m.get());

        System.out.println("view mode back passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
