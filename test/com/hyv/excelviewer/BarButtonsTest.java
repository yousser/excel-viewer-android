package com.hyv.excelviewer;

import java.io.File;
import java.util.Arrays;
import java.util.List;

/**
 * Host-JVM checks for the bottom bar: the button order in view mode and in edit mode, the labels, and that every
 * button has its icon file in res/drawable. Run with test.sh; the argument is the project folder.
 */
public final class BarButtonsTest {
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
        File root = new File(args.length > 0 ? args[0] : ".");

        // View mode: edit, fit to screen, search and replace, tools (in this order, as the member's screenshot).
        List<BarButtons.Item> view = BarButtons.viewRow();
        check("view row order", Arrays.asList(BarButtons.Item.EDIT, BarButtons.Item.FIT, BarButtons.Item.SEARCH, BarButtons.Item.TOOLS), view);
        check("view row has no edit-only button", false, view.contains(BarButtons.Item.DONE) || view.contains(BarButtons.Item.BOLD));

        // Edit mode: keyboard, merge, fill, font, bold, done; no view-only button.
        List<BarButtons.Item> edit = BarButtons.editRow();
        check("edit row order", Arrays.asList(BarButtons.Item.KEYBOARD, BarButtons.Item.MERGE, BarButtons.Item.FILL_COLOUR,
                BarButtons.Item.FONT_COLOUR, BarButtons.Item.BOLD, BarButtons.Item.DONE), edit);
        check("edit row has no view-only button", false, edit.contains(BarButtons.Item.TOOLS) || edit.contains(BarButtons.Item.FIT));

        // Labels: the fit and tools labels are the member's words.
        check("fit label", "ملاءمة الشاشة", BarButtons.label(BarButtons.Item.FIT));
        check("tools label", "أدوات", BarButtons.label(BarButtons.Item.TOOLS));
        check("phone label is gone", false, BarButtons.label(BarButtons.Item.FIT).contains("الهاتف"));

        // Every button in both rows, and every item in the enum, has a label and an icon file.
        for (BarButtons.Item it : BarButtons.Item.values()) {
            check("label for " + it, true, !BarButtons.label(it).isEmpty());
            String icon = BarButtons.iconName(it);
            check("icon name for " + it, true, icon.startsWith("tb_"));
            check("icon file for " + it, true, new File(root, "res/drawable/" + icon + ".xml").isFile());
        }
        for (BarButtons.Item it : view) check("view button has drawable: " + it, true, new File(root, "res/drawable/" + BarButtons.iconName(it) + ".xml").isFile());
        for (BarButtons.Item it : edit) check("edit button has drawable: " + it, true, new File(root, "res/drawable/" + BarButtons.iconName(it) + ".xml").isFile());

        System.out.println("bar buttons passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
