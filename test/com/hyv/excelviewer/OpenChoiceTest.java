package com.hyv.excelviewer;

/** Host-JVM tests for the unsaved-edits choice when a new file is opened. Run with test.sh. */
public final class OpenChoiceTest {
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
        // No unsaved edits: the new file opens at once, nobody is asked.
        check("clean file opens without asking", false, OpenChoice.mustAsk(false));
        // Unsaved edits: the member is asked first.
        check("unsaved edits are asked about", true, OpenChoice.mustAsk(true));

        // The three answers.
        check("save copy then open", OpenChoice.Next.SAVE_THEN_OPEN, OpenChoice.after(OpenChoice.Choice.SAVE_COPY));
        check("discard then open", OpenChoice.Next.OPEN, OpenChoice.after(OpenChoice.Choice.DISCARD));
        check("cancel keeps the current file", OpenChoice.Next.STAY, OpenChoice.after(OpenChoice.Choice.CANCEL));

        System.out.println("open choice passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
