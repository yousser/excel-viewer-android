package com.hyv.excelviewer;

/** Host checks for the Word view's fit to width: the side space of a page sheet with and without fit. */
public final class WordFitTest {
    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAILED: " + what);
        }
    }

    public static void main(String[] args) {
        check(WordFit.sideDp(30, false) == 30, "without fit the file's margin is kept");
        check(WordFit.sideDp(30, true) == WordFit.SIDE_DP, "with fit a wide margin shrinks to the fit space");
        check(WordFit.sideDp(8, true) == 8, "with fit a narrow margin is not widened");
        check(WordFit.sideDp(48, true) < 48, "fit makes the text area wider than a wide margin would");
        check(WordFit.sideDp(0, true) == 0, "with fit a zero margin stays zero");
        check(WordFit.SIDE_DP > 0, "the fit space is a positive number");

        if (failed > 0) {
            System.out.println("WordFitTest: " + failed + " checks failed");
            System.exit(1);
        }
        System.out.println("WordFitTest: all checks passed");
    }
}
