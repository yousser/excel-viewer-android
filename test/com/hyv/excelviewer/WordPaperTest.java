package com.hyv.excelviewer;

/** Host checks for the page colours of the Word view: which colours need light text, and the text colour for each. */
public final class WordPaperTest {
    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAILED: " + what);
        }
    }

    public static void main(String[] args) {
        check(!WordPaper.lightText(WordPaper.PEACH), "peach is light, so the text stays dark");
        check(!WordPaper.lightText(WordPaper.BLUE), "light blue is light, so the text stays dark");
        check(WordPaper.lightText(WordPaper.GREY), "grey is dark enough for light text");
        check(WordPaper.lightText(WordPaper.BLACK), "black needs light text");
        check(!WordPaper.lightText(0xFFFFFFFF), "white needs dark text");
        check(WordPaper.textOn(WordPaper.BLACK) == WordPaper.LIGHT_TEXT, "text on black is light");
        check(WordPaper.textOn(WordPaper.PEACH) == WordPaper.DARK_TEXT, "text on peach is dark");
        check(Math.abs(WordPaper.brightness(WordPaper.BLACK)) < 1e-9, "black has no brightness");
        check(Math.abs(WordPaper.brightness(0xFFFFFFFF) - 1.0) < 1e-9, "white has full brightness");
        check(WordPaper.brightness(0x00FFFFFF) == WordPaper.brightness(0xFFFFFFFF), "the alpha does not change the brightness");

        if (failed > 0) {
            System.out.println("WordPaperTest failed " + failed);
            System.exit(1);
        }
        System.out.println("WordPaperTest: all checks passed");
    }
}
