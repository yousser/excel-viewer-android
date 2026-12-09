package com.hyv.excelviewer;

import java.util.Arrays;

/** Host checks for the text pieces of the Word selection: replacing a selected part and joining the copied parts. */
public final class WordTextSelectTest {
    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAILED: " + what);
        }
    }

    public static void main(String[] args) {
        String s = "مرحبا بالعالم";
        check(WordText.replaceRange(s, 6, 13, "الدنيا").equals("مرحبا الدنيا"), "a selected word is replaced");
        check(WordText.replaceRange(s, 6, 6, "يا ").equals("مرحبا يا بالعالم"), "an empty range inserts at the caret");
        check(WordText.replaceRange(s, 13, 6, "x").equals("مرحبا x"), "a backwards range is taken in order");
        check(WordText.replaceRange(s, 0, 99, "").equals(""), "a range past the end is clamped");
        check(WordText.replaceRange(s, -5, 5, "ab").equals("ab بالعالم"), "a range before the start is clamped");
        check(WordText.replaceRange("", 0, 0, "نص").equals("نص"), "insert into an empty text");
        check(WordText.replaceRange("abc", 1, 2, "a\nb").equals("aa\nbc"), "a line break is inserted as it is");

        check(WordText.joinParts(Arrays.asList("أول", "ثان", "ثالث")).equals("أول\nثان\nثالث"),
                "parts are joined with a line break");
        check(WordText.joinParts(Arrays.asList("أول", "", "ثان")).equals("أول\nثان"), "empty parts are left out");
        check(WordText.joinParts(Arrays.<String>asList()).isEmpty(), "no parts give an empty text");
        check(WordText.joinParts(Arrays.asList("وحيد")).equals("وحيد"), "one part is kept as it is");

        System.out.println(failed == 0 ? "WordTextSelectTest ok" : "WordTextSelectTest failed: " + failed);
        if (failed > 0) System.exit(1);
    }
}
