package com.hyv.excelviewer;

import com.hyv.excelviewer.docx.WordFormat;

import java.util.HashMap;
import java.util.Map;

/** Host checks for the reading direction of Word paragraphs and the side of their indents. */
public final class WordDirectionTest {
    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAILED: " + what);
        }
    }

    private static Map<String, String> map(String... kv) {
        Map<String, String> m = new HashMap<>();
        for (int i = 0; i < kv.length; i += 2) m.put(kv[i], kv[i + 1]);
        return m;
    }

    public static void main(String[] args) {
        // A paragraph the file does not describe takes its direction from the text.
        check(WordDirection.direction(null, false) == WordDirection.AUTO, "unknown paragraph is automatic");
        // The file's bidi flag decides; absent means left-to-right.
        check(WordDirection.direction(map(WordFormat.BIDI, WordFormat.ON), true) == WordDirection.RTL,
                "bidi paragraph is right-to-left");
        check(WordDirection.direction(map(), true) == WordDirection.LTR, "no bidi flag is left-to-right");
        check(WordDirection.direction(map(WordFormat.BIDI, "0"), true) == WordDirection.LTR,
                "explicit bidi off is left-to-right");
        check(WordDirection.direction(null, true) == WordDirection.LTR, "known paragraph without props is left-to-right");
        check(WordDirection.rtl(map(WordFormat.BIDI, WordFormat.ON)) && !WordDirection.rtl(null), "rtl flag");

        // Indents: the lead side is the right in a right-to-left paragraph, the left otherwise.
        int[] ltr = WordDirection.physical(false, 10, 20);
        check(ltr[0] == 10 && ltr[1] == 20, "left-to-right keeps the sides");
        int[] rtl = WordDirection.physical(true, 10, 20);
        check(rtl[0] == 20 && rtl[1] == 10, "right-to-left swaps the sides");

        // Alignment follows the file: in a right-to-left paragraph left means the start edge, on the right.
        check(WordFormat.align(map(WordFormat.JC, "left", WordFormat.BIDI, WordFormat.ON)) == WordFormat.RIGHT,
                "left in a right-to-left paragraph is the start edge");
        check(WordFormat.align(map(WordFormat.JC, "left")) == WordFormat.LEFT,
                "left in a left-to-right paragraph stays left");
        check(WordFormat.align(map(WordFormat.JC, "right", WordFormat.BIDI, WordFormat.ON)) == WordFormat.LEFT,
                "right in a right-to-left paragraph is the end edge");

        if (failed > 0) {
            System.out.println(failed + " check(s) failed");
            System.exit(1);
        }
        System.out.println("WordDirectionTest passed");
    }
}
