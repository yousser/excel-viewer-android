package com.hyv.excelviewer;

import com.hyv.excelviewer.docx.ListNumbers;
import java.util.HashMap;
import java.util.Map;

/** Host checks for Word list markers. */
public final class ListNumbersTest {
    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAILED: " + what);
        }
    }

    public static void main(String[] args) {
        Map<String, ListNumbers.Level[]> defs = new HashMap<>();
        ListNumbers.Level[] dec = new ListNumbers.Level[ListNumbers.LEVELS];
        dec[0] = new ListNumbers.Level("decimal", "%1.");
        dec[1] = new ListNumbers.Level("lowerLetter", "%2)");
        defs.put("1", dec);
        ListNumbers.Level[] bul = new ListNumbers.Level[ListNumbers.LEVELS];
        bul[0] = new ListNumbers.Level("bullet", "");
        defs.put("2", bul);
        ListNumbers.Level[] roman = new ListNumbers.Level[ListNumbers.LEVELS];
        roman[0] = new ListNumbers.Level("upperRoman", "%1");
        defs.put("3", roman);
        ListNumbers n = new ListNumbers(defs);

        check("1.".equals(n.next("1", 0)), "first item is 1.");
        check("a)".equals(n.next("1", 1)), "a deeper item starts at a)");
        check("b)".equals(n.next("1", 1)), "the next deeper item is b)");
        check("2.".equals(n.next("1", 0)), "a top item goes on at 2. and restarts the deeper level");
        check("a)".equals(n.next("1", 1)), "the deeper level starts again after a top item");
        check(ListNumbers.BULLET.equals(n.next("2", 0)), "a bullet list shows a dot");
        check(ListNumbers.BULLET.equals(n.next("9", 0)), "a list with no definition shows a dot");
        check("I".equals(n.next("3", 0)) && "II".equals(n.next("3", 0)), "Roman numerals count up");
        check(ListNumbers.BULLET.equals(n.next("4", 0)), "a list with no definition gives a dot");
        check(ListNumbers.format(4, "lowerRoman").equals("iv"), "lower Roman 4 is iv");
        check(ListNumbers.format(27, "upperLetter").equals("AA"), "letters carry over: 27 is AA");
        check(ListNumbers.format(3, "none").isEmpty(), "no format gives no marker");

        if (failed > 0) {
            System.out.println("ListNumbersTest failed " + failed);
            System.exit(1);
        }
        System.out.println("ListNumbersTest: all checks passed");
    }
}
