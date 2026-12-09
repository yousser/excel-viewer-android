package com.hyv.excelviewer.xlsx;

/**
 * Host-JVM checks for number formats given a value that is not finite: each code gives #NUM! and nothing throws.
 * Run with test.sh.
 */
public final class NanFormatTest {
    static int failures = 0, passes = 0;

    static void check(String name, Object expected, Object actual) {
        boolean ok = expected == null ? actual == null : expected.equals(actual);
        if (ok) passes++;
        else {
            failures++;
            System.out.println("FAIL " + name + ": expected [" + expected + "] got [" + actual + "]");
        }
    }

    /** The text for a value under a code, or the name of the exception it threw. */
    static String format(double v, String code) {
        try {
            return CellFormat.formatNumber(v, code, false);
        } catch (RuntimeException e) {
            return "threw " + e.getClass().getSimpleName();
        }
    }

    public static void main(String[] args) {
        String[] codes = {null, "", "General", "@", "0", "0.00", "#,##0.00", "0.00E+00", "0%", "0.0,,\"M\"",
                "#,##0 €;-#,##0 €", "yyyy-mm-dd", "h:mm AM/PM", "dd/mm/yyyy hh:mm", "[Red]0.00;[Blue]-0.00"};
        double[] values = {Double.NaN, Double.POSITIVE_INFINITY, Double.NEGATIVE_INFINITY};
        for (double v : values) {
            for (String code : codes) {
                check("non-finite " + v + " under [" + code + "]", "#NUM!", format(v, code));
            }
        }

        check("plain text of NaN", "#NUM!", CellFormat.plainNumber(Double.NaN));
        check("plain text of Infinity", "#NUM!", CellFormat.plainNumber(Double.POSITIVE_INFINITY));
        check("general of NaN", "#NUM!", CellFormat.general(Double.NaN));

        // A finite number still formats as before.
        check("finite general", "12.5", CellFormat.formatNumber(12.5, null, false));
        check("finite plain", "12.5", CellFormat.plainNumber(12.5));

        System.out.println("nan format passed " + passes + ", failed " + failures);
        if (failures > 0) System.exit(1);
    }
}
