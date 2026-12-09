package com.hyv.excelviewer.docx;

import java.util.Collections;
import java.util.HashMap;
import java.util.Map;

/**
 * Numbers the items of the Word lists in a document. Each list (by its number id) keeps one counter per level. An item
 * adds one to its level and starts the deeper levels again. Bullets are shown as a dot. Pure logic, so the host tests
 * check it without an Android device.
 */
public final class ListNumbers {
    /** The number of levels a Word list has. */
    public static final int LEVELS = 9;

    /** The marker shown for a bullet item. */
    public static final String BULLET = "•";

    /** The format and the marker text of one level, as the numbering part gives them. */
    public static final class Level {
        /** For example "decimal", "lowerLetter", "upperRoman", "bullet" or "none". */
        public final String format;
        /** The marker text with %1 to %9 for the counters of the levels, or null when the file gives none. */
        public final String text;
        /** The paragraph formatting the level sets, such as its indents, under the keys of WordFormat. Never null. */
        private final Map<String, String> para;

        public Level(String format, String text) {
            this(format, text, null);
        }

        /** A level with the paragraph formatting the numbering part gives it. Null means it sets none. */
        public Level(String format, String text, Map<String, String> para) {
            this.format = format == null ? "decimal" : format;
            this.text = text;
            this.para = para == null
                    ? Collections.<String, String>emptyMap()
                    : Collections.unmodifiableMap(new HashMap<>(para));
        }

        /** The paragraph formatting of the level, such as its indents. Empty when the level sets none. */
        public Map<String, String> paragraph() {
            return para;
        }
    }

    private final Map<String, Level[]> defs;
    private final Map<String, int[]> counters = new HashMap<>();

    /** The definitions by number id. A list whose id has no definition is shown with bullets. */
    public ListNumbers(Map<String, Level[]> defs) {
        this.defs = defs;
    }

    /** The paragraph formatting of a list level, such as its indents. Empty when the list or the level sets none. */
    public Map<String, String> paragraph(String numId, int level) {
        Level[] d = defs == null || numId == null ? null : defs.get(numId);
        int lv = Math.max(0, Math.min(LEVELS - 1, level));
        Level l = d == null || lv >= d.length ? null : d[lv];
        return l == null ? Collections.<String, String>emptyMap() : l.paragraph();
    }

    /** Counts one more item of the list at this level and returns its marker. */
    public String next(String numId, int level) {
        int lv = Math.max(0, Math.min(LEVELS - 1, level));
        int[] c = counters.get(numId);
        if (c == null) {
            c = new int[LEVELS];
            counters.put(numId, c);
        }
        advance(c, lv);
        Level[] d = defs == null ? null : defs.get(numId);
        return marker(d, c, lv);
    }

    /** Adds one at the level and starts the deeper levels again. */
    static void advance(int[] counters, int level) {
        counters[level]++;
        for (int i = level + 1; i < counters.length; i++) counters[i] = 0;
    }

    /** The marker of one item at a level, given the counters of the list and the definitions of its levels. */
    static String marker(Level[] defs, int[] counters, int level) {
        Level l = defs == null || level >= defs.length ? null : defs[level];
        String fmt = l == null ? "bullet" : l.format;
        if ("bullet".equals(fmt)) return BULLET;
        if ("none".equals(fmt)) return "";
        String text = l == null || l.text == null || l.text.isEmpty() ? "%" + (level + 1) + "." : l.text;
        StringBuilder out = new StringBuilder();
        for (int i = 0; i < text.length(); i++) {
            char ch = text.charAt(i);
            if (ch == '%' && i + 1 < text.length()) {
                char d = text.charAt(i + 1);
                if (d >= '1' && d <= '9') {
                    int k = d - '1';
                    Level lk = defs == null || k >= defs.length ? null : defs[k];
                    int n = Math.max(1, counters[k]);
                    out.append(format(n, lk == null ? "decimal" : lk.format));
                    i++;
                    continue;
                }
            }
            out.append(ch);
        }
        return out.toString();
    }

    /** A counter as the format asks: digits, letters or Roman numerals. Unknown formats show digits. */
    public static String format(int n, String fmt) {
        if ("bullet".equals(fmt)) return BULLET;
        if ("none".equals(fmt)) return "";
        if ("lowerLetter".equals(fmt)) return letters(n, 'a');
        if ("upperLetter".equals(fmt)) return letters(n, 'A');
        if ("lowerRoman".equals(fmt)) return roman(n).toLowerCase(java.util.Locale.ROOT);
        if ("upperRoman".equals(fmt)) return roman(n);
        if ("decimalZero".equals(fmt) && n < 10) return "0" + n;
        return Integer.toString(n);
    }

    private static String letters(int n, char base) {
        StringBuilder sb = new StringBuilder();
        int v = n;
        while (v > 0) {
            v--;
            sb.insert(0, (char) (base + v % 26));
            v /= 26;
        }
        return sb.toString();
    }

    private static String roman(int n) {
        int[] values = {1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1};
        String[] symbols = {"M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I"};
        StringBuilder sb = new StringBuilder();
        int v = n;
        for (int i = 0; i < values.length; i++) {
            while (v >= values[i]) {
                sb.append(symbols[i]);
                v -= values[i];
            }
        }
        return sb.toString();
    }
}
