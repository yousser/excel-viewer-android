package com.hyv.excelviewer;

/**
 * Word boundaries in the text of a paragraph, for a long press that selects a word. A word is a run of letters,
 * digits, marks and underscores. Offsets are in UTF-16 units, as in the text view. Pure logic.
 */
public final class WordText {
    private WordText() {
    }

    /** True when the code point belongs to a word. Arabic vowel marks count as part of the word. */
    public static boolean isWordChar(int cp) {
        if (Character.isLetterOrDigit(cp) || cp == '_') return true;
        int t = Character.getType(cp);
        return t == Character.NON_SPACING_MARK || t == Character.ENCLOSING_MARK || t == Character.COMBINING_SPACING_MARK;
    }

    /** The start of the word at the offset. An offset that is not on a word gives itself. */
    public static int wordStart(String s, int offset) {
        int i = clamp(offset, s.length());
        if (!isWordAt(s, i) && isWordAt(s, i - 1)) i = i - 1;
        if (!isWordAt(s, i)) return i;
        while (i > 0) {
            int prev = s.codePointBefore(i);
            if (!isWordChar(prev)) break;
            i -= Character.charCount(prev);
        }
        return i;
    }

    /** The end of the word at the offset, exclusive. An offset that is not on a word gives itself. */
    public static int wordEnd(String s, int offset) {
        int i = clamp(offset, s.length());
        if (!isWordAt(s, i)) return i;
        while (i < s.length()) {
            int cp = s.codePointAt(i);
            if (!isWordChar(cp)) break;
            i += Character.charCount(cp);
        }
        return i;
    }

    private static boolean isWordAt(String s, int i) {
        return i >= 0 && i < s.length() && isWordChar(s.codePointAt(i));
    }

    /** The offset limited to the text: from 0 to the length. */
    public static int clamp(int offset, int length) {
        return Math.max(0, Math.min(offset, length));
    }
}
