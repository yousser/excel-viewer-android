package com.hyv.excelviewer;

/** Host checks for the caret and selection of the Word preview: word boundaries, taps, long presses and drags. */
public final class WordCaretTest {
    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAILED: " + what);
        }
    }

    public static void main(String[] args) {
        // Word boundaries, Arabic with a vowel mark and Latin text with digits.
        String ar = "مرحبا بالعالم 2026.";
        check(WordText.wordStart(ar, 2) == 0 && WordText.wordEnd(ar, 2) == 5, "first Arabic word");
        check(WordText.wordStart(ar, 7) == 6 && WordText.wordEnd(ar, 7) == 13, "second Arabic word");
        check(WordText.wordStart(ar, 5) == 0 && WordText.wordEnd(ar, 5) == 5, "offset right after a word");
        check(WordText.wordStart(ar, 13) == 6 && WordText.wordEnd(ar, 13) == 13, "a space after a word ends it");
        check(WordText.wordStart(ar, 14) == 14 && WordText.wordEnd(ar, 14) == 18, "digits form a word");
        check(WordText.wordStart(" x", 0) == 0 && WordText.wordEnd(" x", 0) == 0, "a space at the start is no word");
        String vowels = "كَتَبَ";
        check(WordText.wordStart(vowels, 3) == 0 && WordText.wordEnd(vowels, 3) == vowels.length(),
                "vowel marks stay inside the word");
        String mix = "ab_12 x";
        check(WordText.wordEnd(mix, 0) == 5, "letters, digits and underscore form one word");
        check(WordText.wordStart(mix, 6) == 6 && WordText.wordEnd(mix, 6) == 7, "single letter word");
        check(WordText.wordStart("", 0) == 0 && WordText.wordEnd("", 0) == 0, "empty text");
        check(WordText.clamp(-3, 4) == 0 && WordText.clamp(9, 4) == 4, "offsets are clamped");

        // A tap places the caret and clears the selection; the caret is clamped to the text.
        WordCaret c = new WordCaret();
        check(!c.hasCaret() && !c.hasSelection(), "nothing placed at first");
        c.tap(3, 10);
        check(c.hasCaret() && c.caret() == 3 && !c.hasSelection(), "tap places the caret");
        c.tap(40, 10);
        check(c.caret() == 10, "a tap past the end is at the end");

        // A long press selects the word; a drag moves the end; handles move one end each.
        c.select(2, 6, 10);
        check(c.hasSelection() && c.selectionFrom() == 2 && c.selectionTo() == 6, "selection from and to");
        check(c.caret() == 6, "the caret follows the selection end");
        c.extend(8, 10);
        check(c.selectionFrom() == 2 && c.selectionTo() == 8, "drag extends the end");
        c.moveHandle(true, 0, 10);
        check(c.selectionFrom() == 0 && c.selectionTo() == 8, "start handle moves the start");
        c.moveHandle(false, 1, 10);
        check(c.selectionFrom() == 0 && c.selectionTo() == 1, "end handle moves the end");
        c.moveHandle(false, 0, 10);
        check(!c.hasSelection(), "a selection of nothing is no selection");
        c.select(5, 5, 10);
        check(!c.hasSelection() && c.caret() == 5, "an empty selection leaves the caret");

        // Extending or moving without a selection does nothing.
        WordCaret d = new WordCaret();
        d.extend(4, 10);
        d.moveHandle(true, 4, 10);
        check(!d.hasCaret() && !d.hasSelection(), "no selection means no drag");

        // Text that gets shorter drops the caret or selection that no longer fit.
        c.select(2, 8, 10);
        c.keepWithin(5);
        check(!c.hasSelection() && !c.hasCaret(), "selection beyond the new length is dropped");
        c.tap(4, 10);
        c.keepWithin(4);
        check(c.hasCaret() && c.caret() == 4, "caret at the new end is kept");
        c.clear();
        check(!c.hasCaret(), "clear removes the caret");

        if (failed > 0) {
            System.out.println(failed + " check(s) failed");
            System.exit(1);
        }
        System.out.println("WordCaretTest passed");
    }
}
