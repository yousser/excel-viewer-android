package com.hyv.excelviewer;

import java.util.List;

/** Host checks for the page and table sums and the picture size of the Word view, and for the cursor model. */
public final class WordLayoutTest {
    private static int failed = 0;

    private static void check(boolean ok, String what) {
        if (!ok) {
            failed++;
            System.out.println("FAILED: " + what);
        }
    }

    public static void main(String[] args) {
        // Page breaks: a page starts at 0 and at every marked block.
        check(WordLayout.pageRanges(new boolean[0]).isEmpty(), "no blocks, no pages");
        List<int[]> one = WordLayout.pageRanges(new boolean[] {false, false, false});
        check(one.size() == 1 && one.get(0)[0] == 0 && one.get(0)[1] == 3, "no breaks, one page");
        List<int[]> three = WordLayout.pageRanges(new boolean[] {false, true, false, true});
        check(three.size() == 3, "two breaks, three pages");
        check(three.get(0)[1] == 1 && three.get(1)[0] == 1 && three.get(1)[1] == 3, "page ranges follow the breaks");
        check(three.get(2)[0] == 3 && three.get(2)[1] == 4, "last page ends at the last block");
        boolean[] many = new boolean[WordLayout.MAX_PAGES + 50];
        java.util.Arrays.fill(many, true);
        List<int[]> capped = WordLayout.pageRanges(many);
        check(capped.size() == WordLayout.MAX_PAGES, "pages are capped");
        check(capped.get(capped.size() - 1)[1] == many.length, "capped pages still cover every block");

        // Twips to dp: 20 twips make one point, which is one dp.
        check(WordLayout.twipsToDp(1440, 8, 32) == 32, "one inch of margin is clamped to the maximum");
        check(WordLayout.twipsToDp(100, 8, 32) == 8, "a tiny margin is raised to the minimum");
        check(WordLayout.twipsToDp(240, 8, 32) == 12, "240 twips is 12 dp");

        // Columns: scaled to the page width, minimum kept, equal split without widths.
        int[] fill = WordLayout.columnDp(new int[] {2000, 2000}, 300, 48, 2);
        check(fill[0] == 150 && fill[1] == 150, "two equal widths fill 300 dp");
        int[] uneven = WordLayout.columnDp(new int[] {1000, 3000}, 400, 48, 2);
        check(uneven[0] == 100 && uneven[1] == 300, "uneven widths keep their ratio");
        int[] equal = WordLayout.columnDp(null, 300, 48, 3);
        check(equal.length == 3 && equal[0] == 100, "no widths give equal columns");
        int[] zero = WordLayout.columnDp(new int[] {0, 0}, 300, 48, 2);
        check(zero[0] == 150 && zero[1] == 150, "zero widths give equal columns");
        int[] tight = WordLayout.columnDp(new int[] {1440, 1440, 1440, 1440}, 100, 48, 4);
        int sumTight = 0;
        for (int v : tight) sumTight += v;
        check(sumTight > 100, "minimum columns that do not fit make the table wider than the page");
        check(WordLayout.columnDp(new int[0], 300, 48, 0).length == 0, "no columns");

        // Pictures: EMU to points, scaled down only.
        int[] big = WordLayout.pictureDp(12700L * 800, 12700L * 400, 300, 500);
        check(big != null && big[0] == 300 && big[1] == 150, "wide picture is fitted to the width");
        int[] small = WordLayout.pictureDp(12700L * 100, 12700L * 50, 300, 500);
        check(small != null && small[0] == 100 && small[1] == 50, "small picture is not scaled up");
        check(WordLayout.pictureDp(0, 0, 300, 500) == null, "unknown picture size gives null");

        // Cursor: a tap sets the cell, a long press starts a selection, a drag extends it.
        WordCursor c = new WordCursor();
        c.tap(4, 1, 2);
        check(c.block() == 4 && c.row() == 1 && c.col() == 2 && !c.hasSelection(), "tap sets the cursor");
        c.startSelection(2);
        check(c.hasSelection() && c.isSelected(2) && !c.isSelected(3), "long press selects one block");
        c.extendTo(5);
        check(c.selectionFrom() == 2 && c.selectionTo() == 5 && c.isSelected(4), "drag extends the selection");
        c.extendTo(0);
        check(c.selectionFrom() == 0 && c.selectionTo() == 2, "drag back up selects the other way");
        c.tap(1, -1, -1);
        check(!c.hasSelection() && c.block() == 1, "a tap clears the selection");
        WordCursor d = new WordCursor();
        d.extendTo(3);
        check(!d.hasSelection(), "a drag without a long press selects nothing");
        c.startSelection(6);
        c.keepWithin(4);
        check(c.block() == -1 && !c.hasSelection(), "a cursor past the end of the file is dropped");

        // Page count: the blocks flow on pages of the text height; a page break starts a new page when the page has content.
        check(WordLayout.pageCount(new double[0], null, 100) == 1, "no blocks, one page");
        check(WordLayout.pageCount(new double[] {30, 30, 30}, null, 100) == 1, "three short blocks fit one page");
        check(WordLayout.pageCount(new double[] {60, 60}, null, 100) == 2, "a block that does not fit moves on, and the next runs on");
        check(WordLayout.pageCount(new double[] {100, 100, 100}, null, 100) == 3, "blocks filling pages exactly give one page each");
        check(WordLayout.pageCount(new double[] {250}, null, 100) == 3, "a tall block runs over pages");
        check(WordLayout.pageCount(new double[] {10, 10, 10}, new boolean[] {false, true, false}, 100) == 2,
                "a break starts a new page");
        check(WordLayout.pageCount(new double[] {10, 10}, new boolean[] {true, false}, 100) == 1,
                "a break before the first block does not add a page");
        check(WordLayout.pageCount(new double[] {10, 10}, new boolean[] {false, true}, 100) == 2,
                "a break right after a page is started makes a new page");
        check(WordLayout.pageCount(new double[] {0, 0, 0}, new boolean[] {false, true, true}, 100) == 1,
                "empty blocks with breaks and no content keep one page");
        check(WordLayout.pageCount(new double[] {50, 50}, null, 0) == 1, "no page height gives one page");
        check(WordLayout.pageCount(new double[] {Double.NaN, 40}, null, 100) == 1, "a broken height counts as nothing");
        int[] starts = WordLayout.blockPages(new double[] {60, 60, 10}, null, 100);
        check(starts.length == 4 && starts[0] == 1 && starts[1] == 2 && starts[2] == 2 && starts[3] == 2,
                "block pages: a block that does not fit on the rest of the page moves to the next page");
        check(WordLayout.pageCount(new double[] {1, 1}, null, 0.5) == 4, "tiny pages: each block spans two of them");

        // Real page sizes: A4 with 2.5 cm top and bottom margins (1418 twips), and Letter with 1 inch margins.
        check(Math.abs(WordLayout.textHeightDp(16838, 1418, 1418) - 14002 / 20.0) < 0.01, "A4 text height from the margins");
        check(Math.abs(WordLayout.textHeightDp(15840, 1440, 1440) - 648) < 0.01, "Letter text height is 648 pt");
        check(Math.abs(WordLayout.textHeightDp(0, 1440, 1440) - 0.05) < 0.001, "a broken page size never gives zero height");
        double a4Text = WordLayout.textHeightDp(16838, 1440, 1440);
        double[] five = {300, 300, 300, 300, 300};
        int[] a4Pages = WordLayout.blockPages(five, null, a4Text);
        check(a4Pages[5] == 3, "five 300 pt blocks on an A4 page make three pages");
        List<int[]> a4Ranges = WordLayout.pageRangesOf(a4Pages);
        check(a4Ranges.size() == 3 && a4Ranges.get(0)[1] == 2 && a4Ranges.get(1)[0] == 2 && a4Ranges.get(1)[1] == 4
                && a4Ranges.get(2)[0] == 4 && a4Ranges.get(2)[1] == 5, "each A4 page holds the blocks that fit it");
        check(WordLayout.pageRangesOf(new int[] {1}).size() == 0, "no blocks, no page ranges");
        double[] huge = new double[3000];
        java.util.Arrays.fill(huge, 100);
        check(WordLayout.pageCount(huge, null, 100) == WordLayout.MAX_PAGES, "page count is capped");

        if (failed > 0) {
            System.out.println("WordLayoutTest failed " + failed);
            System.exit(1);
        }
        System.out.println("WordLayoutTest: all checks passed");
    }
}
