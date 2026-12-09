package com.hyv.excelviewer;

import java.util.ArrayList;
import java.util.List;

/**
 * The sums behind the page view of a Word file: where the pages start, how wide table columns are on the phone, and how
 * big a picture is. Sizes come in twips (1/20 of a point) and EMU (12700 per point) and go out in dp, which is one
 * point on the phone. Pure logic, so the host tests check it without an Android device.
 */
public final class WordLayout {
    private WordLayout() {
    }

    /** EMU per point. */
    public static final long EMU_PER_POINT = 12700L;

    /** The most pages a file gets from its page breaks, so a file with many breaks stays light. */
    public static final int MAX_PAGES = 2000;

    /** A twip value in dp, rounded and kept in a range. */
    public static int twipsToDp(int twips, int minDp, int maxDp) {
        long dp = Math.round(twips / 20.0);
        return (int) Math.max(minDp, Math.min(maxDp, dp));
    }

    /**
     * The start index of each page. A page starts at block 0 and at every block that begins a new page. Empty when
     * there are no blocks. The count is kept to MAX_PAGES: the last page takes the rest.
     */
    public static List<int[]> pageRanges(boolean[] breakBefore) {
        List<int[]> out = new ArrayList<>();
        int n = breakBefore == null ? 0 : breakBefore.length;
        if (n == 0) return out;
        int start = 0;
        for (int i = 1; i < n; i++) {
            if (breakBefore[i] && out.size() < MAX_PAGES - 1) {
                out.add(new int[] {start, i});
                start = i;
            }
        }
        out.add(new int[] {start, n});
        return out;
    }

    /**
     * The width of each table column in dp, scaled so the table fills the width of the page when it can. A column never
     * gets less than minDp. Empty widths give equal columns. The sum can be more than the width when the minimum
     * columns do not fit: then the table scrolls sideways.
     */
    public static int[] columnDp(int[] twips, int widthDp, int minDp, int columns) {
        int n = Math.max(0, columns);
        int[] out = new int[n];
        if (n == 0) return out;
        boolean usable = twips != null && twips.length >= n;
        if (usable) {
            for (int i = 0; i < n; i++) {
                if (twips[i] <= 0) {
                    usable = false;
                    break;
                }
            }
        }
        if (!usable) {
            int each = Math.max(minDp, widthDp / n);
            for (int i = 0; i < n; i++) out[i] = each;
            return out;
        }
        long sum = 0;
        for (int i = 0; i < n; i++) {
            out[i] = twipsToDp(twips[i], minDp, Integer.MAX_VALUE);
            sum += out[i];
        }
        if (sum <= 0) return out;
        for (int i = 0; i < n; i++) {
            out[i] = (int) Math.max(minDp, Math.round(out[i] * (double) widthDp / sum));
        }
        return out;
    }

    /**
     * The size of a picture in dp, scaled down so it fits the width and height, never scaled up. Null when the file
     * gives no size, so the caller uses the picture as it is.
     */
    public static int[] pictureDp(long cxEmu, long cyEmu, int maxWidthDp, int maxHeightDp) {
        if (cxEmu <= 0 || cyEmu <= 0 || maxWidthDp <= 0 || maxHeightDp <= 0) return null;
        double w = cxEmu / (double) EMU_PER_POINT;
        double h = cyEmu / (double) EMU_PER_POINT;
        double scale = Math.min(1.0, Math.min(maxWidthDp / w, maxHeightDp / h));
        return new int[] {(int) Math.max(1, Math.round(w * scale)), (int) Math.max(1, Math.round(h * scale))};
    }
}
