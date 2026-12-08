package com.hyv.excelviewer;

import android.content.Context;
import android.graphics.Canvas;
import android.graphics.Color;
import android.graphics.Paint;
import android.graphics.Rect;
import android.graphics.Typeface;
import android.text.Layout;
import android.text.StaticLayout;
import android.text.TextDirectionHeuristics;
import android.text.TextPaint;
import android.text.TextUtils;
import android.view.GestureDetector;
import android.view.MotionEvent;
import android.view.View;
import android.widget.OverScroller;

import com.hyv.excelviewer.xlsx.CellFormat;
import com.hyv.excelviewer.xlsx.FitView;
import com.hyv.excelviewer.xlsx.ScreenLooks;
import com.hyv.excelviewer.xlsx.Workbook;

import java.util.HashMap;
import java.util.List;
import java.util.LinkedHashMap;
import java.util.Map;

/**
 * Two-way scrolling grid. Columns and rows are laid out in px from the sheet's widths and
 * heights. In right-to-left sheets the columns run from the right edge and the row headers
 * sit on the right.
 */
public class GridView extends View {

    public interface Listener {
        void onSelectionChanged(int row, int col);
    }

    private static final int GRID_COLOR = 0xFFD9D9D9;
    private static final int HEADER_BG = 0xFFF3F3F3;
    private static final int HEADER_TEXT = 0xFF444444;
    private static final int SEL_COLOR = 0xFF1A73E8;

    private final float density;
    private final float zoom;
    // The header sizes when the headings show; headerW and headerH drop to 0 when they are hidden.
    private final float fullHeaderW, fullHeaderH, pad;
    private float headerW, headerH;
    private boolean headingsShown = true;

    private Workbook wb;
    private Workbook.Sheet sheet;
    private int rows, cols;
    private float[] colX, colW, rowY, rowH;
    private boolean[] colHidden, rowHidden; // hidden columns and rows take no space
    private float contentW, contentH;
    private final Map<Long, int[]> mergeOf = new HashMap<>();

    private int selRow, selCol;
    private float scrollX, scrollY;
    private Listener listener;
    // Screen-only bold and colours for the sheet shown; the file itself is never changed by them.
    private ScreenLooks looks;
    private int sheetIdx;

    private final Paint fillP = new Paint();
    private final Paint linesP = new Paint();
    private final Paint blackP = new Paint();
    private final Paint selP = new Paint();
    private final Paint hdrP = new Paint();
    private final Paint hdrTextP = new Paint(Paint.ANTI_ALIAS_FLAG);
    private final Rect tmp = new Rect();

    private final OverScroller scroller;
    private final GestureDetector gestures;

    private final LinkedHashMap<String, StaticLayout> cache =
            new LinkedHashMap<String, StaticLayout>(64, 0.75f, true) {
                @Override
                protected boolean removeEldestEntry(Map.Entry<String, StaticLayout> eldest) {
                    return size() > 500;
                }
            };

    public GridView(Context ctx) {
        super(ctx);
        density = ctx.getResources().getDisplayMetrics().density;
        zoom = density * 0.9f;
        fullHeaderW = 40 * density;
        fullHeaderH = 24 * density;
        headerW = fullHeaderW;
        headerH = fullHeaderH;
        pad = 4 * density;
        fillP.setStyle(Paint.Style.FILL);
        linesP.setColor(GRID_COLOR);
        linesP.setStrokeWidth(Math.max(1f, density * 0.5f));
        blackP.setColor(Color.BLACK);
        blackP.setStrokeWidth(Math.max(1.5f, density));
        selP.setColor(SEL_COLOR);
        selP.setStyle(Paint.Style.STROKE);
        selP.setStrokeWidth(2 * density);
        hdrP.setColor(HEADER_BG);
        hdrTextP.setColor(HEADER_TEXT);
        hdrTextP.setTextSize(12 * density);
        hdrTextP.setTextAlign(Paint.Align.CENTER);
        scroller = new OverScroller(ctx);
        gestures = new GestureDetector(ctx, new GestureDetector.SimpleOnGestureListener() {
            @Override
            public boolean onDown(MotionEvent e) {
                scroller.forceFinished(true);
                return true;
            }

            @Override
            public boolean onSingleTapUp(MotionEvent e) {
                int[] rc = hitTest(e.getX(), e.getY());
                if (rc != null) {
                    setSelection(rc[0], rc[1]);
                    performClick();
                }
                return true;
            }

            @Override
            public boolean onScroll(MotionEvent e1, MotionEvent e2, float dx, float dy) {
                scrollX = clamp(scrollX + (sheetRtl() ? -dx : dx), 0, maxScrollX());
                scrollY = clamp(scrollY + dy, 0, maxScrollY());
                invalidate();
                return true;
            }

            @Override
            public boolean onFling(MotionEvent e1, MotionEvent e2, float vx, float vy) {
                float sx = sheetRtl() ? vx : -vx;
                scroller.fling(Math.round(scrollX), Math.round(scrollY), Math.round(sx), Math.round(-vy),
                        0, Math.round(maxScrollX()), 0, Math.round(maxScrollY()));
                postInvalidateOnAnimation();
                return true;
            }
        });
    }

    public void setListener(Listener l) { listener = l; }

    /** The screen-only looks for the sheet at this index. Call refresh() after changing them. */
    public void setLooks(ScreenLooks l, int sheetIndex) {
        looks = l;
        sheetIdx = sheetIndex;
    }

    public void setSheet(Workbook wb, Workbook.Sheet sh) {
        this.wb = wb;
        this.sheet = sh;
        layout();
        selRow = shownNear(rowHidden, 0, 1);
        selCol = shownNear(colHidden, 0, 1);
        scrollX = 0;
        scrollY = 0;
        cache.clear();
        if (listener != null) listener.onSelectionChanged(selRow, selCol);
        invalidate();
    }

    /** Call after the sheet data changed. */
    public void refresh() {
        cache.clear();
        layout();
        invalidate();
    }

    /** True while the row and column headings show. */
    public boolean headingsShown() { return headingsShown; }

    /** Shows or hides the row and column headings; the cells keep their place in the sheet. */
    public void setHeadingsShown(boolean on) {
        headingsShown = on;
        headerW = on ? fullHeaderW : 0;
        headerH = on ? fullHeaderH : 0;
        refresh();
    }

    public int selRow() { return selRow; }
    public int selCol() { return selCol; }

    /** True once a sheet is set; the grid has rows to draw only then. */
    public boolean hasSheet() { return sheet != null; }

    /** Fit to screen: columns on screen are scaled so the sheet fills the view width. The file is not changed. */
    private boolean fitScreen;

    /** Shades the selected row and column header; the Tools panel can switch it off. */
    public boolean highlightSelection = true;

    public void setFitScreen(boolean on) {
        fitScreen = on;
        layout();
        cache.clear();
        invalidate();
    }

    public boolean isFitScreen() { return fitScreen; }

    // Set once the grid has had a real size (above 0 both ways); the first real size asks for one more layout and draw.
    private boolean firstSizeSeen;

    @Override
    protected void onSizeChanged(int w, int h, int oldw, int oldh) {
        super.onSizeChanged(w, h, oldw, oldh);
        if (!firstSizeSeen && w > 0 && h > 0) {
            firstSizeSeen = true;
            invalidate();
            requestLayout();
        }
        // The fit scale depends on the view width, so it is worked out again when the width is known or changes.
        // Any size change (the keyboard, the bars, the mode switch) also lays the sheet out again and draws it.
        if (sheet != null) {
            layout();
            cache.clear();
            clampScroll();
            invalidate();
        }
    }

    /**
     * Lays the sheet out again and draws it. The screen calls this after every mode change, after a sheet is shown or
     * loaded, and when the screen is shown with a file, so the grid never stays on an old picture or stays blank.
     */
    public void redraw() {
        if (sheet != null) {
            layout();
            clampScroll();
        }
        invalidate();
    }

    private void clampScroll() {
        scrollX = clamp(scrollX, 0, maxScrollX());
        scrollY = clamp(scrollY, 0, maxScrollY());
    }

    /** Rows drawn at the current scroll and size (for the diagnostic line). 0 when no sheet is set. */
    public int shownRows() {
        if (sheet == null || rowY == null) return 0;
        int r0 = rowAt(Math.max(0, scrollY));
        int r1 = r0;
        while (r1 < rows - 1 && rowY[r1] < scrollY + viewH()) r1++;
        return r1 - r0 + 1;
    }

    /** Columns drawn at the current scroll and size (for the diagnostic line). 0 when no sheet is set. */
    public int shownCols() {
        if (sheet == null || colX == null) return 0;
        int c0 = colAt(Math.max(0, scrollX));
        int c1 = c0;
        while (c1 < cols - 1 && colX[c1] < scrollX + viewW()) c1++;
        return c1 - c0 + 1;
    }

    public void setSelection(int r, int c) {
        selRow = shownNear(rowHidden, clamp(r, 0, rows - 1), r >= selRow ? 1 : -1);
        selCol = shownNear(colHidden, clamp(c, 0, cols - 1), c >= selCol ? 1 : -1);
        ensureVisible();
        if (listener != null) listener.onSelectionChanged(selRow, selCol);
        invalidate();
    }

    private boolean sheetRtl() { return sheet != null && sheet.rtl; }

    // The size the sheet was last laid out for; a different size lays it out again before it is drawn.
    private int laidW = -1, laidH = -1;

    private void layout() {
        if (sheet == null) return;
        laidW = getWidth();
        laidH = getHeight();
        int maxR = sheet.maxRow, maxC = sheet.maxCol;
        mergeOf.clear();
        for (int[] m : sheet.merges) {
            maxR = Math.max(maxR, m[2]);
            maxC = Math.max(maxC, m[3]);
            if ((long) (m[2] - m[0] + 1) * (m[3] - m[1] + 1) > 20000) continue;
            for (int r = m[0]; r <= m[2]; r++)
                for (int c = m[1]; c <= m[3]; c++) mergeOf.put(Workbook.key(r, c), m);
        }
        rows = Math.max(maxR + 1, 100);
        cols = Math.max(maxC + 1, 26);
        colX = new float[cols + 1];
        colW = new float[cols];
        colHidden = new boolean[cols];
        float[] natural = new float[cols];
        float naturalW = 0;
        for (int c = 0; c < cols; c++) {
            Double w = sheet.colWidths.get(c);
            double chars = w != null ? w : sheet.defaultColWidth;
            colHidden[c] = sheet.isColHidden(c);
            natural[c] = colHidden[c] ? 0 : (float) (Workbook.columnPixels(chars) * zoom);
            if (c <= maxC) naturalW += natural[c];
        }
        float scale = fitScreen ? FitView.scale(naturalW, viewW()) : 1f;
        float x = 0;
        for (int c = 0; c < cols; c++) {
            colW[c] = natural[c] * scale;
            colX[c] = x;
            x += colW[c];
        }
        colX[cols] = x;
        contentW = x;
        rowY = new float[rows + 1];
        rowH = new float[rows];
        rowHidden = new boolean[rows];
        float y = 0;
        for (int r = 0; r < rows; r++) {
            Double h = sheet.rowHeights.get(r);
            double pt = h != null ? h : sheet.defaultRowHeight;
            rowHidden[r] = sheet.isRowHidden(r);
            rowH[r] = rowHidden[r] ? 0 : (float) (pt * 4.0 / 3.0 * zoom);
            rowY[r] = y;
            y += rowH[r];
        }
        rowY[rows] = y;
        contentH = y;
    }

    private float viewW() { return getWidth() - headerW; }
    private float viewH() { return getHeight() - headerH; }
    private float maxScrollX() { return Math.max(0, contentW - viewW()); }
    private float maxScrollY() { return Math.max(0, contentH - viewH()); }

    private static float clamp(float v, float lo, float hi) { return Math.max(lo, Math.min(hi, v)); }
    private static int clamp(int v, int lo, int hi) { return Math.max(lo, Math.min(hi, v)); }

    /** Screen left and right of a column span [c1, c2]. */
    private float spanLeft(int c1, int c2) {
        if (sheetRtl()) return getWidth() - headerW + scrollX - colX[c2 + 1];
        return headerW + colX[c1] - scrollX;
    }

    private float spanRight(int c1, int c2) {
        if (sheetRtl()) return getWidth() - headerW + scrollX - colX[c1];
        return headerW + colX[c2 + 1] - scrollX;
    }

    private float rowTop(int r) { return headerH + rowY[r] - scrollY; }
    private float rowBottom(int r) { return headerH + rowY[r + 1] - scrollY; }

    private int colAt(float cx) {
        int lo = 0, hi = cols - 1;
        while (lo < hi) {
            int mid = (lo + hi + 1) >>> 1;
            if (colX[mid] <= cx) lo = mid; else hi = mid - 1;
        }
        return shownNear(colHidden, lo, -1);
    }

    private int rowAt(float cy) {
        int lo = 0, hi = rows - 1;
        while (lo < hi) {
            int mid = (lo + hi + 1) >>> 1;
            if (rowY[mid] <= cy) lo = mid; else hi = mid - 1;
        }
        return shownNear(rowHidden, lo, -1);
    }

    /** The shown index nearest to i, searching in direction step first. i itself when none is shown. */
    private static int shownNear(boolean[] hidden, int i, int step) {
        for (int k = i; k >= 0 && k < hidden.length; k += step) if (!hidden[k]) return k;
        for (int k = i; k >= 0 && k < hidden.length; k -= step) if (!hidden[k]) return k;
        return i;
    }

    /** Cell under a screen point, or null when on a header. */
    private int[] hitTest(float x, float y) {
        if (sheet == null) return null;
        boolean inHeaderCol = sheetRtl() ? x > getWidth() - headerW : x < headerW;
        if (inHeaderCol || y < headerH) return null;
        float cx = sheetRtl() ? getWidth() - headerW + scrollX - x : x - headerW + scrollX;
        float cy = y - headerH + scrollY;
        int r = rowAt(cy), c = colAt(cx);
        int[] m = mergeOf.get(Workbook.key(r, c));
        if (m != null) { r = m[0]; c = m[1]; }
        return new int[]{r, c};
    }

    private void ensureVisible() {
        float cw = viewW(), ch = viewH();
        float left = colX[selCol], right = colX[selCol] + colW[selCol];
        if (left < scrollX) scrollX = left;
        if (right > scrollX + cw) scrollX = right - cw;
        float top = rowY[selRow], bottom = rowY[selRow] + rowH[selRow];
        if (top < scrollY) scrollY = top;
        if (bottom > scrollY + ch) scrollY = bottom - ch;
        scrollX = clamp(scrollX, 0, maxScrollX());
        scrollY = clamp(scrollY, 0, maxScrollY());
    }

    @Override
    public void computeScroll() {
        if (scroller.computeScrollOffset()) {
            scrollX = scroller.getCurrX();
            scrollY = scroller.getCurrY();
            postInvalidateOnAnimation();
        }
    }

    @Override
    public boolean onTouchEvent(MotionEvent e) {
        gestures.onTouchEvent(e);
        return true;
    }

    @Override
    protected void onDraw(Canvas canvas) {
        canvas.drawColor(Color.WHITE);
        // A layout made while the grid had no size (or another size) is replaced before anything is drawn.
        if (GridSize.needsLayout(laidW, laidH, getWidth(), getHeight(), sheet != null)) {
            layout();
            clampScroll();
        }
        if (sheet == null || colX == null) return;
        int w = getWidth(), h = getHeight();
        boolean rtl = sheetRtl();
        float cw = viewW(), ch = viewH();

        // Visible ranges in content coordinates.
        int r0 = rowAt(Math.max(0, scrollY));
        int r1 = r0;
        while (r1 < rows - 1 && rowY[r1] < scrollY + ch) r1++;
        int c0 = colAt(Math.max(0, scrollX));
        int c1 = c0;
        while (c1 < cols - 1 && colX[c1] < scrollX + cw) c1++;

        Rect content = rtl ? new Rect(0, (int) headerH, (int) (w - headerW), h) : new Rect((int) headerW, (int) headerH, w, h);
        canvas.save();
        canvas.clipRect(content);

        // Backgrounds and grid lines.
        for (int r = r0; r <= r1; r++) {
            for (int c = c0; c <= c1; c++) {
                if (rowHidden[r] || colHidden[c]) continue;
                if (mergeOf.containsKey(Workbook.key(r, c)) && !isAnchor(r, c)) continue;
                int[] m = mergeOf.get(Workbook.key(r, c));
                int ar = m != null ? m[0] : r, ac = m != null ? m[1] : c;
                int br = m != null ? m[2] : r, bc = m != null ? m[3] : c;
                if (ar != r || ac != c) continue;
                Rect bounds = bounds(ar, ac, br, bc);
                Workbook.Style st = styleAt(ar, ac, sheet.cell(ar, ac));
                if (st.fillColor != 0) {
                    fillP.setColor(st.fillColor);
                    canvas.drawRect(bounds, fillP);
                }
                if (sheet.showGrid) {
                    canvas.drawLine(bounds.left, bounds.bottom - 0.5f, bounds.right, bounds.bottom - 0.5f, linesP);
                    canvas.drawLine(bounds.right - 0.5f, bounds.top, bounds.right - 0.5f, bounds.bottom, linesP);
                }
                if ((st.borders & 1) != 0) canvas.drawLine(bounds.left, bounds.top, bounds.left, bounds.bottom, blackP);
                if ((st.borders & 2) != 0) canvas.drawLine(bounds.right, bounds.top, bounds.right, bounds.bottom, blackP);
                if ((st.borders & 4) != 0) canvas.drawLine(bounds.left, bounds.top, bounds.right, bounds.top, blackP);
                if ((st.borders & 8) != 0) canvas.drawLine(bounds.left, bounds.bottom, bounds.right, bounds.bottom, blackP);
            }
        }

        // Cell text.
        for (int r = r0; r <= r1; r++) {
            for (int c = c0; c <= c1; c++) {
                if (rowHidden[r] || colHidden[c]) continue;
                int[] m = mergeOf.get(Workbook.key(r, c));
                if (m != null && (m[0] != r || m[1] != c)) continue;
                Workbook.Cell cell = sheet.cell(r, c);
                if (cell == null) continue;
                String s = wb.displayText(cell);
                if (s.isEmpty()) continue;
                int br = m != null ? m[2] : r, bc = m != null ? m[3] : c;
                Rect b = bounds(r, c, br, bc);
                drawText(canvas, cell, s, b);
            }
        }

        // Selection.
        int[] sm = mergeOf.get(Workbook.key(selRow, selCol));
        int sr2 = sm != null ? sm[2] : selRow, sc2 = sm != null ? sm[3] : selCol;
        Rect sb = bounds(selRow, selCol, sr2, sc2);
        canvas.drawRect(sb.left + 1, sb.top + 1, sb.right - 1, sb.bottom - 1, selP);
        canvas.restore();

        // Headers on top.
        float hx = rtl ? w - headerW : 0;
        canvas.drawRect(hx, headerH, hx + headerW, h, hdrP);
        canvas.drawRect(headerW * (rtl ? 0 : 1) + (rtl ? 0 : 0), 0, w, headerH, hdrP);
        if (rtl) {
            canvas.drawRect(0, 0, w, headerH, hdrP);
        } else {
            canvas.drawRect(0, 0, w, headerH, hdrP);
        }
        // Column labels and their highlight stay inside the top band, so they never paint over the row header or corner.
        canvas.save();
        canvas.clipRect(rtl ? 0 : headerW, 0, rtl ? w - headerW : w, headerH);
        for (int c = c0; c <= c1; c++) {
            if (colHidden[c]) continue;
            Rect b = bounds(0, c, 0, c);
            float left = b.left;
            float right = b.right;
            float cxm = (left + right) / 2f;
            canvas.drawText(colName(c), cxm, headerH - 6 * density, hdrTextP);
            canvas.drawLine(left, 0, left, headerH, linesP);
        }
        if (highlightSelection) {
            Rect hb = bounds(0, selCol, 0, selCol);
            fillP.setColor(0x331A73E8);
            canvas.drawRect(hb.left, 0, hb.right, headerH, fillP);
        }
        canvas.restore();

        // Row labels and the selected row highlight stay inside the side band, below the top band.
        canvas.save();
        canvas.clipRect(rtl ? w - headerW : 0, headerH, rtl ? w : headerW, h);
        for (int r = r0; r <= r1; r++) {
            if (rowHidden[r]) continue;
            float top = rowTop(r), bot = rowBottom(r);
            float left = rtl ? w - headerW : 0;
            canvas.drawLine(left, bot - 0.5f, left + headerW, bot - 0.5f, linesP);
            hdrTextP.setTextAlign(Paint.Align.CENTER);
            float ty = (top + bot) / 2f - (hdrTextP.descent() + hdrTextP.ascent()) / 2f;
            canvas.drawText(CellFormat.headerNumber(r + 1), left + headerW / 2f, ty, hdrTextP);
        }
        float rowLeft = rtl ? w - headerW : 0;
        if (highlightSelection) canvas.drawRect(rowLeft, rowTop(selRow), rowLeft + headerW, rowBottom(selRow), fillP);
        canvas.restore();
        selP.setStrokeWidth(2 * density);
        // Corner.
        float cornerX = rtl ? w - headerW : 0;
        canvas.drawRect(cornerX, 0, cornerX + headerW, headerH, hdrP);
    }

    private boolean isAnchor(int r, int c) {
        int[] m = mergeOf.get(Workbook.key(r, c));
        return m != null && m[0] == r && m[1] == c;
    }

    private Rect bounds(int r1, int c1, int r2, int c2) {
        float l = spanLeft(c1, c2), rr = spanRight(c1, c2);
        float t = rowTop(r1), b = rowBottom(r2);
        return new Rect(Math.round(l), Math.round(t), Math.round(rr), Math.round(b));
    }

    private static String colName(int c) { return Workbook.colName(c); }

    private void drawText(Canvas canvas, Workbook.Cell cell, String s, Rect b) {
        Workbook.Style st = styleAt(cell.row, cell.col, cell);
        boolean numeric = cell.type == Workbook.T_NUM || cell.type == Workbook.T_BOOL;
        boolean textRtl = !numeric && isRtlText(s);
        if (cell.type == Workbook.T_NUM) textRtl = false;
        float avail = b.width() - 2 * pad;
        if (avail < 1) return;
        TextPaint tp = textPaint(st);
        // A number that does not fit shows number signs, never a clipped part of it, as Excel does.
        if (cell.type == Workbook.T_NUM) s = CellFormat.fitOrHashes(s, t -> tp.measureText(t), avail);
        if (!st.wrap && "distributed".equals(st.halign)) {
            drawDistributed(canvas, tp, s, b, textRtl, avail, st.valign);
            return;
        }
        // Fill: the content is repeated across the cell width before it is laid out.
        if ("fill".equals(st.halign)) s = CellFormat.fillText(s, t -> tp.measureText(t), avail);
        // The colour and weight are part of the key too: a look change must never reuse a layout drawn in another colour.
        String key = CellFormat.layoutKey(cell.row, cell.col, s, b.width(), st.wrap) + "|" + st.fontColor + "|" + st.bold + "|" + st.fontSize;
        int side = CellFormat.alignSideFor(st.halign, sheetRtl(), cell.type, textRtl);
        StaticLayout lay = cache.get(key);
        if (lay == null || lay.getWidth() < 1) {
            lay = buildLayout(s, st, numeric, textRtl, side, avail);
            cache.put(key, lay);
        }
        if (st.wrap && ("justify".equals(st.halign) || "distributed".equals(st.halign)) && !numeric) {
            drawJustified(canvas, tp, s, lay, b, textRtl, avail, st.valign, "distributed".equals(st.halign));
            return;
        }
        float textH = lay.getHeight();
        float x;
        // Horizontal placement on the screen.
        float lw = lay.getWidth();
        if (side == 0) x = b.left + pad;
        else if (side == 2) x = b.right - pad - lw;
        else x = b.left + pad + (avail - lw) / 2f;
        if (lw <= avail && side == 2) x = b.right - pad - lw;
        float y;
        if (st.valign.equals("center")) y = b.top + (b.height() - textH) / 2f;
        else if (st.valign.equals("top")) y = b.top + 2 * density;
        else y = b.bottom - textH - 2 * density;
        canvas.save();
        canvas.clipRect(b);
        canvas.translate(x, y);
        lay.draw(canvas);
        canvas.restore();
    }

    /** The style as shown on screen: the file's style with the screen-only looks of this cell applied. */
    private Workbook.Style styleAt(int r, int c, Workbook.Cell cell) {
        Workbook.Style st = wb.styleAt(sheet, r, c);
        return looks == null ? st : ScreenLooks.apply(st, looks.get(sheetIdx, r, c));
    }

    private TextPaint textPaint(Workbook.Style st) {
        TextPaint tp = new TextPaint(Paint.ANTI_ALIAS_FLAG);
        tp.setColor(st.fontColor);
        tp.setTextSize(st.fontSize * 4f / 3f * zoom);
        int style = (st.bold ? Typeface.BOLD : 0) | (st.italic ? Typeface.ITALIC : 0);
        tp.setTypeface(Typeface.create(Typeface.DEFAULT, style));
        tp.setUnderlineText(st.underline);
        tp.setStrikeThruText(st.strike);
        return tp;
    }

    /** Distributed: words, or characters, spread evenly across the cell on one line. */
    private void drawDistributed(Canvas canvas, TextPaint tp, String s, Rect b, boolean rtlText, float avail, String valign) {
        List<String> units = CellFormat.distributedUnits(s);
        if (units.isEmpty()) return;
        double[] w = new double[units.size()];
        for (int i = 0; i < w.length; i++) w[i] = tp.measureText(units.get(i));
        double[] starts = CellFormat.distributedStarts(w, avail);
        Paint.FontMetrics fm = tp.getFontMetrics();
        float textH = fm.bottom - fm.top;
        float top;
        if ("center".equals(valign)) top = b.top + (b.height() - textH) / 2f;
        else if ("top".equals(valign)) top = b.top + 2 * density;
        else top = b.bottom - textH - 2 * density;
        float baseline = top - fm.top;
        canvas.save();
        canvas.clipRect(b);
        for (int i = 0; i < w.length; i++) {
            float x = rtlText ? (float) (b.right - pad - starts[i] - w[i]) : (float) (b.left + pad + starts[i]);
            canvas.drawText(units.get(i), x, baseline, tp);
        }
        canvas.restore();
    }

    /**
     * Justified wrapped text: each line but the last spreads its words across the full cell width.
     * The last line and a line that ends a paragraph stay at the start edge, as Excel draws them.
     * The line breaks come from the layout, so the wrapping is the same as for other wrapped text.
     */
    private void drawJustified(Canvas canvas, TextPaint tp, String s, StaticLayout lay, Rect b,
                               boolean rtlText, float avail, String valign, boolean distributed) {
        float textH = lay.getHeight();
        float top;
        if ("center".equals(valign)) top = b.top + (b.height() - textH) / 2f;
        else if ("top".equals(valign)) top = b.top + 2 * density;
        else top = b.bottom - textH - 2 * density;
        float edge = rtlText ? b.right - pad : b.left + pad;
        int last = lay.getLineCount() - 1;
        canvas.save();
        canvas.clipRect(b);
        for (int i = 0; i <= last; i++) {
            String line = s.substring(lay.getLineStart(i), lay.getLineEnd(i));
            float baseline = top + lay.getLineBaseline(i);
            boolean paraEnd = line.endsWith("\n");
            List<CellFormat.Piece> pieces = CellFormat.wrappedLinePieces(line, i == last, paraEnd, distributed,
                    avail, t -> tp.measureText(t));
            for (CellFormat.Piece p : pieces) {
                float w = tp.measureText(p.text);
                float x = rtlText ? (float) (edge - p.start - w) : (float) (edge + p.start);
                canvas.drawText(p.text, x, baseline, tp);
            }
        }
        canvas.restore();
    }

    /** side: 0 = left, 1 = center, 2 = right, on screen. */
    private StaticLayout buildLayout(String s, Workbook.Style st, boolean numeric, boolean rtlText, int side, float avail) {
        TextPaint tp = textPaint(st);
        boolean para = numeric ? false : rtlText;
        Layout.Alignment align = Layout.Alignment.ALIGN_NORMAL;
        boolean paraRtl = para;
        if (side == 2) align = paraRtl ? Layout.Alignment.ALIGN_NORMAL : Layout.Alignment.ALIGN_OPPOSITE;
        else if (side == 0) align = paraRtl ? Layout.Alignment.ALIGN_OPPOSITE : Layout.Alignment.ALIGN_NORMAL;
        else align = Layout.Alignment.ALIGN_CENTER;
        if (st.halign.equals("justify") || st.halign.equals("distributed")) align = Layout.Alignment.ALIGN_NORMAL;
        android.text.TextDirectionHeuristic dir = para ? TextDirectionHeuristics.RTL : TextDirectionHeuristics.LTR;
        if (st.wrap) {
            // Excel never splits a word with a hyphen. The platform default can, so the break strategy is
            // simple and hyphenation is off. These are Android layout settings with no host stand-in, so the
            // line breaks need a check on a phone: a long English word in a wrapped cell must move whole to the next line.
            return StaticLayout.Builder.obtain(s, 0, s.length(), tp, Math.max(1, (int) avail))
                    .setAlignment(align)
                    .setTextDirection(dir)
                    .setIncludePad(false)
                    .setBreakStrategy(Layout.BREAK_STRATEGY_SIMPLE)
                    .setHyphenationFrequency(Layout.HYPHENATION_FREQUENCY_NONE)
                    .build();
        }
        String one = s.replace('\n', ' ').replace('\r', ' ');
        // Natural width first, then a layout exactly that wide so alignment can be applied.
        StaticLayout probe = StaticLayout.Builder.obtain(one, 0, one.length(), tp, 1 << 20)
                .setAlignment(Layout.Alignment.ALIGN_NORMAL)
                .setTextDirection(dir)
                .setIncludePad(false)
                .build();
        float natural = 0;
        for (int i = 0; i < probe.getLineCount(); i++) natural = Math.max(natural, probe.getLineWidth(i));
        int width = (int) Math.ceil(Math.max(1, natural)) + 1;
        return StaticLayout.Builder.obtain(one, 0, one.length(), tp, width)
                .setAlignment(Layout.Alignment.ALIGN_NORMAL)
                .setTextDirection(dir)
                .setIncludePad(false)
                .setEllipsize(null)
                .build();
    }

    static boolean isRtlText(String s) {
        for (int i = 0; i < s.length(); i++) {
            byte d = Character.getDirectionality(s.charAt(i));
            if (d == Character.DIRECTIONALITY_RIGHT_TO_LEFT || d == Character.DIRECTIONALITY_RIGHT_TO_LEFT_ARABIC) return true;
            if (d == Character.DIRECTIONALITY_LEFT_TO_RIGHT) return false;
        }
        return false;
    }
}
