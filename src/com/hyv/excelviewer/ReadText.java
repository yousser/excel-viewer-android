package com.hyv.excelviewer;

import android.content.Context;
import android.graphics.Canvas;
import android.graphics.Color;
import android.graphics.Paint;
import android.graphics.Path;
import android.text.Layout;
import android.view.HapticFeedbackConstants;
import android.view.MotionEvent;
import android.view.ViewConfiguration;
import android.view.ViewParent;
import android.widget.TextView;

/**
 * A paragraph or cell of the Word preview that takes touches for the caret and the selection. A tap places the
 * caret at the spot, a long press selects the word, and a drag moves the end of the selection or one of its handles.
 * A tap never opens a dialog or a menu; the edit buttons of the Word bar act on the place last taken.
 * Nothing is written: the text is only shown.
 */
public final class ReadText extends TextView {
    /** Told when this text takes the caret, so the one shown before can drop its caret. */
    public interface Claim {
        void claim(ReadText who);
    }

    private static final int DRAG_NONE = 0;
    private static final int DRAG_HANDLE_START = 1;
    private static final int DRAG_HANDLE_END = 2;
    private static final int DRAG_WORD = 3;

    private static final int SELECT_COLOUR = Color.argb(110, 51, 140, 255);
    private static final int CARET_COLOUR = Color.rgb(20, 90, 200);

    private final WordCaret caret = new WordCaret();
    private final Paint selectPaint = new Paint();
    private final Paint caretPaint = new Paint();
    private final Paint handlePaint = new Paint(Paint.ANTI_ALIAS_FLAG);
    private final Path selectPath = new Path();
    private final float density;
    private final int slop;
    private final int longPressMs;
    private final Claim claim;
    private Runnable onTake;
    private Runnable onSelected;

    private int downX;
    private int downY;
    private int downOffset;
    private int drag = DRAG_NONE;
    private boolean moved;
    private boolean longFired;
    /** True after Select all: the whole text is shown as selected, with no caret and no handles. */
    private boolean whole;

    private final Runnable longPress = new Runnable() {
        @Override
        public void run() {
            if (moved) return;
            longFired = true;
            drag = DRAG_WORD;
            whole = false;
            String s = getText().toString();
            caret.select(WordText.wordStart(s, downOffset), WordText.wordEnd(s, downOffset), s.length());
            takeCaret();
            lockParent(true);
            performHapticFeedback(HapticFeedbackConstants.LONG_PRESS);
        }
    };

    public ReadText(Context context, Claim claim) {
        super(context);
        this.claim = claim;
        this.density = getResources().getDisplayMetrics().density;
        this.slop = ViewConfiguration.get(context).getScaledTouchSlop();
        this.longPressMs = ViewConfiguration.getLongPressTimeout();
        selectPaint.setColor(SELECT_COLOUR);
        caretPaint.setColor(CARET_COLOUR);
        caretPaint.setStrokeWidth(2 * density);
        handlePaint.setColor(CARET_COLOUR);
        setLongClickable(false);
    }

    /** Runs when this text takes the caret or a selection, so the Word bar knows which paragraph or cell is chosen. */
    public void setOnTake(Runnable r) {
        onTake = r;
    }

    /** Runs after a long press or a drag of the selection has ended with some text selected: the Word view opens its dropdown. */
    public void setOnSelected(Runnable r) {
        onSelected = r;
    }

    /** Drops the caret and selection shown here. */
    public void clearCaret() {
        caret.clear();
        whole = false;
        invalidate();
    }

    /** Selects the whole text, for Select all. Only the selection is shown: no caret and no handles. */
    public void selectWhole() {
        int n = textLength();
        if (n == 0) {
            clearCaret();
            return;
        }
        caret.select(0, n, n);
        whole = true;
        invalidate();
    }

    /** True when some of this text is selected. */
    public boolean hasSelection() {
        return caret.hasSelection();
    }

    /** The selected text, or an empty text when nothing is selected. */
    public String selectedText() {
        if (!caret.hasSelection() || getText() == null) return "";
        return getText().toString().substring(caret.selectionFrom(), caret.selectionTo());
    }

    /** The selected offsets as {from, to}, or null when nothing is selected. */
    public int[] selectedRange() {
        if (!caret.hasSelection()) return null;
        return new int[] {caret.selectionFrom(), caret.selectionTo()};
    }

    /** The offsets an insert or a paste takes: the selection, else the caret, else the end of the text. Both are equal without a selection. */
    public int[] insertRange() {
        if (caret.hasSelection()) return new int[] {caret.selectionFrom(), caret.selectionTo()};
        int at = caret.hasCaret() ? caret.caret() : textLength();
        return new int[] {at, at};
    }

    private void takeCaret() {
        if (claim != null) claim.claim(this);
        if (onTake != null) onTake.run();
        invalidate();
    }

    private int textLength() {
        return getText() == null ? 0 : getText().length();
    }

    /** The offset of the text under the point, or 0 before the text is laid out. */
    private int offsetAt(int x, int y) {
        Layout l = getLayout();
        if (l == null) return 0;
        int lx = x - getTotalPaddingLeft();
        int ly = Math.max(0, y - getTotalPaddingTop());
        int line = l.getLineForVertical(ly);
        return WordText.clamp(l.getOffsetForHorizontal(line, lx), textLength());
    }

    /** The point at the bottom of the line of an offset, in view coordinates. */
    private float[] pointAt(int offset) {
        Layout l = getLayout();
        int o = WordText.clamp(offset, textLength());
        int line = l.getLineForOffset(o);
        float x = getTotalPaddingLeft() + l.getPrimaryHorizontal(o);
        float y = getTotalPaddingTop() + l.getLineBottom(line);
        return new float[]{x, y, getTotalPaddingTop() + l.getLineTop(line), getTotalPaddingTop() + l.getLineBottom(line)};
    }

    /** The handle the point touches, 0 for the start, 1 for the end, or -1. Only a selection has handles. */
    private int handleAt(int x, int y) {
        if (whole || !caret.hasSelection() || getLayout() == null) return -1;
        float reach = 24 * density;
        float[] a = pointAt(caret.selectionFrom());
        float[] b = pointAt(caret.selectionTo());
        if (Math.hypot(x - a[0], y - a[1] - 6 * density) <= reach) return 0;
        if (Math.hypot(x - b[0], y - b[1] - 6 * density) <= reach) return 1;
        return -1;
    }

    private void lockParent(boolean on) {
        ViewParent p = getParent();
        if (p != null) p.requestDisallowInterceptTouchEvent(on);
    }

    @Override
    public boolean onTouchEvent(MotionEvent e) {
        if (getLayout() == null) return super.onTouchEvent(e);
        int x = (int) e.getX();
        int y = (int) e.getY();
        switch (e.getActionMasked()) {
            case MotionEvent.ACTION_DOWN: {
                downX = x;
                downY = y;
                moved = false;
                longFired = false;
                downOffset = offsetAt(x, y);
                int h = handleAt(x, y);
                if (h >= 0) {
                    drag = h == 0 ? DRAG_HANDLE_START : DRAG_HANDLE_END;
                    lockParent(true);
                } else {
                    drag = DRAG_NONE;
                    postDelayed(longPress, longPressMs);
                }
                return true;
            }
            case MotionEvent.ACTION_MOVE: {
                if (!moved && (Math.abs(x - downX) > slop || Math.abs(y - downY) > slop)) {
                    moved = true;
                    if (drag == DRAG_NONE) removeCallbacks(longPress);
                }
                if (drag == DRAG_HANDLE_START || drag == DRAG_HANDLE_END) {
                    caret.moveHandle(drag == DRAG_HANDLE_START, offsetAt(x, y), textLength());
                    invalidate();
                } else if (drag == DRAG_WORD) {
                    caret.extend(offsetAt(x, y), textLength());
                    invalidate();
                }
                return true;
            }
            case MotionEvent.ACTION_UP: {
                removeCallbacks(longPress);
                if (drag == DRAG_NONE && !moved && !longFired) {
                    whole = false;
                    caret.tap(downOffset, textLength());
                    takeCaret();
                }
                boolean chose = drag != DRAG_NONE;
                finishDrag();
                if (chose && caret.hasSelection() && onSelected != null) onSelected.run();
                return true;
            }
            case MotionEvent.ACTION_CANCEL: {
                removeCallbacks(longPress);
                finishDrag();
                return true;
            }
            default:
                return true;
        }
    }

    private void finishDrag() {
        drag = DRAG_NONE;
        lockParent(false);
    }

    @Override
    protected void onDraw(Canvas canvas) {
        Layout l = getLayout();
        if (l != null && caret.hasSelection()) {
            canvas.save();
            canvas.translate(getTotalPaddingLeft(), getTotalPaddingTop());
            selectPath.reset();
            l.getSelectionPath(caret.selectionFrom(), caret.selectionTo(), selectPath);
            canvas.drawPath(selectPath, selectPaint);
            canvas.restore();
        }
        super.onDraw(canvas);
        if (l == null || !caret.hasCaret() || whole) return;
        float[] p = pointAt(caret.caret());
        canvas.drawLine(p[0], p[2], p[0], p[3], caretPaint);
        if (caret.hasSelection()) {
            float r = 5 * density;
            float[] a = pointAt(caret.selectionFrom());
            float[] b = pointAt(caret.selectionTo());
            canvas.drawCircle(a[0], a[1] + r, r, handlePaint);
            canvas.drawCircle(b[0], b[1] + r, r, handlePaint);
        }
    }
}
