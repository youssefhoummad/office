package com.hyv.excelviewer;

import android.content.Context;
import android.graphics.Canvas;
import android.graphics.Color;
import android.graphics.DashPathEffect;
import android.graphics.Paint;
import android.graphics.Path;
import android.os.SystemClock;
import android.text.Layout;
import android.text.Spanned;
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
    /** The word a long press took first: a drag after it extends word by word, as Word does. */
    private int wordFrom;
    private int wordTo;
    /** The last tap, for the double tap that selects a word. */
    private long lastTapMs;
    private int lastTapOffset = -1;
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
            wordFrom = WordText.wordStart(s, downOffset);
            wordTo = WordText.wordEnd(s, downOffset);
            caret.select(wordFrom, wordTo, s.length());
            takeCaret();
            lockParent(true);
            performHapticFeedback(HapticFeedbackConstants.LONG_PRESS);
        }
    };

    private static final int SELECT_COLOUR = Color.argb(110, 51, 140, 255);

    private static final int CARET_COLOUR = Color.rgb(20, 90, 200);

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

    /** Selects the range again after the view was re-drawn for an edit that kept the text. No dropdown opens. */
    public void selectRange(int from, int to) {
        int n = textLength();
        caret.select(WordText.clamp(from, n), WordText.clamp(to, n), n);
        whole = false;
        if (caret.hasSelection()) takeCaret();
        else invalidate();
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

    /**
     * The line the caret sits on, in this view's own coordinates: {top, bottom}. A long paragraph puts its caret far
     * from the paragraph's own top and bottom, so this, not the paragraph's box, is what has to stay on screen.
     */
    public int[] caretLine() {
        Layout l = getLayout();
        // No caret and no selection means nothing here is being edited, so there is no caret line to align: the caller
        // falls back to the paragraph's own box, which is what it did before this existed.
        if (l == null || (!caret.hasCaret() && !caret.hasSelection())) return null;
        int at = caret.hasSelection() ? caret.selectionTo() : caret.caret();
        int line = l.getLineForOffset(WordText.clamp(at, textLength()));
        return new int[]{Math.round(getTotalPaddingTop() + l.getLineTop(line)),
                Math.round(getTotalPaddingTop() + l.getLineBottom(line))};
    }

    /** Puts the caret at an offset in this text, for the harness: the same state a tap in the paragraph leaves. */
    public void placeCaret(int offset) {
        caret.tap(WordText.clamp(offset, textLength()), textLength());
        invalidate();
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

    /** The handle the point touches, 0 for the start, 1 for the end, or -1. Only a selection has handles. The
     *  touch zone is much wider than the drawn dot, so a finger finds the handle without aiming. */
    private int handleAt(int x, int y) {
        if (whole || !caret.hasSelection() || getLayout() == null) return -1;
        float reach = 30 * density;
        float r = 6 * density;
        float[] a = pointAt(caret.selectionFrom());
        float[] b = pointAt(caret.selectionTo());
        if (Math.hypot(x - a[0], y - (a[1] + r)) <= reach) return 0;
        if (Math.hypot(x - b[0], y - (b[1] + r)) <= reach) return 1;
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
                    // The drag after a long press extends word by word from the first word, as Word does.
                    String s = getText().toString();
                    int o = WordText.clamp(offsetAt(x, y), s.length());
                    int ws = WordText.wordStart(s, o);
                    int we = WordText.wordEnd(s, o);
                    if (ws == we) {
                        // A space or a gap: keep the selection until the finger reaches a word.
                    } else if (o >= wordTo) {
                        caret.select(wordFrom, we, s.length());
                        invalidate();
                    } else if (o < wordFrom) {
                        caret.select(ws, wordTo, s.length());
                        invalidate();
                    } else {
                        caret.select(wordFrom, wordTo, s.length());
                        invalidate();
                    }
                }
                return true;
            }
            case MotionEvent.ACTION_UP: {
                removeCallbacks(longPress);
                if (drag == DRAG_NONE && !moved && !longFired) {
                    whole = false;
                    long now = SystemClock.uptimeMillis();
                    boolean twice = now - lastTapMs < ViewConfiguration.getDoubleTapTimeout()
                            && lastTapOffset >= 0 && Math.abs(downOffset - lastTapOffset) <= 2;
                    if (twice) {
                        // A double tap selects the word, as in Word and the Android editors.
                        String s = getText().toString();
                        wordFrom = WordText.wordStart(s, downOffset);
                        wordTo = WordText.wordEnd(s, downOffset);
                        lastTapMs = 0;
                        lastTapOffset = -1;
                        if (wordTo > wordFrom) {
                            caret.select(wordFrom, wordTo, s.length());
                            takeCaret();
                            if (onSelected != null) onSelected.run();
                            return true;
                        }
                    } else {
                        lastTapMs = now;
                        lastTapOffset = downOffset;
                    }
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
        drawUnderlines(canvas, l);
        if (l == null || !caret.hasCaret() || whole) return;
        if (caret.hasSelection()) {
            // Two handles at the true ends of the selection. No caret line while text is selected: a line
            // through the word reads as a third handle, as Word's selection shows handles only.
            float r = 6 * density;
            float[] a = pointAt(caret.selectionFrom());
            float[] b = pointAt(caret.selectionTo());
            canvas.drawCircle(a[0], a[1] + r, r, handlePaint);
            canvas.drawCircle(b[0], b[1] + r, r, handlePaint);
            return;
        }
        float[] p = pointAt(caret.caret());
        canvas.drawLine(p[0], p[2], p[0], p[3], caretPaint);
    }

    /** The paint the underlines are drawn with: one line at a time, its dash pattern set per style. */
    private final Paint underlinePaint = new Paint(Paint.ANTI_ALIAS_FLAG);
    private final Path wavePath = new Path();

    /**
     * Draws every run's underline in the style the file gives it, under that run's own glyphs. Android draws one line
     * for any underline and nothing for the rest, so a file that asks for a double, a wave or a dashed line got the same
     * plain line as a single one. Each line of the run is measured from the layout, so a run that wraps is underlined
     * line by line, and right-to-left runs measure the same way: the two ends are simply taken in order.
     */
    private void drawUnderlines(Canvas canvas, Layout l) {
        CharSequence cs = getText();
        if (l == null || !(cs instanceof Spanned)) return;
        Spanned sp = (Spanned) cs;
        WordUnderline[] runs = sp.getSpans(0, sp.length(), WordUnderline.class);
        if (runs == null || runs.length == 0) return;
        float textSize = l.getPaint().getTextSize();
        int save = canvas.save();
        canvas.translate(getTotalPaddingLeft(), getTotalPaddingTop());
        for (WordUnderline run : runs) {
            int from = sp.getSpanStart(run);
            int to = sp.getSpanEnd(run);
            if (from < 0 || to <= from) continue;
            underlinePaint.setColor(run.colour != null ? run.colour : getCurrentTextColor());
            underlinePaint.setStyle(Paint.Style.STROKE);
            underlinePaint.setPathEffect(null);
            float thickness = Math.max(1f, textSize * (WordUnderline.THICK.equals(run.style) ? 0.11f : 0.055f));
            underlinePaint.setStrokeWidth(thickness);
            int first = l.getLineForOffset(from);
            int last = l.getLineForOffset(to - 1);
            for (int line = first; line <= last; line++) {
                int s0 = Math.max(from, l.getLineStart(line));
                int s1 = Math.min(to, l.getLineEnd(line));
                if (s1 <= s0) continue;
                float y = l.getLineBottom(line) - Math.max(1f, l.getLineDescent(line) * 0.35f);
                if (WordUnderline.WORDS.equals(run.style)) {
                    drawWordLines(canvas, l, sp, s0, s1, y, thickness, run.colour != null ? run.colour
                            : getCurrentTextColor());
                } else {
                    drawStyledLine(canvas, l, s0, s1, y, thickness, run.style);
                }
            }
        }
        canvas.restoreToCount(save);
    }

    /** The words of one run on one line: the underline skips the spaces between them, as w:u="words" asks. */
    private void drawWordLines(Canvas canvas, Layout l, Spanned sp, int from, int to, float y, float thickness,
            int colour) {
        String text = sp.subSequence(from, to).toString();
        int i = 0;
        while (i < text.length()) {
            while (i < text.length() && Character.isWhitespace(text.charAt(i))) i++;
            int start = i;
            while (i < text.length() && !Character.isWhitespace(text.charAt(i))) i++;
            if (i > start) drawStyledLine(canvas, l, from + start, from + i, y, thickness, WordUnderline.SINGLE);
        }
    }

    /** One stretch of one line, drawn in the run's style. */
    private void drawStyledLine(Canvas canvas, Layout l, int from, int to, float y, float thickness, String style) {
        float a = l.getPrimaryHorizontal(from);
        float b = l.getPrimaryHorizontal(to);
        float left = Math.min(a, b);
        float right = Math.max(a, b);
        if (right - left < 0.5f) return;
        if (WordUnderline.DOUBLE.equals(style)) {
            canvas.drawLine(left, y, right, y, underlinePaint);
            canvas.drawLine(left, y + thickness * 2.2f, right, y + thickness * 2.2f, underlinePaint);
            return;
        }
        if (WordUnderline.DOTTED.equals(style)) {
            underlinePaint.setPathEffect(new DashPathEffect(new float[] {thickness, thickness * 1.6f}, 0));
        } else if (WordUnderline.DASH.equals(style)) {
            underlinePaint.setPathEffect(new DashPathEffect(new float[] {thickness * 4f, thickness * 3f}, 0));
        } else if (WordUnderline.DOT_DASH.equals(style)) {
            underlinePaint.setPathEffect(new DashPathEffect(
                    new float[] {thickness * 4f, thickness * 2.5f, thickness, thickness * 2.5f}, 0));
        } else if (WordUnderline.DOT_DOT_DASH.equals(style)) {
            underlinePaint.setPathEffect(new DashPathEffect(new float[] {thickness * 4f, thickness * 2.5f, thickness,
                    thickness * 2.5f, thickness, thickness * 2.5f}, 0));
        } else if (WordUnderline.DASH_LONG.equals(style)) {
            underlinePaint.setPathEffect(new DashPathEffect(new float[] {thickness * 8f, thickness * 3f}, 0));
        }
        if (WordUnderline.WAVE.equals(style) || WordUnderline.WAVY_DOUBLE.equals(style)) {
            underlinePaint.setPathEffect(null);
            float amp = Math.max(1f, thickness);
            float step = Math.max(3f, thickness * 3f);
            int lines = WordUnderline.WAVY_DOUBLE.equals(style) ? 2 : 1;
            for (int k = 0; k < lines; k++) {
                float base = y + k * amp * 3f;
                wavePath.reset();
                wavePath.moveTo(left, base);
                boolean up = true;
                for (float x = left; x < right; x += step) {
                    float nx = Math.min(right, x + step);
                    wavePath.quadTo((x + nx) / 2f, base + (up ? -amp : amp), nx, base);
                    up = !up;
                }
                canvas.drawPath(wavePath, underlinePaint);
            }
            return;
        }
        canvas.drawLine(left, y, right, y, underlinePaint);
        underlinePaint.setPathEffect(null);
    }

    /** The box around the selection, in view coordinates: left, top, right, bottom, or null. The Word view puts    /** The box around the selection, in view coordinates: left, top, right, bottom, or null. The Word view puts
     *  its floating bar above this box. */
    public float[] selectionBounds() {
        Layout l = getLayout();
        if (l == null || !caret.hasSelection()) return null;
        int from = caret.selectionFrom();
        int to = caret.selectionTo();
        int lf = l.getLineForOffset(from);
        int lt = l.getLineForOffset(to);
        float left;
        float right;
        if (lf == lt) {
            float xf = l.getPrimaryHorizontal(from);
            float xt = l.getPrimaryHorizontal(to);
            left = Math.min(xf, xt);
            right = Math.max(xf, xt);
        } else {
            left = 0;
            right = getWidth() - getTotalPaddingLeft() - getTotalPaddingRight();
        }
        float padLeft = getTotalPaddingLeft();
        float top = getTotalPaddingTop() + l.getLineTop(lf);
        float bottom = getTotalPaddingTop() + l.getLineBottom(lt);
        return new float[]{padLeft + left, top, padLeft + right, bottom};
    }
}
