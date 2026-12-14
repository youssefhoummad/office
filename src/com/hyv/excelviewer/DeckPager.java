package com.hyv.excelviewer;

import android.content.Context;
import android.graphics.Canvas;
import android.view.GestureDetector;
import android.view.MotionEvent;
import android.view.ScaleGestureDetector;
import android.view.View;
import android.view.ViewGroup;
import android.widget.OverScroller;

/**
 * The deck's scrolling surface. The slides stand one under another at the size they are read at, and a zoom is a scale
 * the canvas carries, not a size anything is laid out at: this is the way the word view zooms its page, and it is why
 * a pinch step costs one transform instead of ten layouts and ten pictures drawn again.
 *
 * The scroll is kept here in screen pixels and the framework's own scroll is pinned at zero, so there is only one
 * scroll in play. The room the floating bar needs is untouched: the column keeps its bottom padding, and the last
 * slide's bottom edge lands above the bar at any zoom.
 */
public final class DeckPager extends ViewGroup {

    /** The fit to the screen's width is 1; a slide is never drawn smaller than that, and never past three times it. */
    static final float MIN_ZOOM = 1f;
    static final float MAX_ZOOM = 3f;

    /** What a gesture asks of the screen: a new zoom, the fit again, and the zoom once the fingers have left. */
    public interface Listener {
        void onZoom(float zoom);

        void onResetZoom();

        /** The pinch ended on this zoom: the slides can redraw their pictures at the size they are now shown at. */
        void onZoomSettled(float zoom);
    }

    private final ScaleGestureDetector pinch;
    private final GestureDetector taps;
    /** What carries the scroll on after the finger leaves: the drag's own speed, slowing to rest at the deck's edge. */
    private final OverScroller fling;
    private Listener listener;
    private float zoom = MIN_ZOOM;
    /** Where the deck is scrolled to, in screen pixels. The framework's own scroll stays at zero. */
    private int scrollX, scrollY;
    /** How many times the slides were laid out and drawn, for the harness. */
    private int layoutPasses, drawPasses;

    public DeckPager(Context ctx) {
        super(ctx);
        setClipToPadding(false);
        fling = new OverScroller(ctx);
        pinch = new ScaleGestureDetector(ctx, new ScaleGestureDetector.SimpleOnScaleGestureListener() {
            @Override
            public boolean onScale(ScaleGestureDetector d) {
                // The factor the detector reports is how much this event changed the span, so it multiplies the zoom
                // we are at now, the same way the sheet does it.
                float factor = d.getScaleFactor();
                if (Float.isNaN(factor) || Float.isInfinite(factor) || factor <= 0) return true;
                float want = ViewerZoom.clamp(zoom * factor, MIN_ZOOM, MAX_ZOOM);
                if (Math.abs(want - zoom) < 0.001f) return true;
                applyZoom(want, d.getFocusX(), d.getFocusY());
                return true;
            }

            @Override
            public void onScaleEnd(ScaleGestureDetector d) {
                if (listener != null) listener.onZoomSettled(zoom);
            }
        });
        taps = new GestureDetector(ctx, new GestureDetector.SimpleOnGestureListener() {
            @Override
            public boolean onDown(MotionEvent e) {
                return true;
            }

            @Override
            public boolean onScroll(MotionEvent from, MotionEvent to, float dx, float dy) {
                scrollBy(Math.round(dx), Math.round(dy));
                return true;
            }

            @Override
            public boolean onFling(MotionEvent from, MotionEvent to, float vx, float vy) {
                // A two-finger pinch is not a throw: the finger left over from it must not start one.
                if (pinch.isInProgress()) return true;
                startFling(vx, vy);
                return true;
            }

            @Override
            public boolean onDoubleTap(MotionEvent e) {
                resetToFitAt(e.getY());
                return true;
            }
        });
    }

    public void setZoomListener(Listener listener) {
        this.listener = listener;
    }

    /** The zoom the deck is drawn at, as a multiple of its fit to the width. */
    public float zoom() {
        return zoom;
    }

    /** The zoom someone else set, so a double tap knows what to come back from. */
    void setZoom(float z) {
        if (z > 0) zoom = ViewerZoom.clamp(z, MIN_ZOOM, MAX_ZOOM);
        invalidate();
    }

    @Override
    protected void onMeasure(int widthSpec, int heightSpec) {
        int w = MeasureSpec.getSize(widthSpec);
        int h = MeasureSpec.getSize(heightSpec);
        setMeasuredDimension(w, h);
        if (getChildCount() == 0) return;
        // The column is measured at the size it is read at, whatever the zoom is: the zoom is drawn, not laid out.
        View child = getChildAt(0);
        child.measure(MeasureSpec.makeMeasureSpec(0, MeasureSpec.UNSPECIFIED),
                MeasureSpec.makeMeasureSpec(0, MeasureSpec.UNSPECIFIED));
    }

    @Override
    protected void onLayout(boolean changed, int left, int top, int right, int bottom) {
        if (getChildCount() == 0) return;
        View child = getChildAt(0);
        child.layout(0, 0, child.getMeasuredWidth(), child.getMeasuredHeight());
        layoutPasses++;
        scrollTo(scrollX, scrollY);
    }

    @Override
    protected void dispatchDraw(Canvas canvas) {
        drawPasses++;
        if (getChildCount() == 0) return;
        float centre = Math.max(0f, (getWidth() - contentWidth()) / 2f);
        int save = canvas.save();
        // One translation and one scale for the whole deck. The framework's own scroll is kept at zero, so this is
        // the only thing moving the slides and the numbers below are the whole story.
        canvas.translate(centre - scrollX, -scrollY);
        canvas.scale(zoom, zoom);
        super.dispatchDraw(canvas);
        canvas.restoreToCount(save);
    }

    /** The deck as it is drawn now, in screen pixels: the column's own size through the zoom. */
    private int contentWidth() {
        return getChildCount() == 0 ? 0 : Math.round(getChildAt(0).getMeasuredWidth() * zoom);
    }

    private int contentHeight() {
        return getChildCount() == 0 ? 0 : Math.round(getChildAt(0).getMeasuredHeight() * zoom);
    }

    @Override
    public void scrollTo(int x, int y) {
        scrollX = ViewerZoom.clampScroll(x, contentWidth(), getWidth());
        scrollY = ViewerZoom.clampScroll(y, contentHeight(), getHeight());
        // The framework's scroll would move the children a second time, inside the scaled canvas: it stays at zero.
        super.scrollTo(0, 0);
        invalidate();
    }

    @Override
    public void scrollBy(int dx, int dy) {
        scrollTo(scrollX + dx, scrollY + dy);
    }

    /** Where the deck is scrolled to, in screen pixels, for the screens that follow the slide being shown. */
    int contentScrollX() {
        return scrollX;
    }

    int contentScrollY() {
        return scrollY;
    }

    /** Down to the end of the last slide. */
    public void scrollToEnd() {
        scrollTo(scrollX, contentHeight() - getHeight());
    }

    /** The same as scrolling there at once: the deck has no animation of its own to spend on it. */
    public void smoothScrollTo(int x, int y) {
        scrollTo(x, y);
    }

    /** The zoom a pinch would apply, for the harness: the same path, without the finger. */
    void zoomToForTest(float z, float focusX, float focusY) {
        applyZoom(ViewerZoom.clamp(z, MIN_ZOOM, MAX_ZOOM), focusX, focusY);
    }

    /** The sizes and the cost, for the harness. */
    String rangeForTest() {
        return scrollX + "/" + Math.max(0, contentWidth() - getWidth())
                + " x, " + scrollY + "/" + Math.max(0, contentHeight() - getHeight()) + " y"
                + ", zoom " + zoom;
    }

    String costForTest() {
        return "layoutPasses " + layoutPasses + " | drawPasses " + drawPasses;
    }

    /** The column's own height, before the zoom: what the slides were laid out at. */
    int columnHeightForTest() {
        return getChildCount() == 0 ? 0 : getChildAt(0).getMeasuredHeight();
    }

    int contentHeightForTest() {
        return contentHeight();
    }

    /**
     * The scroll the throw leaves behind: the same distance the drag moved, at the speed the finger was moving, easing
     * to rest. It stops at the deck's own edges, so a throw never shows past the first or the last slide.
     */
    private void startFling(float vx, float vy) {
        int maxX = Math.max(0, contentWidth() - getWidth());
        int maxY = Math.max(0, contentHeight() - getHeight());
        if (maxX == 0 && maxY == 0) return;
        fling.fling(scrollX, scrollY, -Math.round(vx), -Math.round(vy), 0, maxX, 0, maxY);
        postInvalidateOnAnimation();
    }

    /** The throw, for the harness: the same path a lifted finger takes, without the finger. */
    void flingForTest(float vx, float vy) {
        startFling(vx, vy);
    }

    /** True while a throw is still carrying the deck. */
    boolean flingingForTest() {
        return !fling.isFinished();
    }

    @Override
    public void computeScroll() {
        if (fling.computeScrollOffset()) {
            scrollTo(fling.getCurrX(), fling.getCurrY());
            postInvalidateOnAnimation();
        }
    }

    @Override
    public boolean onTouchEvent(MotionEvent event) {
        if (event.getActionMasked() == MotionEvent.ACTION_DOWN && !fling.isFinished()) {
            // A finger put down again takes the deck back at once, wherever the throw had got to.
            fling.forceFinished(true);
        }
        pinch.onTouchEvent(event);
        taps.onTouchEvent(event);
        if (event.getActionMasked() == MotionEvent.ACTION_POINTER_DOWN && getParent() != null) {
            // Two fingers are a zoom, not a scroll of whatever holds this view.
            getParent().requestDisallowInterceptTouchEvent(true);
        }
        return true;
    }

    @Override
    public boolean performClick() {
        return super.performClick();
    }

    /**
     * Draws the deck at a new zoom and keeps the point under the fingers where it was. The content grows by the same
     * ratio, so the scroll grows by it too, measured from the focus.
     */
    private void applyZoom(float target, float focusX, float focusY) {
        float ratio = target / zoom;
        if (!(ratio > 0) || ratio == 1f) return;
        zoom = target;
        if (listener != null) listener.onZoom(target);
        // One canvas scale and one scroll: no measure, no layout, no picture drawn again until the fingers leave.
        scrollTo(Math.round(ViewerZoom.scrollFor(scrollX, focusX, ratio)),
                Math.round(ViewerZoom.scrollFor(scrollY, focusY, ratio)));
    }

    /** Back to the fit, with the slide under the finger left at the top of the screen instead of jumping to the first. */
    private void resetToFitAt(float y) {
        if (zoom == MIN_ZOOM) return;
        int contentY = Math.round((scrollY + y) / zoom);
        int keep = 0;
        if (getChildCount() > 0 && getChildAt(0) instanceof ViewGroup) {
            ViewGroup column = (ViewGroup) getChildAt(0);
            for (int i = 0; i < column.getChildCount(); i++) {
                View slide = column.getChildAt(i);
                if (contentY >= slide.getTop() && contentY < slide.getBottom()) {
                    keep = i;
                    break;
                }
            }
        }
        zoom = MIN_ZOOM;
        if (listener != null) listener.onResetZoom();
        int top = 0;
        if (getChildCount() > 0 && getChildAt(0) instanceof ViewGroup) {
            ViewGroup column = (ViewGroup) getChildAt(0);
            if (keep < column.getChildCount()) top = column.getChildAt(keep).getTop();
        }
        scrollTo(0, top);
        if (listener != null) listener.onZoomSettled(zoom);
    }
}
