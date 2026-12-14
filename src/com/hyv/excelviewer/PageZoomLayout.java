package com.hyv.excelviewer;

import android.content.Context;
import android.graphics.Canvas;
import android.graphics.Matrix;
import android.view.MotionEvent;
import android.view.VelocityTracker;
import android.view.View;
import android.view.ViewConfiguration;
import android.widget.FrameLayout;
import android.widget.OverScroller;

/**
 * The view a Word page is read in: one child, the page layer, laid out once at the document's own size and drawn under
 * a matrix. The zoom is a canvas transform, never a size given to a view, so no view in the page is measured or laid
 * out again because of a zoom, and the text cannot re-wrap while the page is being scaled.
 *
 * The scroll is a translation of the same matrix: the page is centred while it is smaller than the view, and its edges
 * are clamped when it is larger, so no part of it can be pushed out of reach. Only what is on screen is drawn, because
 * the clip reaches the page column, which skips the pages that are not in it; the drawn surface is one screenful
 * instead of a document tens of thousands of pixels tall, which is more than the GPU will hold.
 */
public class PageZoomLayout extends FrameLayout {
    private final OverScroller scroller;
    private final Matrix inverse = new Matrix();
    private final int slop;
    private final int minFling;
    private final int maxFling;
    /** The scale the page is drawn at, and where its top left corner sits in the view. */
    private float zoom = 1f;
    private float originX, originY;
    /** The page's own size: the size the layer is measured at, and the size the scroll is worked out from. */
    private int docW, docH;
    private float downX, downY, lastX, lastY;
    private boolean panning;
    private boolean multi;
    private VelocityTracker velocity;
    private Runnable panListener;
    private PageCount pageCount;
    private boolean fingerDown;

    /** What the page column drew, and which band of the page is on screen, so only that band is drawn. */
    public interface PageCount {
        int drawnPages();

        void setVisible(float top, float bottom);
    }

    public PageZoomLayout(Context ctx) {
        super(ctx);
        scroller = new OverScroller(ctx);
        ViewConfiguration vc = ViewConfiguration.get(ctx);
        slop = vc.getScaledTouchSlop();
        minFling = vc.getScaledMinimumFlingVelocity();
        maxFling = vc.getScaledMaximumFlingVelocity();
    }

    /** The page column, for the frame reading and the slow-frame fallback. */
    public void setPageCount(PageCount counter) {
        pageCount = counter;
    }

    /** True while a finger is down or a fling is still travelling: the page must not be rebuilt under it. */
    public boolean isGestureActive() {
        return fingerDown || panning || !scroller.isFinished();
    }

    /** Told when the page moves, so the page counter and the reading can follow. */
    public void setOnPanListener(Runnable listener) {
        panListener = listener;
    }

    /** The page's own size. It changes when the file's page does, never because of a zoom. */
    public void setDocumentSize(int w, int h) {
        int nw = Math.max(0, w);
        int nh = Math.max(0, h);
        // While the pages are being rebuilt their height is briefly short, and a scroll clamped against a short
        // document is what threw the reader back to the first page. The document is never allowed to shrink below the
        // place the reader is at, and the place is put back after every resize: one guard for the keyboard, the panel
        // and the edit path alike.
        if (stickyY > 0 && nh < stickyY + getHeight()) nh = stickyY + getHeight();
        if (nw == docW && nh == docH) return;
        docW = nw;
        docH = nh;
        clampOrigin();
        restorePlace();
        requestLayout();
        invalidate();
    }

    /** The offset the reader last settled on. Kept across resizes, and put back after each one. */
    private int stickyY = -1;
    /** True while the place is being put back, so a restore is never mistaken for a move by the reader. */
    private boolean restoring;

    /** Remembers the current place as the one to keep, when it is a place the reader chose. */
    public void rememberPlace() {
        if (!restoring) stickyY = Math.round(-originY);
    }

    /** Puts the remembered place back, if there is one and it still fits the document. */
    private void restorePlace() {
        if (stickyY <= 0 || restoring) return;
        int before = Math.round(-originY);
        restoring = true;
        originY = -stickyY;
        clampOrigin();
        restoring = false;
        if (Math.round(-originY) != before) {
            invalidate();
            notifyPan();
        }
    }

    /** Back to an unmeasured page: the next measure takes the page's own height from its content. */
    public void clearDocumentSize() {
        if (docW == 0 && docH == 0) return;
        docW = 0;
        docH = 0;
        requestLayout();
        invalidate();
    }

    public int getDocumentWidth() {
        return docW;
    }

    public int getDocumentHeight() {
        return docH;
    }

    public float getZoom() {
        return zoom;
    }

    public float getOriginX() {
        return originX;
    }

    public float getOriginY() {
        return originY;
    }

    /**
     * Sets the scale and keeps the page point under the focus where it is: the same arithmetic every mature viewer
     * uses, origin = (origin + focus) * ratio - focus, then the edges are clamped.
     */
    public void setZoomAt(float z, float focusX, float focusY) {
        float nz = WordZoom.clamp(z);
        float oz = zoom;
        float ox = originX;
        float oy = originY;
        if (nz != zoom) {
            float ratio = nz / zoom;
            originX = WordZoom.scaledOrigin(originX, focusX, ratio);
            originY = WordZoom.scaledOrigin(originY, focusY, ratio);
            zoom = nz;
        }
        clampOrigin();
        // Nothing moved: say nothing. A reading that is rewritten when nothing changed asks for a layout, and a layout
        // that asks for a reading is how a page ends up pinned at a hundred per cent.
        if (zoom == oz && originX == ox && originY == oy) return;
        invalidate();
        notifyPan();
    }

    /** Sets the scale about the middle of the view. */
    public void setZoom(float z) {
        setZoomAt(z, getWidth() / 2f, getHeight() / 2f);
    }

    /** Puts the pan back to nothing, so a gesture that ended badly cannot keep the next one from starting. */
    public void resetPan() {
        panning = false;
        multi = false;
        fingerDown = false;
        if (velocity != null) {
            velocity.recycle();
            velocity = null;
        }
        if (!scroller.isFinished()) scroller.forceFinished(true);
    }

    private void clampOrigin() {
        originX = WordZoom.clampOrigin(originX, getWidth(), docW, zoom);
        originY = WordZoom.clampOrigin(originY, getHeight(), docH, zoom);
    }

    private void notifyPan() {
        if (panListener != null) {
            try {
                panListener.run();
            } catch (Throwable ignored) {
                // A reading that cannot be updated does not stop the page moving.
            }
        }
    }

    @Override
    public void scrollTo(int x, int y) {
        float ox = originX;
        float oy = originY;
        if (!scroller.isFinished()) scroller.forceFinished(true);
        originX = -x;
        originY = -y;
        clampOrigin();
        // A scroll that landed is the reader's place; one that was clamped is not.
        if (!restoring && Math.round(-originY) == y) stickyY = y;
        if (originX == ox && originY == oy) return;
        invalidate();
        notifyPan();
    }

    /** How far down the page is scrolled, in the view's pixels: the same number a ScrollView would report. */
    public int pageScrollY() {
        return Math.round(-originY);
    }

    /** The lowest origin Y: the page's bottom against the view's bottom, or the top when the page is shorter. */
    private int minOriginY() {
        float scaled = docH * zoom;
        return scaled <= getHeight() ? 0 : Math.round(getHeight() - scaled);
    }

    /** The lowest origin X, for a page wider than the view once it is zoomed. */
    private int minOriginX() {
        float scaled = docW * zoom;
        return scaled <= getWidth() ? 0 : Math.round(getWidth() - scaled);
    }

    public void smoothScrollTo(int x, int y) {
        int from = Math.round(originY);
        int to = Math.max(minOriginY(), Math.min(0, -y));
        if (from == to) {
            scrollTo(x, y);
            return;
        }
        if (!scroller.isFinished()) scroller.forceFinished(true);
        scroller.startScroll(0, from, 0, to - from, 320);
        postInvalidateOnAnimation();
    }

    @Override
    public void computeScroll() {
        if (scroller.computeScrollOffset()) {
            float ox = originX;
            float oy = originY;
            originX = scroller.getCurrX();
            originY = scroller.getCurrY();
            clampOrigin();
            if (originX != ox || originY != oy) notifyPan();
            postInvalidateOnAnimation();
        }
    }

    @Override
    protected void onMeasure(int wSpec, int hSpec) {
        int w = MeasureSpec.getMode(wSpec) == MeasureSpec.UNSPECIFIED ? Math.max(docW, getSuggestedMinimumWidth())
                : MeasureSpec.getSize(wSpec);
        int h = MeasureSpec.getMode(hSpec) == MeasureSpec.UNSPECIFIED ? Math.max(docH, getSuggestedMinimumHeight())
                : MeasureSpec.getSize(hSpec);
        setMeasuredDimension(w, h);
        if (getChildCount() == 0) return;
        View c = getChildAt(0);
        // The page's own width, and its own height when it has one: the child is measured at the document's size and
        // nothing else, so no zoom can reach its layout.
        int cw = docW > 0 ? docW : Math.max(1, w);
        int chSpec = docH > 0 ? MeasureSpec.makeMeasureSpec(docH, MeasureSpec.EXACTLY)
                : MeasureSpec.makeMeasureSpec(0, MeasureSpec.UNSPECIFIED);
        c.measure(MeasureSpec.makeMeasureSpec(cw, MeasureSpec.EXACTLY), chSpec);
        if (docW <= 0 && c.getMeasuredWidth() > 0) docW = c.getMeasuredWidth();
        if (docH <= 0 && c.getMeasuredHeight() > 0) docH = c.getMeasuredHeight();
    }

    @Override
    protected void onLayout(boolean changed, int l, int t, int r, int b) {
        if (getChildCount() > 0) {
            View c = getChildAt(0);
            c.layout(0, 0, c.getMeasuredWidth(), c.getMeasuredHeight());
        }
        clampOrigin();
    }

    @Override
    protected void onSizeChanged(int w, int h, int ow, int oh) {
        super.onSizeChanged(w, h, ow, oh);
        clampOrigin();
        // The keyboard opening or closing changes this view's height, and the clamp that follows used to move the
        // reader. The place he was at is put back at once.
        restorePlace();
    }

    @Override
    protected void dispatchDraw(Canvas canvas) {
        if (getChildCount() == 0) return;
        // The band of the page that is on screen, worked out from the origin and the scale rather than read back from
        // the canvas: a hardware clip can be conservative, and a clip that says "the whole document" is the whole cost.
        if (pageCount != null) {
            pageCount.setVisible(-originY / zoom, (getHeight() - originY) / zoom);
        }
        int save = canvas.save();
        canvas.translate(originX, originY);
        canvas.scale(zoom, zoom);
        super.dispatchDraw(canvas);
        canvas.restoreToCount(save);
    }

    @Override
    public boolean dispatchTouchEvent(MotionEvent ev) {
        try {
            int action = ev.getActionMasked();
            if (action == MotionEvent.ACTION_DOWN || action == MotionEvent.ACTION_POINTER_DOWN) fingerDown = true;
            else if (action == MotionEvent.ACTION_UP || action == MotionEvent.ACTION_CANCEL) fingerDown = false;
            if (panTouch(ev)) return true;
            boolean child;
            if (zoom == 1f && originX == 0f && originY == 0f) {
                child = super.dispatchTouchEvent(ev);
            } else {
                // The page is drawn under a matrix, so the touch is taken back through the same matrix before the
                // paragraph under the finger sees it: a tap lands on the word it looks like it landed on.
                MotionEvent m = MotionEvent.obtain(ev);
                inverse.setScale(1f / zoom, 1f / zoom);
                inverse.postTranslate(-originX / zoom, -originY / zoom);
                m.transform(inverse);
                child = super.dispatchTouchEvent(m);
                m.recycle();
            }
            // A DOWN that no paragraph took is still ours: the white between two pages belongs to no view, and handing
            // that DOWN back unhandled gave the whole stream to the parent, which then took every MOVE itself. That is
            // a page that stops scrolling after a fling and only scrolls again once the file is reopened.
            return child || action == MotionEvent.ACTION_DOWN;
        } catch (Throwable t) {
            android.util.Log.e("yOfficeWord", "page touch failed", t);
            resetPan();
            return true;
        }
    }

    /** The drag and the fling, read in the view's own coordinates, before the page under the finger sees the touch. */
    private boolean panTouch(MotionEvent ev) {
        switch (ev.getActionMasked()) {
            case MotionEvent.ACTION_DOWN:
                downX = lastX = ev.getX();
                downY = lastY = ev.getY();
                panning = false;
                multi = false;
                if (!scroller.isFinished()) scroller.forceFinished(true);
                if (velocity == null) velocity = VelocityTracker.obtain();
                velocity.clear();
                velocity.addMovement(ev);
                return false;
            case MotionEvent.ACTION_POINTER_DOWN:
                multi = true;
                panning = false;
                return false;
            case MotionEvent.ACTION_MOVE:
                if (velocity != null) velocity.addMovement(ev);
                // Back to one finger after a pinch: the drag starts again from where that finger is now.
                if (ev.getPointerCount() <= 1) multi = false;
                if (multi) {
                    return false;
                }
                float x = ev.getX();
                float y = ev.getY();
                if (!panning) {
                    if (Math.abs(y - downY) <= slop && Math.abs(x - downX) <= slop) {
                        return false;
                    }
                    panning = true;
                    lastX = x;
                    lastY = y;
                    cancelChildren(ev);
                    return true;
                }
                // The page follows the finger: the origin moves by the same amount the finger did.
                float ox = originX;
                float oy = originY;
                float dy = y - lastY;
                float dx = x - lastX;
                originX += dx;
                originY += dy;
                lastX = x;
                lastY = y;
                clampOrigin();
                boolean moved = originX != ox || originY != oy;
                if (moved) {
                    invalidate();
                    notifyPan();
                }
                return true;
            case MotionEvent.ACTION_UP:
                if (!panning) {
                    if (velocity != null) velocity.recycle();
                    velocity = null;
                    return false;
                }
                panning = false;
                rememberPlace();
                fling();
                return true;
            case MotionEvent.ACTION_CANCEL:
                panning = false;
                if (velocity != null) {
                    velocity.recycle();
                    velocity = null;
                }
                return false;
            default:
                return false;
        }
    }

    private void cancelChildren(MotionEvent ev) {
        MotionEvent cancel = MotionEvent.obtain(ev);
        cancel.setAction(MotionEvent.ACTION_CANCEL);
        super.dispatchTouchEvent(cancel);
        cancel.recycle();
    }

    private void fling() {
        if (velocity == null) {
            return;
        }
        try {
            velocity.computeCurrentVelocity(1000, maxFling);
            float vx = velocity.getXVelocity();
            float vy = velocity.getYVelocity();
            velocity.recycle();
            velocity = null;
            if (Float.isNaN(vy) || Float.isNaN(vx)) {
                return;
            }
            int lowY = minOriginY();
            int lowX = minOriginX();
            if (lowY == 0 && lowX == 0) {
                return;
            }
            if (Math.abs(vy) < minFling && Math.abs(vx) < minFling) {
                return;
            }
            scroller.fling(Math.round(originX), Math.round(originY),
                    Math.abs(vx) < minFling ? 0 : Math.round(vx), Math.abs(vy) < minFling ? 0 : Math.round(vy),
                    lowX, 0, lowY, 0);
            postInvalidateOnAnimation();
        } catch (Throwable t) {
            android.util.Log.e("yOfficeWord", "fling failed", t);
        }
    }
}
