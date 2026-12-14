package com.hyv.excelviewer;

import android.content.Context;
import android.graphics.Canvas;
import android.graphics.Rect;
import android.util.Log;
import android.view.View;
import android.widget.LinearLayout;

/**
 * The column of pages inside the page layer. A page whose box is outside the band the viewport covers is not drawn at
 * all, and the count of the pages that were drawn is kept so the reading can show it.
 *
 * The skip lives in drawChild, which is the call that actually draws a child. The band arrives from the view that draws
 * the page, in this column's own coordinates, so nothing here depends on a canvas clip that a hardware surface may
 * report loosely.
 *
 * Which pages to draw is decided by {@link PageBand}, so the rule that a band can never leave the page blank is
 * checked by a test and not only by a phone.
 */
public final class PageSheetsView extends LinearLayout {
    private final Rect clip = new Rect();
    private int drawnLast;
    private int[] selected = new int[0];
    /** The band of the page that is on screen, in this column's own coordinates. */
    private float bandTop = Float.NaN, bandBottom = Float.NaN;
    private float usedTop = Float.NaN, usedBottom = Float.NaN;

    public PageSheetsView(Context ctx) {
        super(ctx);
        setOrientation(VERTICAL);
    }

    /** Told by the view before each frame which band of the page is on screen, in the layer's coordinates. */
    public void setVisible(float top, float bottom) {
        float t = top - getTop(), b = bottom - getTop();
        if (t == bandTop && b == bandBottom) return;
        bandTop = t;
        bandBottom = b;
        // The band has to change the recorded frame, not only the frame being recorded. A child with a valid display
        // list is replayed as recorded, without calling dispatchDraw again, so a column whose band moved would keep
        // replaying the pages it selected when the list was recorded. Invalidating on a band change makes the filter
        // real: the recorded frame holds the pages on screen and nothing else.
        invalidate();
    }

    /** How many pages were drawn in the last frame: the proof, on the device, that the rest are skipped. */
    public int drawnPages() {
        return drawnLast;
    }

    /** The band this column used for the last frame, for the reading. */
    public float bandTopUsed() {
        return usedTop;
    }

    public float bandBottomUsed() {
        return usedBottom;
    }

    /** Called at the start of every draw with the number of pages in the column, so a flash can be traced to it. */
    public Runnable onDrawSample;

    @Override
    protected void dispatchDraw(Canvas canvas) {
        drawnLast = 0;
        int count = getChildCount();
        if (onDrawSample != null) onDrawSample.run();
        int[] tops = new int[count];
        int[] bottoms = new int[count];
        for (int i = 0; i < count; i++) {
            View child = getChildAt(i);
            tops[i] = child.getTop();
            bottoms[i] = child.getBottom();
        }
        float top, bottom;
        if (!Float.isNaN(bandTop)) {
            top = bandTop;
            bottom = bandBottom;
        } else if (canvas.getClipBounds(clip) && !clip.isEmpty()) {
            top = clip.top;
            bottom = clip.bottom;
        } else {
            top = Float.NaN;
            bottom = Float.NaN;
        }
        usedTop = top;
        usedBottom = bottom;
        selected = PageBand.select(count, tops, bottoms, top, bottom);
        if (count > 0 && !PageBand.covers(count, tops, bottoms, top, bottom)) {
            Log.w("yOfficeWord", "page column: band " + Math.round(top) + ".." + Math.round(bottom)
                    + " covered no page of " + count + ", drawing page " + (selected[0] + 1) + " instead");
        }
        super.dispatchDraw(canvas);
    }

    @Override
    protected boolean drawChild(Canvas canvas, View child, long drawingTime) {
        if (!wanted(indexOfChild(child))) return false;
        if (!super.drawChild(canvas, child, drawingTime)) return false;
        drawnLast++;
        return true;
    }

    private boolean wanted(int index) {
        for (int i = 0; i < selected.length; i++) {
            if (selected[i] == index) return true;
        }
        return false;
    }
}
