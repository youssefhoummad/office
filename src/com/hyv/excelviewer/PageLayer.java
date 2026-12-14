package com.hyv.excelviewer;

import android.content.Context;
import android.graphics.Canvas;
import android.graphics.Rect;
import android.graphics.drawable.Drawable;
import android.util.Log;
import android.view.View;
import android.view.ViewGroup;
import android.widget.FrameLayout;

/**
 * The page layer: the paper of every page, the shapes the file places by the page, and the column of pages. It holds
 * the whole document, so it must never draw the whole document: a child whose box is outside the band the viewport
 * covers is not drawn at all, which keeps a frame the cost of the screen and not the cost of the file.
 *
 * If the band rejects every child the layer is drawn whole, because a blank page must not be a possible outcome.
 *
 * The paper is drawn by this layer, in the same pass that draws the pages, from the box each sheet has at the moment
 * of the draw: a page built while the reader is scrolling has its paper the frame it appears, and no page can keep a
 * paper of a size it no longer has. The paper of a frame is chosen by the same rule the column uses to choose the
 * pages it draws ({@link PageBand}), so the two can never disagree about which pages are on screen.
 *
 * A recording of this layer is replayed without asking it to draw again, so the paper is only as fresh as the last
 * time the layer was drawn. Everything the paper pass depends on therefore has to invalidate the layer: a band that
 * moves (see {@link #setVisibleBand}), the column changing size when a page is added, and a new paper. Without that,
 * the papers stay where they were first recorded and every page the reader scrolls to has none.
 */
public final class PageLayer extends FrameLayout {
    private final Rect clip = new Rect();
    /** The band of the page that is on screen, in this layer's own coordinates, given by the view that draws it. */
    private float bandTop = Float.NaN, bandBottom = Float.NaN;
    private int drawnLast;
    /** The last band that drew nothing, so the warning is printed once per band and not once per frame. */
    private float lastEmptyTop = Float.NaN, lastEmptyBottom = Float.NaN;
    /** The column of pages and the paper under them, when the layer draws the pages of a Word file. */
    private ViewGroup paperColumn;
    private Drawable paper;
    /** The paper of each sheet, in the column's own order, when the pages differ: one section's page border is not
     * another's. Empty means every page takes the single paper. */
    private Drawable[] papers;
    /** The band the papers were last recorded for: a different band means the recording is out of date. */
    private float recordedTop = Float.NaN, recordedBottom = Float.NaN;
    /** How many times this layer has asked to be drawn again: the proof, on the device, that a moving band does. */
    private int invalidations;
    /** How many papers the last draw pass put down, so the reading can show that a page was not left bare. */
    private int papersLast;
    private final View.OnLayoutChangeListener paperLayout =
            (v, left, top, right, bottom, oldLeft, oldTop, oldRight, oldBottom) -> invalidate();
    private boolean paperLayoutAttached;

    /** How many children this layer drew in the last frame: the column's own count is a different number. */
    public PageLayer(Context ctx) {
        super(ctx);
    }

    /**
     * The column of pages and the paper of one page. The layer draws the paper itself, from the box of every sheet in
     * the column at the moment it draws, so a page has its paper the moment it has a sheet: no page can be built later
     * than the papers and be left without one, and no page can keep a paper of a size it no longer has.
     */
    public void setPapers(View column, Drawable[] pagePapers) {
        papers = pagePapers;
        setPapers(column, pagePapers == null || pagePapers.length == 0 ? null : pagePapers[0]);
    }

    public void setPapers(View column, Drawable pagePaper) {
        ViewGroup col = column instanceof ViewGroup ? (ViewGroup) column : null;
        if (col != paperColumn) {
            if (paperColumn != null && paperLayoutAttached) paperColumn.removeOnLayoutChangeListener(paperLayout);
            paperColumn = col;
            paperLayoutAttached = false;
            if (col != null) {
                // A page added to the column changes the column's size, and a new page needs its paper in the same
                // recording: a recording made before the page existed cannot hold it.
                col.addOnLayoutChangeListener(paperLayout);
                paperLayoutAttached = true;
            }
        }
        paper = pagePaper;
        invalidate();
    }

    /**
     * Told by the view before each frame which band of the page is on screen. A band that moved asks for a new
     * recording: the papers of the pages that came into view are not in the recording the last frame left behind, so
     * without this the reader scrolls past the pages that have a paper and into pages that have none.
     */
    public void setVisibleBand(float top, float bottom) {
        bandTop = top;
        bandBottom = bottom;
        if (top != recordedTop || bottom != recordedBottom) {
            recordedTop = top;
            recordedBottom = bottom;
            invalidate();
        }
    }

    /** The papers the last draw pass put down. */
    public int papersDrawn() {
        return papersLast;
    }

    /**
     * How many times this layer has asked to be drawn again. Counted where the request is made, so a change that stops
     * asking for the new recording the paper needs shows up as a count that stops moving.
     */
    public int invalidations() {
        return invalidations;
    }

    @Override
    public void invalidate() {
        invalidations++;
        super.invalidate();
    }

    @Override
    protected void dispatchDraw(Canvas canvas) {
        drawnLast = 0;
        drawPapers(canvas);
        super.dispatchDraw(canvas);
        if (drawnLast == 0 && getChildCount() > 0) {
            // A band that rejects every child leaves the frame blank, and a blank frame is recoverable: the next frame
            // carries a new band. Drawing the layer whole is not: the layer holds the whole document, so that recovery
            // path is a hang on a phone. It is reported, never taken.
            if (bandTop != lastEmptyTop || bandBottom != lastEmptyBottom) {
                lastEmptyTop = bandTop;
                lastEmptyBottom = bandBottom;
                Log.w("yOfficeWord", "page layer: band " + Math.round(bandTop) + ".." + Math.round(bandBottom)
                        + " covered no child of " + getChildCount() + ", drawing nothing this frame");
            }
        }
    }

    /**
     * The paper of every page the frame draws, in the page's own box and under everything the layer draws over it. The
     * frame sits on the page's edge: the bounds are the sheet's, so the paper is the page and nothing else. The pages
     * are the ones {@link PageBand} picks for the same band, which is the rule the column draws its pages by, so a page
     * on screen is a page with paper and a page with paper is a page on screen.
     */
    private void drawPapers(Canvas canvas) {
        final Drawable p = paper;
        final ViewGroup col = paperColumn;
        papersLast = 0;
        if (p == null || col == null) return;
        final int count = col.getChildCount();
        if (count == 0) return;
        final int cx = col.getLeft(), cy = col.getTop();
        int[] tops = new int[count];
        int[] bottoms = new int[count];
        for (int i = 0; i < count; i++) {
            View sheet = col.getChildAt(i);
            tops[i] = cy + sheet.getTop();
            bottoms[i] = cy + sheet.getBottom();
        }
        float top = bandTop;
        float bottom = bandBottom;
        if (Float.isNaN(top) || Float.isNaN(bottom)) {
            // No band yet: the canvas clip is the best the layer has, and a clip it cannot read covers everything,
            // which is what the column does with the same band.
            if (canvas.getClipBounds(clip) && !clip.isEmpty()) {
                top = clip.top;
                bottom = clip.bottom;
            } else {
                top = Float.NaN;
                bottom = Float.NaN;
            }
        }
        int[] chosen = PageBand.select(count, tops, bottoms, top, bottom);
        for (int k = 0; k < chosen.length; k++) {
            View sheet = col.getChildAt(chosen[k]);
            if (sheet == null || sheet.getVisibility() != VISIBLE) continue;
            int left = cx + sheet.getLeft(), sheetTop = cy + sheet.getTop();
            int right = left + sheet.getWidth(), sheetBottom = sheetTop + sheet.getHeight();
            if (right <= left || sheetBottom <= sheetTop) continue;
            // Clipped to the page's own box, so the hairline stays on the page's edge and never paints into the gap.
            // The paper of this page: its own section's, when the layer was given one per sheet.
            Drawable page = papers != null && chosen[k] < papers.length && papers[chosen[k]] != null
                    ? papers[chosen[k]] : p;
            int save = canvas.save();
            canvas.clipRect(left, sheetTop, right, sheetBottom);
            page.setBounds(left, sheetTop, right, sheetBottom);
            page.draw(canvas);
            canvas.restoreToCount(save);
            papersLast++;
        }
    }

    @Override
    protected boolean drawChild(Canvas canvas, View child, long drawingTime) {
        if (!Float.isNaN(bandTop)) {
            if (child.getBottom() < bandTop || child.getTop() > bandBottom) return false;
            if (!super.drawChild(canvas, child, drawingTime)) return false;
            drawnLast++;
            return true;
        }
        if (!canvas.getClipBounds(clip) || clip.isEmpty()) {
            if (!super.drawChild(canvas, child, drawingTime)) return false;
            drawnLast++;
            return true;
        }
        if (child.getBottom() < clip.top || child.getTop() > clip.bottom) return false;
        if (child.getRight() < clip.left || child.getLeft() > clip.right) return false;
        if (!super.drawChild(canvas, child, drawingTime)) return false;
        drawnLast++;
        return true;
    }
}
