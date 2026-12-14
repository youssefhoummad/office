package com.hyv.excelviewer;

import android.graphics.Canvas;
import android.graphics.Paint;
import android.text.style.ReplacementSpan;

import com.hyv.excelviewer.math.Omml;
import com.hyv.excelviewer.math.OmmlPaint;

/**
 * The Word view's adapter for the shared formula engine: an equation takes the place of the flat characters its
 * paragraph carries, so search, copy and the editor still see words while the page shows a formula.
 *
 * The space it takes is the formula's own width, and the line it sits on is raised to the formula's own height, which
 * is what makes a display equation a block of its own height and an inline one lift the line it is in. Nothing here
 * knows what a docx is: it hands the engine a tree and a size and lets it measure and paint.
 */
public final class MathSpan extends ReplacementSpan {

    private final Omml.Node tree;
    private final float sizePx;
    private final int colour;

    private MathSpan(Omml.Node tree, float sizePx, int colour) {
        this.tree = tree;
        this.sizePx = sizePx;
        this.colour = colour;
    }

    /** The span for a tree at a text size in pixels, or null when there is nothing to draw. */
    public static MathSpan of(Omml.Node tree, float sizePx) {
        return of(tree, sizePx, 0);
    }

    /**
     * The span for a tree in the run's own colour. The formula replaces the run's characters, so the run's colour has
     * to be carried on the span itself: a colour span over the same characters does not reach the paint a replacement
     * span draws with, which is why a red equation came out in the body's ink.
     */
    public static MathSpan of(Omml.Node tree, float sizePx, int colour) {
        if (tree == null || sizePx <= 0) return null;
        return new MathSpan(tree, sizePx, colour);
    }

    /** A probe the harness turns on, so a page can say whether the span is measured and whether it is asked to draw. */
    private static boolean probe() {
        return System.getProperty("eq.probe") != null;
    }

    private OmmlPaint.Placed box(Paint paint) {
        return OmmlPaint.layout(tree, sizePx, paint);
    }

    @Override
    public int getSize(Paint paint, CharSequence text, int start, int end, Paint.FontMetricsInt fm) {
        OmmlPaint.Placed box = box(paint);
        if (probe()) System.out.println("EQPROBE | size | " + start + ".." + end + " | w "
                + (box == null ? -1 : box.width) + " | h " + (box == null ? -1 : box.ascent + box.descent));
        if (box == null || box.width <= 0) {
            // A tree this engine cannot lay out keeps its characters: a paragraph never loses words to a formula.
            return Math.max(0, end - start);
        }
        if (fm != null) {
            // The line box is the formula's own box with a margin: a bracket or an accent draws a little outside the
            // height its layout reports, and a line box that is exactly the ink's height cuts the top of the formula.
            float padTop = sizePx * 0.14f;
            float padBottom = sizePx * 0.08f;
            fm.ascent = -Math.round(box.ascent + padTop);
            fm.descent = Math.round(box.descent + padBottom);
            // The line's own top and bottom are the formula's box, not the font's: the page places a block by the top
            // of its first line, so a top that is above the ascent is what cuts the top of a formula off.
            fm.top = fm.ascent;
            fm.bottom = fm.descent;
            if (probe()) System.out.println("EQSPAN | boxAsc " + box.ascent + " boxDesc " + box.descent
                    + " size " + sizePx + " fmAsc " + fm.ascent + " fmDesc " + fm.descent);
        }
        return Math.max(1, (int) Math.ceil(box.width));
    }

    @Override
    public void draw(Canvas canvas, CharSequence text, int start, int end, float x, int top, int y, int bottom,
                     Paint paint) {
        OmmlPaint.Placed box = box(paint);
        if (probe()) System.out.println("EQDRAW tree " + System.identityHashCode(tree) + " | start " + start
                + " | span colour " + Integer.toHexString(this.colour) + " | tree ink "
                + Integer.toHexString(Omml.ink(tree)) + " | heavy " + Omml.heavy(tree)
                + " | paint " + Integer.toHexString(paint.getColor()));
        if (probe()) System.out.println("EQPROBE | draw | " + start + ".." + end + " | x " + x + " y " + y
                + " | colour " + Integer.toHexString(paint.getColor()) + " | w " + (box == null ? -1 : box.width)
                + (box == null ? "" : " | boxAsc " + box.ascent + " boxDesc " + box.descent + " kids " + box.childCount())
                + " | text '" + text.subSequence(start, Math.min(end, start + 24)) + "'");
        if (box == null) return;
        int was = paint.getColor();
        int colour = this.colour != 0 ? this.colour : was;
        if (this.colour != 0) paint.setColor(this.colour);
        box.draw(canvas, x, y, paint, colour);
        if (this.colour != 0) paint.setColor(was);
    }
}
