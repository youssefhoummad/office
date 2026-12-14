package com.hyv.excelviewer;

import android.content.Context;
import android.graphics.Canvas;
import android.graphics.Paint;
import android.view.View;
import android.view.ViewGroup;
import android.widget.LinearLayout;

/**
 * A Word table's box: the cells stack inside it, and the grid is drawn once over them, at whole pixels.
 *
 * <p>Word draws a table's borders once per edge, not once per cell: two cells that meet share one line. A cell drawing
 * its own four sides drew two strokes where they met - twice the file's line - and a stroke a fraction of a pixel wide
 * spread over three pixels. This view reads its own children at draw time, so the lines land where the rows and columns
 * actually are, and draws each edge as one filled rectangle at whole-pixel coordinates.
 */
public final class WordTableGrid extends LinearLayout {

    private final Paint paint = new Paint();
    private int stroke;
    private boolean on;

    public WordTableGrid(Context context) {
        super(context);
        setWillNotDraw(false);
        paint.setStyle(Paint.Style.FILL);
        paint.setAntiAlias(false);
    }

    /** The file's line width in pixels and its colour. A width of zero draws no grid. */
    public void setGrid(int strokePx, int colour) {
        this.stroke = Math.max(0, strokePx);
        this.on = stroke > 0;
        this.paint.setColor(colour);
        invalidate();
    }

    @Override
    protected void dispatchDraw(Canvas canvas) {
        super.dispatchDraw(canvas);
        if (!on || getChildCount() == 0) return;
        int w = getWidth();
        int h = getHeight();
        int top = getPaddingTop();
        int bottom = top;
        horizontal(canvas, w, top);
        for (int r = 0; r < getChildCount(); r++) {
            bottom = Math.min(h, bottom + getChildAt(r).getHeight());
            horizontal(canvas, w, bottom);
        }
        int x = 0;
        vertical(canvas, x, top, bottom);
        View first = getChildAt(0);
        if (first instanceof ViewGroup) {
            ViewGroup row = (ViewGroup) first;
            for (int c = 0; c < row.getChildCount(); c++) {
                x += row.getChildAt(c).getWidth();
                vertical(canvas, x, top, bottom);
            }
        }
    }

    private void horizontal(Canvas canvas, int w, int y) {
        int top = Math.max(0, Math.min(getHeight() - stroke, y - stroke / 2));
        canvas.drawRect(0, top, w, top + stroke, paint);
    }

    private void vertical(Canvas canvas, int x, int top, int bottom) {
        int left = Math.max(0, Math.min(getWidth() - stroke, x - stroke / 2));
        canvas.drawRect(left, top, left + stroke, bottom, paint);
    }
}
