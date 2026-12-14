package com.hyv.excelviewer;

import android.graphics.Canvas;
import android.graphics.ColorFilter;
import android.graphics.Paint;
import android.graphics.PixelFormat;
import android.graphics.Rect;
import android.graphics.drawable.Drawable;
import com.hyv.excelviewer.docx.DocxReader;

/**
 * The frame that makes a page read as a page: its paper, the hairline along the page's own edge, and the desk the pages
 * lie on, which shows in the gaps between them. The paper is drawn under the text, so a shape the file puts behind the
 * text still shows. The frame is drawn on the page's edge and never inside it: no padding, no margin and no width here
 * comes from the frame, so the text area stays exactly the page's box.
 */
public final class WordPageFrame {
    /** The room between a page and the edge of the view, in dp. The desk shows through it. */
    public static final int SIDE_DP = 12;
    public static final int TOP_DP = 8;
    public static final int BOTTOM_DP = 16;
    /** The gap between one page and the next, in dp: the desk shows through it, so two pages never touch. */
    public static final int GAP_DP = 12;

    private WordPageFrame() {
    }

    /**
     * The paper of a page: the file's page colour (white when it gives none), and its page border drawn where the file
     * puts it, inset from the page edge by the space the file gives. A page with no border of its own keeps the thin
     * grey edge that marks where the paper ends.
     *
     * @param fileEdge the colour of the border the file draws on its page, or null when it draws none
     * @param white    the page colour to use when neither the file nor the reader picks one
     * @param rule     the colour of the thin edge a page with no border of its own keeps
     */
    public static Drawable paper(final DocxReader.Page page, final Integer paperColour, final Integer fileEdge,
            final float zoom, final float density, final int white, final int rule) {
        final DocxReader.Page p = page == null ? DocxReader.Page.standard() : page;
        final int fill = paperColour != null ? paperColour : white;
        final int strokePx = fileEdge == null
                ? Math.max(1, Math.round(density))
                : Math.max(1, Math.round(p.borderEighthPt / 8f * zoom * density));
        final int insetPx = fileEdge == null ? 0 : Math.max(0, Math.round(p.borderSpaceTw / 20f * zoom * density));
        final int colour = fileEdge != null ? fileEdge : rule;
        return new Drawable() {
            private final Paint paint = new Paint(Paint.ANTI_ALIAS_FLAG);

            @Override
            public void draw(Canvas c) {
                Rect b = getBounds();
                paint.setStyle(Paint.Style.FILL);
                paint.setColor(fill);
                c.drawRect(b, paint);
                paint.setStyle(Paint.Style.STROKE);
                paint.setColor(colour);
                paint.setStrokeWidth(strokePx);
                int half = strokePx / 2;
                int l = b.left + insetPx + half, t = b.top + insetPx + half;
                int r = b.right - insetPx - half, bo = b.bottom - insetPx - half;
                if (r > l && bo > t) c.drawRect(l, t, r, bo, paint);
            }

            @Override
            public void setAlpha(int alpha) {
            }

            @Override
            public void setColorFilter(ColorFilter cf) {
            }

            @Override
            public int getOpacity() {
                return PixelFormat.OPAQUE;
            }
        };
    }
}
