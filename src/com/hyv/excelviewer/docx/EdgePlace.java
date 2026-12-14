package com.hyv.excelviewer.docx;

/**
 * Where a drawing of a header or a footer goes, in points from the page's top left corner. Pure Java, so the host JVM
 * checks the same numbers another renderer gives the same file.
 *
 * <p>The file gives each drawing a box, an offset from a frame, and the frame the offset counts from: the page edge, the
 * text margin, or the text of the header or footer itself. Vertically the offset counts down from the top of the header
 * (or up from the foot of the page for a footer), which is what puts فوائد's frame where its PDF has it.
 *
 * <p>Horizontally the offset counts from the frame's LEFT edge, not from the right one even in a right-to-left file.
 * That is measured, not assumed. فوائد carries two headers, and measuring each drawing on a page its own header serves:
 * the odd header's star (margin-left 29.15pt) lands at 37.29mm against the PDF's 37.29, and the even header's star
 * (margin-left 369.3pt) at 157.28 against 157.27; the even header's rules, offset -6.3pt, land at 24.78 against 24.78.
 * Only the odd header's rules miss, by 0.58mm: they are the one drawing the file aligns rather than offsets (it asks
 * for right alignment), and 28.0 against the PDF's 27.43 is that alignment read in the text column. Reading the same
 * offsets from the right edge instead puts the stars 1.8 and 125mm out, so the left edge is the reading that fits.
 */
public final class EdgePlace {

    private EdgePlace() {}

    /**
     * The drawing's top left corner in points from the page edge. frameTop is the top of the header, or the foot the
     * footer's offsets count up from, in points from the page's top edge.
     */
    public static float[] place(Placement s, float pageW, float pageH, float left, float top, float right,
            float bottom, float frameTop) {
        float contentW = Math.max(1f, pageW - left - right);
        float frameL = s.posFromPage ? 0f : left;
        float frameW = s.posFromPage ? pageW : contentW;
        float x;
        if (s.hAlign == 1) x = frameL + Math.max(0f, (frameW - s.w) / 2f);
        else if (s.hAlign == 2) x = frameL + frameW - s.w;
        else if (s.hAlign == 0) x = frameL;
        else if (!Float.isNaN(s.posX)) x = frameL + s.posX;
        else x = frameL;
        float y;
        if (s.vAlign == 1) y = Math.max(0f, (pageH - s.h) / 2f);
        else if (s.vAlign == 2) y = Math.max(0f, pageH - s.h);
        else y = frameTop + (Float.isNaN(s.posY) ? 0f : s.posY);
        return new float[] {x, y};
    }
}
