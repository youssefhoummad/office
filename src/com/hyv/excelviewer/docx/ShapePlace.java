package com.hyv.excelviewer.docx;

/**
 * Where an anchored shape goes, in points from the page's top left corner. The margins are the ones the caller lays
 * the page out with, so the place can be checked against another renderer of the same file. Pure Java, so it runs on
 * the host JVM as well as on the phone.
 *
 * <p>The file either gives an offset inside a frame (the page, the text margin box, the paragraph holding the anchor)
 * or aligns the object in that frame. Both are measured in the frame the anchor names, so an object centred on the
 * page lands in the middle of the page and one centred on the margins lands in the middle of the text column.
 */
public final class ShapePlace {

    private ShapePlace() {}

    /**
     * The object's top left corner in points from the page edge. paraTop is the top of the paragraph that holds the
     * anchor and paraH its height, both in points from the page edge; they are used only when the file measures from
     * that paragraph.
     */
    public static float[] place(Placement s, float pageW, float pageH, float left, float top, float right,
            float bottom, float paraTop, float paraH) {
        float contentW = Math.max(1f, pageW - left - right);
        float contentH = Math.max(1f, pageH - top - bottom);
        float frameX = s.posFromPage ? 0f : left;
        float frameW = s.posFromPage ? pageW : contentW;
        float x;
        if (s.hAlign == 1) x = frameX + Math.max(0f, (frameW - s.w) / 2f);
        else if (s.hAlign == 2) x = frameX + frameW - s.w;
        else if (s.hAlign == 0) x = frameX;
        else if (!Float.isNaN(s.posX)) x = frameX + s.posX;
        else x = left;
        float frameY = s.posYRef == 1 ? 0f : s.posYRef == 2 ? top : paraTop;
        float frameH = s.posYRef == 1 ? pageH : s.posYRef == 2 ? contentH : paraH > 0 ? paraH : s.h;
        float y;
        if (s.vAlign == 1) y = frameY + Math.max(0f, (frameH - s.h) / 2f);
        else if (s.vAlign == 2) y = frameY + frameH - s.h;
        else if (s.vAlign == 0) y = frameY;
        else y = frameY + s.posY;
        return new float[] {x, y};
    }
}
