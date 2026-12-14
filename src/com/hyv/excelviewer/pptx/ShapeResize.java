package com.hyv.excelviewer.pptx;

/**
 * What a corner drag does to an object's box: the corner he holds follows the finger and the corner opposite it stays
 * exactly where it was. All numbers are slide points. Pure arithmetic, so the four corners can be checked on the host.
 */
public final class ShapeResize {

    /** The smallest side a drag may leave, in points, so an object cannot be dragged down to nothing. */
    public static final float MIN_SIDE = 8f;

    private ShapeResize() {}

    /** Which corner of the frame he has hold of: the order the frame draws them. */
    public static final int TOP_LEFT = 0, TOP_RIGHT = 1, BOTTOM_LEFT = 2, BOTTOM_RIGHT = 3;

    /**
     * The box {x, y, width, height} after the corner was dragged by (dx, dy) points. The side he pulls past the
     * opposite corner stops at {@link #MIN_SIDE} instead of turning the box inside out.
     */
    public static float[] byCorner(int corner, float x, float y, float w, float h, float dx, float dy) {
        float nx = x, ny = y, nw = w, nh = h;
        switch (corner) {
            case TOP_LEFT:
                nw = w - dx; nh = h - dy;
                if (nw < MIN_SIDE) nw = MIN_SIDE;
                if (nh < MIN_SIDE) nh = MIN_SIDE;
                nx = x + w - nw;
                ny = y + h - nh;
                break;
            case TOP_RIGHT:
                nw = w + dx; nh = h - dy;
                if (nw < MIN_SIDE) nw = MIN_SIDE;
                if (nh < MIN_SIDE) nh = MIN_SIDE;
                ny = y + h - nh;
                break;
            case BOTTOM_LEFT:
                nw = w - dx; nh = h + dy;
                if (nw < MIN_SIDE) nw = MIN_SIDE;
                if (nh < MIN_SIDE) nh = MIN_SIDE;
                nx = x + w - nw;
                break;
            default:
                nw = Math.max(MIN_SIDE, w + dx);
                nh = Math.max(MIN_SIDE, h + dy);
                break;
        }
        return new float[]{nx, ny, nw, nh};
    }
}
