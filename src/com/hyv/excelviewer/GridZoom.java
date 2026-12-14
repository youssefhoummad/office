package com.hyv.excelviewer;

/** Pure rules for pinch zoom of the grid: the zoom limits, the scroll that keeps the pinch point still, and cell lookup. */
public final class GridZoom {

    /** Smallest and largest zoom, as a multiple of the normal size. */
    public static final float MIN = 0.5f;
    public static final float MAX = 3.0f;
    /** The zoom the grid starts with. */
    public static final float START = 1f;

    private GridZoom() {}

    /** The zoom kept inside the limits. A value that is not a number gives the start zoom. */
    public static float clamp(float zoom) {
        return ViewerZoom.clamp(zoom, MIN, MAX);
    }

    /**
     * The scroll after the zoom changes by ratio, so the grid point under the pinch (focus, measured from the
     * edge of the scrolling area) stays under the fingers.
     */
    public static float scrollFor(float scroll, float focus, float ratio) {
        return ViewerZoom.scrollFor(scroll, focus, ratio);
    }

    /**
     * The index of the cell that holds position x. starts holds the cell edges (n + 1 values, the first is 0)
     * and x is measured from the same origin. Positions before the first edge give 0; after the last give n - 1.
     */
    public static int indexAt(float[] starts, int n, float x) {
        int lo = 0, hi = n - 1;
        while (lo < hi) {
            int mid = (lo + hi + 1) >>> 1;
            if (starts[mid] <= x) lo = mid; else hi = mid - 1;
        }
        return lo;
    }
}
