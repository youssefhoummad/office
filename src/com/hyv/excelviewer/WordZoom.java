package com.hyv.excelviewer;

/**
 * The pinch as pure numbers. The page is laid out once at its natural size; a zoom is a scale on the container that
 * holds it plus a translation that keeps one page point where the reader is looking. Nothing here measures, lays out
 * or re-wraps anything, and every value is computed from the gesture's own start, so repeating a zoom sequence a
 * hundred times lands on exactly the same numbers as doing it once.
 */
public final class WordZoom {
    private WordZoom() {
    }

    /**
     * The smallest and largest zoom, as a multiple of the fitted page. The floor is the fit itself: the page is laid
     * out at the phone's width, and pinching out can bring it back to that and no further, so the page never becomes a
     * small island on a blank screen. It used to be 0.4, which let the page shrink to two fifths of the phone's width.
     */
    public static final float MIN = 1f;
    public static final float MAX = 3f;

    /** A zoom kept inside the limits. A value that is not a number, or not positive, gives the fit. */
    public static float clamp(float zoom) {
        return ViewerZoom.clamp(zoom, MIN, MAX);
    }

    /** The scale to draw at: the zoom the gesture started from times the factor it has accumulated since. */
    public static float scale(float startZoom, float factor) {
        return ViewerZoom.scale(startZoom, factor, MIN, MAX);
    }

    /**
     * Where the scaled page starts inside the viewport: centred when it is narrower than the viewport, and at the left
     * edge when it is wider, so it can never be pushed past either side.
     */
    public static int pageLeftPx(int viewportPx, int scaledPagePx) {
        if (viewportPx <= 0 || scaledPagePx <= 0) return 0;
        if (scaledPagePx >= viewportPx) return 0;
        return (viewportPx - scaledPagePx) / 2;
    }

    /**
     * A translation kept inside the box: the page's top never drops below the box's top and its bottom never rises
     * above the box's bottom, so the page can never be slid off its own box.
     */
    public static float clampTranslation(float ty, int boxPx, float pagePx) {
        if (boxPx <= 0 || pagePx <= 0) return 0f;
        if (Float.isNaN(ty) || Float.isInfinite(ty)) return 0f;
        float lowest = Math.min(0f, boxPx - pagePx);
        return Math.max(lowest, Math.min(0f, ty));
    }

    /**
     * A page point kept under the focus while the scale changes: the same step every zooming viewer takes,
     * origin = (origin + focus) * ratio - focus.
     */
    public static float scaledOrigin(float origin, float focus, float ratio) {
        if (Float.isNaN(origin) || Float.isInfinite(origin)) return 0f;
        if (Float.isNaN(ratio) || Float.isInfinite(ratio) || ratio <= 0f) return origin;
        // screen = origin + page * zoom, so keeping the page point under the focus still means
        // origin = focus - (focus - origin) * ratio.
        return focus - (focus - origin) * ratio;
    }

    /**
     * An origin kept inside the view: the page is centred while it is smaller than the view, and its far edge stops at
     * the view's edge while it is larger, so no part of the page can be pushed out of reach.
     */
    public static float clampOrigin(float origin, int viewPx, int docPx, float zoom) {
        if (viewPx <= 0 || docPx <= 0) return 0f;
        float scaled = docPx * clamp(zoom);
        if (scaled <= viewPx) return (viewPx - scaled) / 2f;
        float lowest = viewPx - scaled;
        if (Float.isNaN(origin) || Float.isInfinite(origin)) return lowest;
        return Math.max(lowest, Math.min(0f, origin));
    }

    /**
     * The translation that keeps the page point at anchorPagePx under the screen point anchorScreenPx, once the page
     * is drawn at scale. Both anchors are in the page's own px at the fit.
     */
    public static float translation(float anchorScreenPx, float anchorPagePx, float scale) {
        float z = clamp(scale);
        return anchorScreenPx - anchorPagePx * z;
    }
}
