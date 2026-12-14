package com.hyv.excelviewer;

/**
 * The pinch as pure numbers, in one place for all three viewers. A page, a slide and a sheet are each laid out at the
 * size they are read at; a zoom is a scale over that and a scroll that keeps the point under the fingers where it is.
 * Nothing here measures, lays out or re-wraps anything, so the same gesture lands on the same numbers whether it is
 * repeated once or a hundred times.
 */
public final class ViewerZoom {

    private ViewerZoom() {
    }

    /** A zoom kept inside the viewer's own limits. A value that is not a number, or not positive, gives the fit. */
    public static float clamp(float zoom, float min, float max) {
        if (Float.isNaN(zoom) || Float.isInfinite(zoom) || zoom <= 0) return min;
        return Math.max(min, Math.min(max, zoom));
    }

    /** The scale to draw at: the zoom the gesture started from times the factor accumulated since it began. */
    public static float scale(float startZoom, float factor, float min, float max) {
        float start = (Float.isNaN(startZoom) || Float.isInfinite(startZoom) || startZoom <= 0) ? min : startZoom;
        float f = (Float.isNaN(factor) || Float.isInfinite(factor) || factor <= 0) ? 1f : factor;
        return clamp(start * f, min, max);
    }

    /**
     * The scroll after the zoom changes by ratio, so the point under the fingers (measured from the edge of the
     * scrolling area) stays under them.
     */
    public static float scrollFor(float scroll, float focus, float ratio) {
        return (scroll + focus) * ratio - focus;
    }

    /** A scroll kept inside its own range: nothing scrolls past the content's edge or above its start. */
    public static int clampScroll(float scroll, int contentPx, int viewportPx) {
        int max = Math.max(0, contentPx - viewportPx);
        if (Float.isNaN(scroll)) return 0;
        return Math.max(0, Math.min(max, Math.round(scroll)));
    }
}
