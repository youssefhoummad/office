package com.hyv.excelviewer.xlsx;

/**
 * Fit to screen: the columns on screen are scaled up so the sheet fills the screen width. The scale is never
 * below 1 (a wide sheet is never shrunk) and never above 1.5 (a narrow sheet does not grow past that). Screen only:
 * the file's column widths are not changed. Pure Java, so it can be checked on the host JVM.
 */
public final class FitView {

    public static final float MIN_SCALE = 1f;
    public static final float MAX_SCALE = 1.5f;

    private FitView() {}

    /**
     * The column scale for a sheet that is sheetWidthPx wide on screen, in a view that is viewWidthPx wide.
     * Returns 1 when either width is not known yet (zero or negative).
     */
    public static float scale(float sheetWidthPx, float viewWidthPx) {
        if (!(sheetWidthPx > 0f) || !(viewWidthPx > 0f)) return MIN_SCALE;
        float s = viewWidthPx / sheetWidthPx;
        return Math.max(MIN_SCALE, Math.min(MAX_SCALE, s));
    }
}
