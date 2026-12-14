package com.hyv.excelviewer.xlsx;

/**
 * Phone view: on the screen only, a column is never wider than the cap, so more columns fit on a phone,
 * and the text is drawn larger. The file's column widths and fonts are not changed.
 * Pure Java, so it can be checked on the host JVM.
 */
public final class PhoneView {

    /** Text size is multiplied by this in phone view. */
    public static final float FONT_SCALE = 1.25f;

    private PhoneView() {}

    /** The width in px of a column on screen. Hidden columns (0 px) stay 0. */
    public static float columnWidth(float px, boolean phone, float capPx) {
        return phone ? Math.min(px, capPx) : px;
    }

    /** The multiplier for the text size on screen: larger in phone view, 1 otherwise. */
    public static float fontScale(boolean phone) {
        return phone ? FONT_SCALE : 1f;
    }
}
