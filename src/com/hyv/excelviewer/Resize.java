package com.hyv.excelviewer;

/**
 * Column widths and row heights changed on the screen only: the limits, the fixed menu step, the drag rule and the
 * border touch zone. Pure numbers, so the host tests can check them without an Android device. The sizes are never
 * written to the file.
 */
public final class Resize {
    private Resize() {
    }

    /** The narrowest a column or row can be drawn, in screen pixels, so the border can still be grabbed. */
    public static final int MIN_PX = 24;

    /** The widest a column or row can be drawn, in screen pixels. */
    public static final int MAX_PX = 480;

    /** The widest column in characters, as the file format allows. */
    public static final double MAX_CHARS = 255;

    /** The tallest row in points, as the file format allows. */
    public static final double MAX_POINTS = 409;

    /** One menu step for a column, in characters. */
    public static final double STEP_CHARS = 2;

    /** One menu step for a row, in points. */
    public static final double STEP_POINTS = 6;

    /** Half the touch zone on each side of a border, in pixels: the zone is at least 48 dp across. */
    public static int halfTouchPx(float density) {
        return PhoneFit.touchPx(density) / 2;
    }

    /**
     * Keeps a size inside the limits. pxPerUnit is how many screen pixels one character (or point) is drawn at, so
     * the screen limits turn into limits on the size itself. The size is never below 1 and never above max.
     */
    public static double clamp(double value, double pxPerUnit, double max) {
        if (!(pxPerUnit > 0)) return Math.max(1, Math.min(max, value));
        double low = Math.max(1, MIN_PX / pxPerUnit);
        double high = Math.min(max, MAX_PX / pxPerUnit);
        if (high < low) return low;
        return Math.max(low, Math.min(high, value));
    }

    /**
     * The size after a border drag. The size scales with the finger: the drawn size ends at endPx (clamped to the
     * screen limits) and the file-unit size follows the same ratio it had when the drag began.
     */
    public static double dragged(double startValue, double startPx, double endPx, double max) {
        if (!(startValue > 0) || !(startPx > 0)) return startValue;
        double pxPerUnit = startPx / startValue;
        double px = Math.max(MIN_PX, Math.min(MAX_PX, endPx));
        return clamp(px / pxPerUnit, pxPerUnit, max);
    }

    /** The size after one menu step: wider when dir is positive, narrower when it is negative, kept within the limits. */
    public static double stepped(double value, int dir, double step, double max, double pxPerUnit) {
        return clamp(value + (dir > 0 ? step : -step), pxPerUnit, max);
    }

    /** True when a touch lands close enough to a border to grab it. */
    public static boolean nearBorder(float touch, float border, float halfTouch) {
        return Math.abs(touch - border) <= halfTouch;
    }

    /** True once a touch has moved far enough along the border's axis to be a drag rather than a tap. */
    public static boolean dragStarted(float delta, float slop) {
        return Math.abs(delta) > slop;
    }
}
