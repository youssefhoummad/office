package com.hyv.excelviewer;

/**
 * Size rules that make the screen fit common phones: the touch size of buttons, and the height of the tools panel
 * in portrait and in landscape. Pure numbers, so the host tests can check them without an Android device.
 */
public final class PhoneFit {
    private PhoneFit() {
    }

    /** The smallest touch target, in dp, for buttons and icons the member taps. */
    public static final int TOUCH_DP = 48;

    /** The tools panel is never shorter than this, in dp, so its heading and one row of icons fit in landscape. */
    public static final int PANEL_MIN_DP = 260;

    /** The tools panel never covers more than this share of the screen height, in percent. */
    public static final int PANEL_MAX_PERCENT = 90;

    /** The touch target in pixels for a screen density. */
    public static int touchPx(float density) {
        return Math.round(TOUCH_DP * density);
    }

    /**
     * The height of the tools panel in pixels: the share of the screen from ToolsPanel, but at least PANEL_MIN_DP
     * (so landscape phones still show a usable panel) and at most PANEL_MAX_PERCENT of the screen.
     */
    public static int panelHeightPx(int screenHeightPx, float density) {
        int share = ToolsPanel.heightPx(screenHeightPx);
        int least = Math.round(PANEL_MIN_DP * density);
        int most = screenHeightPx * PANEL_MAX_PERCENT / 100;
        if (share < least) share = least;
        // On a very short screen the minimum cannot fit under the maximum: the maximum wins.
        if (share > most) share = most;
        return share;
    }
}
