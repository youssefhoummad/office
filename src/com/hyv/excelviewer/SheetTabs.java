package com.hyv.excelviewer;

/**
 * The sheet tabs under the top bar: which tab is the shown sheet, the look of a selected and a plain tab, and the
 * sheet a step to the next one lands on. Pure logic, so it can be checked on the host JVM. The screen builds its
 * tab views from these values.
 */
public final class SheetTabs {

    /** Height of one tab row in dp: a thin strip, the name and a marker line under it. */
    public static final int HEIGHT_DP = 34;
    /** Thickness of the marker line under the selected tab, in dp. */
    public static final int MARK_DP = 3;

    private static final int TEXT_SELECTED = 0xFF1B5E20;
    private static final int TEXT_PLAIN = 0xFF666666;
    private static final int MARK_ON = 0xFF2E7D32;
    private static final int MARK_OFF = 0x00000000;

    private SheetTabs() {}

    /** True for the tab that is the shown sheet. */
    public static boolean isSelected(int tab, int shown) {
        return tab == shown;
    }

    /** The text colour of a tab: dark green for the shown sheet, grey for the others. */
    public static int textColour(boolean selected) {
        return selected ? TEXT_SELECTED : TEXT_PLAIN;
    }

    /** The marker line under a tab: green under the shown sheet, none under the others. */
    public static int markColour(boolean selected) {
        return selected ? MARK_ON : MARK_OFF;
    }

    /** The index of the sheet after the current one, wrapping to the first; -1 when there are no sheets. */
    public static int next(int current, int count) {
        if (count < 1) return -1;
        return (current + 1) % count;
    }

    /** The index a request lands on: the index itself when it is a sheet, otherwise -1. */
    public static int valid(int idx, int count) {
        return idx >= 0 && idx < count ? idx : -1;
    }
}
