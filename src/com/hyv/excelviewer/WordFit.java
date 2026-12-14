package com.hyv.excelviewer;

/**
 * Fit to screen width for the Word view: when it is on, the side margins of each page sheet shrink to a small
 * space, so the text fills the phone's width. The file itself is not changed. Pure numbers, so the host tests
 * can check them without an Android device.
 */
public final class WordFit {
    private WordFit() {
    }

    /** The side space of a page sheet in fit mode, in dp. */
    public static final int SIDE_DP = 8;

    /** The side space of a page sheet in dp: the file's own margin, or the fit space when fit is on (never wider). */
    public static int sideDp(int fileSideDp, boolean fit) {
        return fit ? Math.min(fileSideDp, SIDE_DP) : fileSideDp;
    }
}
