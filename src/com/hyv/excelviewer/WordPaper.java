package com.hyv.excelviewer;

/**
 * The page colours the member can pick for a Word file, and whether the text on a colour needs to be light. The pick
 * replaces the file's own page colour; no pick keeps the file's. Pure logic, so the host tests check it without a phone.
 */
public final class WordPaper {
    private WordPaper() {
    }

    /** Light orange, light blue, grey and black: the four colours of the View tab, as ARGB. */
    public static final int PEACH = 0xFFFFCC99;
    public static final int BLUE = 0xFF99CCFF;
    public static final int GREY = 0xFF808080;
    public static final int BLACK = 0xFF000000;

    /** Text colour on a dark page: a light grey, close to white and easy on the eye. */
    public static final int LIGHT_TEXT = 0xFFF2F2F2;

    /** Text colour on a light page: the same dark ink the rest of the app uses. */
    public static final int DARK_TEXT = 0xFF222222;

    /** Perceived brightness of a colour from 0 (black) to 1 (white), ignoring the alpha. */
    public static double brightness(int argb) {
        int r = (argb >> 16) & 0xFF;
        int g = (argb >> 8) & 0xFF;
        int b = argb & 0xFF;
        return (0.299 * r + 0.587 * g + 0.114 * b) / 255.0;
    }

    /** True when text on this page colour should be light: the page is dark, such as grey or black. */
    public static boolean lightText(int argb) {
        return brightness(argb) < 0.6;
    }

    /** The text colour for a page of this colour. */
    public static int textOn(int argb) {
        return lightText(argb) ? LIGHT_TEXT : DARK_TEXT;
    }
}
