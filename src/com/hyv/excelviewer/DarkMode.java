package com.hyv.excelviewer;

/**
 * The dark look of the app's own screens: which light colour becomes which dark one, the choice between the two looks,
 * and the contrast rules that keep text and selections readable. Pure logic, so it is checked on the host.
 * The file itself is never changed; cell text is only re-coloured on screen.
 */
public final class DarkMode {

    /** The settings file and the key that holds the member's pick. No value means the phone's own setting is followed. */
    public static final String PREFS = "settings";
    public static final String KEY = "dark_mode";
    public static final String ON = "on", OFF = "off";

    /** WCAG contrast a text colour must reach against its background. */
    public static final double MIN_TEXT_CONTRAST = 4.5;

    // Light colour, then its dark partner. A colour that is not listed keeps its value in both looks.
    private static final int[][] PAIRS = {
            // Surfaces: the page, the panel, the boxes and the lines.
            {0xFFFFFFFF, 0xFF121212},
            {0xFFF3F3F3, 0xFF1E1E1E},
            {0xFFF1F3F4, 0xFF2A2A2A},
            {0xFFEFEFEF, 0xFF1A1A1A},
            {0xFFEEEEEE, 0xFF2C2C2C},
            {0xFFE6E6E6, 0xFF333333},
            {0xFFDDDDDD, 0xFF3A3A3A},
            {0xFFD9D9D9, 0xFF3A3A3A},
            {0xFFD0D0D0, 0xFF4A4A4A},
            {0xFFBDBDBD, 0xFF6E6E6E},
            {0xFFE8F5E9, 0xFF1E3A24},
            // Text and icons.
            {0xFF222222, 0xFFEEEEEE},
            {0xFF444444, 0xFFD0D0D0},
            {0xFF666666, 0xFFB8B8B8},
            {0xFFA0A0A0, 0xFF9A9A9A},
            {0xFFB5B5B5, 0xFF7A7A7A},
            {0xFF2E7D32, 0xFF81C784},
            {0xFF217346, 0xFF81C784},
            {0xFF1B5E20, 0xFFA5D6A7},
            // The selection blue and its light tints over the rows and columns.
            {0xFF1A73E8, 0xFF8AB4F8},
            {0x1A1A73E8, 0x1A8AB4F8},
            {0x221A73E8, 0x228AB4F8},
            {0x331A73E8, 0x338AB4F8},
    };

    private DarkMode() {
    }

    /** The colour to use for a light colour: its dark partner in the dark look, the same colour otherwise. */
    public static int tone(int light, boolean dark) {
        if (!dark) return light;
        for (int[] p : PAIRS) {
            if (p[0] == light) return p[1];
        }
        return light;
    }

    /** True when the member's saved pick is missing or not one of the two values, so the phone's setting decides. */
    public static boolean followsSystem(String saved) {
        return !ON.equals(saved) && !OFF.equals(saved);
    }

    /** The look to show: the member's pick when there is one, otherwise the phone's own night setting. */
    public static boolean decide(String saved, boolean systemDark) {
        if (ON.equals(saved)) return true;
        if (OFF.equals(saved)) return false;
        return systemDark;
    }

    /** The value to save for a switch that is now on or off. */
    public static String stored(boolean dark) {
        return dark ? ON : OFF;
    }

    /** Number of colour pairs in the table. */
    public static int pairCount() {
        return PAIRS.length;
    }

    /** The light colour of pair i (for the tests). */
    public static int lightAt(int i) {
        return PAIRS[i][0];
    }

    /** The dark colour of pair i (for the tests). */
    public static int darkAt(int i) {
        return PAIRS[i][1];
    }

    /** Relative luminance of an ARGB colour, from 0 (black) to 1 (white), as WCAG defines it. */
    public static double luminance(int argb) {
        return 0.2126 * channel((argb >> 16) & 0xFF) + 0.7152 * channel((argb >> 8) & 0xFF) + 0.0722 * channel(argb & 0xFF);
    }

    private static double channel(int v) {
        double c = v / 255.0;
        return c <= 0.03928 ? c / 12.92 : Math.pow((c + 0.055) / 1.055, 2.4);
    }

    /** Contrast ratio between two colours, from 1 (none) to 21 (black on white). Order does not matter. */
    public static double contrast(int a, int b) {
        double la = luminance(a), lb = luminance(b);
        double hi = Math.max(la, lb), lo = Math.min(la, lb);
        return (hi + 0.05) / (lo + 0.05);
    }

    /**
     * True when a fill is the paper itself rather than a colour of its own: no fill, a see-through one, or a white so
     * near the paper's own that it reads as "no colour" - which is how a file says a cell has no background.
     */
    public static boolean isPaperFill(int fill) {
        if (fill == 0) return true;
        if ((fill >>> 24) == 0) return true;
        return luminance(fill) >= 0.90;
    }

    /**
     * The fill to draw for a cell in this look. In the dark look a paper-white fill becomes the dark paper, so a sheet
     * that carries white everywhere is not a white page with dark ink; every fill that carries a colour is kept as the
     * file says, and the light look keeps everything exactly as it is.
     */
    public static int fillFor(int fill, boolean dark) {
        if (!dark) return fill;
        if (fill == 0) return 0;
        if (isPaperFill(fill)) return tone(0xFFFFFFFF, true);
        return fill;
    }

    /**
     * The text colour to draw a cell with: the file's colour when it reads on the background, otherwise black or white,
     * whichever reads better. A text colour that the file gave is kept when it is already readable.
     */
    public static int readable(int text, int background) {
        if (contrast(text, background) >= MIN_TEXT_CONTRAST) return text;
        return contrast(0xFF000000, background) >= contrast(0xFFFFFFFF, background) ? 0xFF000000 : 0xFFFFFFFF;
    }
}
