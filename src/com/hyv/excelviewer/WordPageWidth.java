package com.hyv.excelviewer;

/**
 * The width a page's text is laid out at. It is the phone's own width, worked out once when the page is built, and it
 * has nothing to do with the zoom: the zoom is a scale on the finished page, so the width never changes with it. This
 * is the one place that decides it, so no measurement of a scaled view can ever become the page's width.
 */
public final class WordPageWidth {
    private WordPageWidth() {
    }

    /**
     * The width of the page at the fit, in px: the width of the view the page is shown in, or the screen when the view
     * has not been measured yet. Never zero, never anything scaled.
     */
    public static int fitWidthPx(int viewportPx, int screenPx) {
        int w = viewportPx > 0 ? viewportPx : screenPx;
        return Math.max(1, w);
    }

    /**
     * The width the text is laid out at, whatever the zoom is. The zoom is a scale on the finished page, so the text
     * width is the stored page width and nothing else: this is the rule the page build and the stacking both use.
     */
    public static int textWidthPx(int storedPageWidthPx, float zoom) {
        return Math.max(1, storedPageWidthPx);
    }

    /**
     * A page's width in px: the file's page at the view's zoom, times the phone's density. This is the paper, and the
     * text column inside it is this less the two side margins, so a table measured against the column and a paragraph
     * wrapped inside the page are measured against one number.
     */
    public static int pagePx(double pageWidthPt, float zoom, float density) {
        double dp = Math.round(Math.max(1.0, pageWidthPt) * (zoom > 0 ? zoom : 1f));
        return Math.max(1, (int) Math.round(dp * (density > 0 ? density : 1f)));
    }

    /** One side margin in dp at the zoom: the file's margin in points, as the page pads its text. */
    public static int marginDp(double marginPt, float zoom) {
        return Math.max(0, (int) Math.round(Math.max(0.0, marginPt) * (zoom > 0 ? zoom : 1f)));
    }

    /**
     * The text column in dp at the zoom: the file's page less its two side margins. Never below 60dp, the floor the
     * view keeps so a page with absurd margins still holds a line.
     */
    public static int columnDp(double pageWidthPt, double leftPt, double rightPt, float zoom) {
        // The page's own dp less the two margin dp, each rounded once, so the column and the page padding always add
        // back up to the page: rounding the column on its own left the three a pixel or three apart.
        int page = Math.max(1, (int) Math.round(Math.max(1.0, pageWidthPt) * (zoom > 0 ? zoom : 1f)));
        int column = page - marginDp(leftPt, zoom) - marginDp(rightPt, zoom);
        return Math.max(60, Math.max(1, column));
    }

    /** How many lines a text takes in a column of widthPx, one glyph taking glyphPx. A model of the re-wrap rule. */
    public static int lineCount(String text, int widthPx, int glyphPx) {
        if (text == null || text.isEmpty()) return 0;
        int perLine = Math.max(1, widthPx / Math.max(1, glyphPx));
        int lines = 0;
        for (String word : text.split(" ")) {
            if (word.isEmpty()) continue;
            lines++;
        }
        // A rough re-wrap: each line holds as many glyphs as the column allows.
        int glyphs = text.replace(" ", "").length();
        int wrap = Math.max(1, (glyphs + perLine - 1) / perLine);
        return Math.max(wrap, Math.min(lines, wrap + 1));
    }
}
