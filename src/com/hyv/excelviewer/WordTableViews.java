package com.hyv.excelviewer;

import java.util.List;

/**
 * The widths a Word table's cells get. One builder for the app and for the harness, so the row the phone draws is the
 * row a test measures rather than a copy of it.
 *
 * <p>The widths come from the file's own twips, shared out over the page's text column, then each column raised to the
 * width of the widest word it holds so a cell never cuts its own text. A cell that spans several grid columns takes the
 * sum of the columns it spans. Every width is in dp; the caller turns it into pixels once.
 */
public final class WordTableViews {

    /** The narrowest a column may be, in dp. */
    public static final int MIN_COL_DP = 40;

    private WordTableViews() {
    }

    /** Measures one word, so the floors are the phone's own text measurement. */
    public interface Measurer {
        float width(String word);
    }

    /**
     * The width of each of a table's grid columns in dp: the file's own proportions shared out over the text column,
     * with no column narrower than the longest word it holds.
     *
     * @param twips the file's grid columns in twips, or null when it gives none
     * @param cols  how many columns the table has
     * @param contentDp the page's text column in dp at the view's zoom
     * @param pad   the cell's side inset, in dp
     */
    public static int[] columns(List<List<String>> rows, List<Integer> twips, int cols, int contentDp, Measurer m,
            int pad) {
        int[] base = base(twips, cols, contentDp);
        if (rows == null || cols <= 0 || m == null) return base;
        int[] floors = new int[cols];
        for (int c = 0; c < cols; c++) {
            float widest = 0;
            for (List<String> r : rows) {
                if (r == null || c >= r.size() || r.get(c) == null) continue;
                for (String word : r.get(c).split("[\\s\\u00A0]+")) {
                    if (word.isEmpty()) continue;
                    widest = Math.max(widest, m.width(word));
                }
            }
            if (widest > 0) floors[c] = Math.min(contentDp, Math.round(widest) + pad);
        }
        return WordLayout.fitColumns(base, floors, contentDp);
    }

    /** Column widths in dp from the widths the file gives in twips, with no column under the minimum. */
    public static int[] base(List<Integer> twips, int cols, int contentDp) {
        int[] tw = null;
        if (twips != null && !twips.isEmpty()) {
            tw = new int[twips.size()];
            for (int i = 0; i < tw.length; i++) tw[i] = twips.get(i);
        }
        return WordLayout.columnDp(tw, contentDp, MIN_COL_DP, cols);
    }

    /**
     * The width of each cell of one row in dp, in the order the row holds its cells: the sum of the grid columns a cell
     * spans when the spans match the row, else one column per cell.
     */
    public static int[] rowWidths(int[] columns, List<Integer> spans, int cells) {
        if (columns == null || columns.length == 0) return new int[0];
        if (spans != null && spans.size() == cells) {
            return WordLayout.spannedDp(columns, spans, MIN_COL_DP);
        }
        int[] out = new int[cells];
        for (int i = 0; i < cells; i++) out[i] = columns[Math.min(i, columns.length - 1)];
        return out;
    }

    /**
     * The same rule in the pixels the row is actually laid out in: each cell's dp becomes a whole number of pixels, so
     * a row of dp widths that fits the column in dp can still measure a pixel or two wider than the column in pixels.
     */
    public static int[] fitToColumnPx(int[] widths, int columnDp, float density) {
        if (widths == null || widths.length == 0 || columnDp <= 0) return widths;
        float d = density > 0 ? density : 1f;
        int limitPx = Math.max(1, (int) Math.floor(columnDp * d));
        int[] out = widths.clone();
        int guard = 0;
        while (pxSum(out, d) > limitPx && guard++ < 10000) {
            int widest = 0;
            for (int i = 1; i < out.length; i++) if (out[i] > out[widest]) widest = i;
            if (out[widest] <= 1) break;
            out[widest]--;
        }
        return out;
    }

    private static int pxSum(int[] widthsDp, float density) {
        int sum = 0;
        for (int w : widthsDp) sum += Math.round(w * density);
        return sum;
    }

    /** The total width of a row in dp, the number the row's box measures. */
    public static int rowDp(int[] widths) {
        int sum = 0;
        if (widths != null) for (int w : widths) sum += w;
        return sum;
    }
}
