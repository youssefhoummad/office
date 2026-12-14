package com.hyv.excelviewer;

import java.util.ArrayList;
import java.util.List;

/**
 * The sums behind the page view of a Word file: where the pages start, how wide table columns are on the phone, and how
 * big a picture is. Sizes come in twips (1/20 of a point) and EMU (12700 per point) and go out in dp, which is one
 * point on the phone. Pure logic, so the host tests check it without an Android device.
 */
public final class WordLayout {
    private WordLayout() {
    }

    /** EMU per point. */
    public static final long EMU_PER_POINT = 12700L;

    /** The most pages a file gets from its page breaks, so a file with many breaks stays light. */
    public static final int MAX_PAGES = 2000;

    /** A twip value in dp, rounded and kept in a range. */
    public static int twipsToDp(int twips, int minDp, int maxDp) {
        long dp = Math.round(twips / 20.0);
        return (int) Math.max(minDp, Math.min(maxDp, dp));
    }

    /**
     * The start index of each page. A page starts at block 0 and at every block that begins a new page. Empty when
     * there are no blocks. The count is kept to MAX_PAGES: the last page takes the rest.
     */
    public static List<int[]> pageRanges(boolean[] breakBefore) {
        List<int[]> out = new ArrayList<>();
        int n = breakBefore == null ? 0 : breakBefore.length;
        if (n == 0) return out;
        int start = 0;
        for (int i = 1; i < n; i++) {
            if (breakBefore[i] && out.size() < MAX_PAGES - 1) {
                out.add(new int[] {start, i});
                start = i;
            }
        }
        out.add(new int[] {start, n});
        return out;
    }

    /**
     * The scale for the phone's text column to show the file's text column: the text and the page heights shrink by
     * it, so a page holds the same words on a line and the same lines as Word. Never above 1 (the phone never grows
     * the file's text) and never below 0.4, so a very wide page stays readable. Bad sizes give 1.
     */
    public static float columnZoom(double phoneColumnDp, double fileColumnDp) {
        if (!(phoneColumnDp > 0) || !(fileColumnDp > 0) || phoneColumnDp >= fileColumnDp) return 1f;
        return (float) Math.max(0.4, phoneColumnDp / fileColumnDp);
    }

    /**
     * A length in the file's points as px on the screen at a zoom: points x zoom x density, never below one pixel.
     */
    public static int pageBoxPx(double pt, float zoom, float density) {
        double px = pt * (zoom > 0 ? zoom : 1f) * (density > 0 ? density : 1f);
        if (!(px > 1)) return 1;
        return (int) Math.round(px);
    }

    /** A size measured at the fit, as the box it needs at the pinch: size x zoom, never below one pixel. */
    public static int scaledBoxPx(int fitPx, float zoom) {
        double px = fitPx * (zoom > 0 ? zoom : 1f);
        if (!(px > 1)) return 1;
        return (int) Math.round(px);
    }

    /**
     * A page's text column in dp at the view's zoom: the file's own column in points times the zoom. At the fit zoom
     * this is the phone's column, and above it the column grows with the text, so a line keeps its words.
     */
    public static int columnDp(double fileColumnDp, float zoom) {
        float z = zoom > 0 ? zoom : 1f;
        return Math.max(40, (int) Math.round(fileColumnDp * z));
    }

    /**
     * The height of a page's text area in dp: the page height less its top and bottom margins, both in twips. Never
     * below 1, so a broken size cannot stop the layout.
     */
    public static double textHeightDp(int heightTw, int topTw, int bottomTw) {
        return Math.max(1, heightTw - topTw - bottomTw) / 20.0;
    }

    /**
     * Where each block lands when the blocks flow on pages of pageHeightDp. A block that does not fit on the rest of the
     * page starts the next one, so a page holds whole blocks up to its height; a block taller than a page runs on over
     * the pages it needs. A page break before a block starts a new page (when the page has anything on it). Returns the
     * page (from 1) of each block's top, and the page count last: the array is one longer than the blocks. Always at
     * least one page, never more than MAX_PAGES.
     */
    public static int[] blockPages(double[] heightsDp, boolean[] breakBefore, double pageHeightDp) {
        int n = heightsDp == null ? 0 : heightsDp.length;
        int[] out = new int[n + 1];
        if (!(pageHeightDp > 0)) {
            java.util.Arrays.fill(out, 1);
            return out;
        }
        int pages = 1;
        double used = 0;
        for (int i = 0; i < n; i++) {
            double h = heightsDp[i] > 0 ? heightsDp[i] : 0;
            if (breakBefore != null && i < breakBefore.length && breakBefore[i] && used > 0 && pages < MAX_PAGES) {
                pages++;
                used = 0;
            }
            if (used > 0 && used + h > pageHeightDp && pages < MAX_PAGES) {
                pages++;
                used = 0;
            }
            out[i] = pages;
            // A block taller than the rest of its page runs on to the next one, as far as it goes.
            double rest = h;
            while (rest > pageHeightDp - used && pages < MAX_PAGES) {
                rest -= pageHeightDp - used;
                pages++;
                used = 0;
            }
            used = Math.min(pageHeightDp, used + rest);
        }
        out[n] = Math.min(pages, MAX_PAGES);
        return out;
    }

    /**
     * The blocks of each page as [start, end) ranges, from the page of each block that blockPages gives. A page with no
     * block top on it gives no range.
     */
    public static List<int[]> pageRangesOf(int[] pages) {
        List<int[]> out = new ArrayList<>();
        int n = pages == null ? 0 : pages.length - 1;
        if (n <= 0) return out;
        int start = 0;
        for (int i = 1; i <= n; i++) {
            if (i == n || pages[i] != pages[start]) {
                out.add(new int[] {start, i});
                start = i;
            }
        }
        return out;
    }

    /** The page count of the blocks, as blockPages gives it. */
    public static int pageCount(double[] heightsDp, boolean[] breakBefore, double pageHeightDp) {
        int[] pages = blockPages(heightsDp, breakBefore, pageHeightDp);
        return pages[pages.length - 1];
    }

    /**
     * The width of each table column in dp, scaled so the table fills the width of the page when it can. A column never
     * gets less than minDp. Empty widths give equal columns. The sum can be more than the width when the minimum
     * columns do not fit: then the table scrolls sideways.
     */
    public static int[] columnDp(int[] twips, int widthDp, int minDp, int columns) {
        int n = Math.max(0, columns);
        int[] out = new int[n];
        if (n == 0) return out;
        boolean usable = twips != null && twips.length >= n;
        if (usable) {
            for (int i = 0; i < n; i++) {
                if (twips[i] <= 0) {
                    usable = false;
                    break;
                }
            }
        }
        if (!usable) {
            int each = Math.max(minDp, widthDp / n);
            for (int i = 0; i < n; i++) out[i] = each;
            return out;
        }
        long sum = 0;
        for (int i = 0; i < n; i++) {
            out[i] = twipsToDp(twips[i], minDp, Integer.MAX_VALUE);
            sum += out[i];
        }
        if (sum <= 0) return out;
        for (int i = 0; i < n; i++) {
            out[i] = (int) Math.max(minDp, Math.round(out[i] * (double) widthDp / sum));
        }
        return out;
    }

    /**
     * Column widths that keep every column at least as wide as the widest word it holds, then share what is left in the
     * file's own proportions. When the floors alone do not fit, they win: the table scrolls sideways rather than cutting
     * the words inside its cells.
     */
    public static int[] fitColumns(int[] base, int[] floors, int widthDp) {
        if (base == null || base.length == 0) return new int[0];
        int n = base.length;
        int[] out = new int[n];
        int floorSum = 0;
        for (int i = 0; i < n; i++) {
            int f = floors != null && i < floors.length ? Math.max(0, floors[i]) : 0;
            floorSum += f;
        }
        if (floorSum >= widthDp) {
            for (int i = 0; i < n; i++) {
                int f = floors != null && i < floors.length ? Math.max(0, floors[i]) : 0;
                out[i] = Math.max(base[i], f);
            }
            return out;
        }
        int above = 0;
        for (int i = 0; i < n; i++) {
            int f = floors != null && i < floors.length ? Math.max(0, floors[i]) : 0;
            if (base[i] > f) above += base[i] - f;
        }
        int room = widthDp - floorSum;
        for (int i = 0; i < n; i++) {
            int f = floors != null && i < floors.length ? Math.max(0, floors[i]) : 0;
            int extra = Math.max(0, base[i] - f);
            out[i] = f + (above <= 0 ? room / n : (int) Math.round(extra * (double) room / above));
        }
        return out;
    }

    /**
     * True when the spans fit the rows: one list of spans per row, one span per cell of the row, each span at least 1.
     * Only then can the table be drawn with merged cells. Otherwise the caller shows one column per cell.
     */
    public static boolean spansFit(List<? extends List<?>> rows, List<? extends List<Integer>> spans) {
        if (rows == null || spans == null || rows.size() != spans.size()) return false;
        for (int r = 0; r < rows.size(); r++) {
            List<?> cells = rows.get(r);
            List<Integer> sp = spans.get(r);
            if (cells == null || sp == null || cells.size() != sp.size()) return false;
            for (Integer s : sp) {
                if (s == null || s < 1) return false;
            }
        }
        return true;
    }

    /** The number of grid columns of a table: the largest sum of the spans of one row. Call only when spansFit holds. */
    public static int gridColumns(List<List<Integer>> spans) {
        int max = 0;
        for (List<Integer> row : spans) {
            int sum = 0;
            for (int s : row) sum += s;
            max = Math.max(max, sum);
        }
        return max;
    }

    /**
     * The width in dp of each cell of one row: a cell is as wide as the grid columns it spans, so a merged cell is one
     * wide cell. Grid columns past the end of the grid count as minDp. Never less than minDp.
     */
    public static int[] spannedDp(int[] gridDp, List<Integer> spans, int minDp) {
        int[] out = new int[spans.size()];
        int start = 0;
        for (int k = 0; k < out.length; k++) {
            int span = Math.max(1, spans.get(k));
            long sum = 0;
            for (int g = start; g < start + span; g++) {
                sum += gridDp != null && g < gridDp.length ? gridDp[g] : minDp;
            }
            out[k] = (int) Math.max(minDp, Math.min(Integer.MAX_VALUE, sum));
            start += span;
        }
        return out;
    }

    /**
     * The size of a picture in dp, scaled down so it fits the width and height, never scaled up. Null when the file
     * gives no size, so the caller uses the picture as it is.
     */
    public static int[] pictureDp(long cxEmu, long cyEmu, int maxWidthDp, int maxHeightDp) {
        if (cxEmu <= 0 || cyEmu <= 0 || maxWidthDp <= 0 || maxHeightDp <= 0) return null;
        double w = cxEmu / (double) EMU_PER_POINT;
        double h = cyEmu / (double) EMU_PER_POINT;
        double scale = Math.min(1.0, Math.min(maxWidthDp / w, maxHeightDp / h));
        return new int[] {(int) Math.max(1, Math.round(w * scale)), (int) Math.max(1, Math.round(h * scale))};
    }
}
