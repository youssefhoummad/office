package com.hyv.excelviewer;

/**
 * Which pages of a column of pages the band on screen covers. Pure arithmetic, so the rule that a band can never draw
 * nothing is checked by a test rather than by a phone.
 *
 * A band that covers no page at all selects the page nearest the middle of the band instead: a drawing filter is
 * allowed to be cheap, it is not allowed to leave the page blank.
 */
public final class PageBand {
    private PageBand() {
    }

    /** True when the band covers at least one page. A band that is not known yet covers everything. */
    public static boolean covers(int count, int[] tops, int[] bottoms, float top, float bottom) {
        if (Float.isNaN(top) || Float.isNaN(bottom)) return true;
        for (int i = 0; i < count; i++) {
            if (bottoms[i] >= top && tops[i] <= bottom) return true;
        }
        return false;
    }

    /**
     * The pages to draw: every page the band covers, or the single page nearest the middle of the band when it covers
     * none. Never empty while there is a page to draw.
     */
    /**
     * The most pages one frame may draw. A band that claims more than this is not a band over a page: it is a column
     * whose pages are not placed yet (every top still 0, so every page "covers" the band), and drawing them all is the
     * whole document in one frame, which is a hang. Past this many the frame draws the page nearest the band instead.
     */
    public static final int MAX_DRAWN = 8;

    public static int[] select(int count, int[] tops, int[] bottoms, float top, float bottom) {
        if (count <= 0) return new int[0];
        if (Float.isNaN(top) || Float.isNaN(bottom)) {
            int[] all = new int[count];
            for (int i = 0; i < count; i++) all[i] = i;
            return all;
        }
        int[] out = new int[count];
        int n = 0;
        for (int i = 0; i < count; i++) {
            if (bottoms[i] >= top && tops[i] <= bottom) out[n++] = i;
        }
        if (n > 0 && n <= MAX_DRAWN) {
            int[] exact = new int[n];
            System.arraycopy(out, 0, exact, 0, n);
            return exact;
        }
        float middle = (top + bottom) / 2f;
        int best = 0;
        float bestGap = Float.MAX_VALUE;
        for (int i = 0; i < count; i++) {
            float gap = middle < tops[i] ? tops[i] - middle : (middle > bottoms[i] ? middle - bottoms[i] : 0f);
            if (gap < bestGap) {
                bestGap = gap;
                best = i;
            }
        }
        return new int[]{best};
    }
}
