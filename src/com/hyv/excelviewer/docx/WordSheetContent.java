package com.hyv.excelviewer.docx;

import java.util.ArrayList;
import java.util.List;

/**
 * What one sheet of the Word view shows: the page it is, the blocks on that page, and the pictures it holds.
 *
 * This is the decision a view holder makes, with no Android type in it, so the decision can be tested without a screen.
 * The holder that draws asks this class what to show and then draws it; it never keeps a page of its own, so a holder
 * that is recycled for another page cannot show the page it had before.
 */
public final class WordSheetContent {
    /** The page this sheet shows, counted from one. */
    public final int page;
    /** The blocks on the page, in reading order. */
    public final int[] blocks;
    /** The pictures the page holds, by their key in the document. */
    public final String[] pictures;

    private WordSheetContent(int page, int[] blocks, String[] pictures) {
        this.page = page;
        this.blocks = blocks;
        this.pictures = pictures;
    }

    /** The content of a page: its blocks from the pagination, its pictures from the parts the page keeps. */
    public static WordSheetContent of(int page, int[] blocks, String[] pictures) {
        return new WordSheetContent(page, blocks == null ? new int[0] : blocks.clone(),
                pictures == null ? new String[0] : pictures.clone());
    }

    /** The page a block falls on, from the pagination's own page array (one entry per block, plus the total). */
    public static int pageOf(int[] pages, int block) {
        if (pages == null || block < 0 || block + 1 >= pages.length) return 0;
        return pages[block];
    }

    /** The blocks a page shows, in order and without a repeat, from the pagination's segments. */
    public static int[] blocksOf(List<List<int[]>> segs, int page) {
        if (segs == null || page < 1 || page > segs.size()) return new int[0];
        List<int[]> seg = segs.get(page - 1);
        if (seg == null || seg.isEmpty()) return new int[0];
        List<Integer> out = new ArrayList<Integer>();
        for (int[] s : seg) {
            if (s == null || s.length == 0) continue;
            if (!out.contains(s[0])) out.add(s[0]);
        }
        int[] blocks = new int[out.size()];
        for (int i = 0; i < blocks.length; i++) blocks[i] = out.get(i);
        return blocks;
    }

    /**
     * The sheet a band refers to: the page whose box the band touches, or the page nearest the middle of the band when
     * it touches none. A band that is not known yet refers to the first page, never to nothing.
     */
    public static int sheetAt(float top, float bottom, int[] tops, int[] bottoms) {
        int n = tops == null ? 0 : tops.length;
        if (n == 0) return 1;
        if (Float.isNaN(top) || Float.isNaN(bottom)) return 1;
        float middle = (top + bottom) / 2f;
        int best = 0;
        float bestGap = Float.MAX_VALUE;
        for (int i = 0; i < n; i++) {
            if (bottoms[i] >= top && tops[i] <= bottom) {
                // The page under the middle of the band wins, so a band that touches two pages picks the one being read.
                float gap = middle < tops[i] ? tops[i] - middle : (middle > bottoms[i] ? middle - bottoms[i] : 0f);
                if (gap < bestGap) {
                    bestGap = gap;
                    best = i;
                }
            }
        }
        if (bestGap == Float.MAX_VALUE) {
            for (int i = 0; i < n; i++) {
                float gap = middle < tops[i] ? tops[i] - middle : (middle > bottoms[i] ? middle - bottoms[i] : 0f);
                if (gap < bestGap) {
                    bestGap = gap;
                    best = i;
                }
            }
        }
        return best + 1;
    }
}
