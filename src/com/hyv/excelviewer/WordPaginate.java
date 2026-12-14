package com.hyv.excelviewer;

import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

/**
 * Where the blocks of a Word file fall on its pages. Pure arithmetic over the measured height of each block, so the
 * same file at the same page width always gives the same pages, and a test can run the pass a hundred times and see
 * that nothing moves.
 *
 * A block that runs past its page is split at its line ends through the {@link Splitter}, which the view supplies; a
 * block that cannot split runs on over the pages it needs.
 */
public final class WordPaginate {
    /** The block carries no break of its own. */
    public static final int BREAK_NONE = 0;
    /** The block carries a page break: the flow goes on on a new page after it. */
    public static final int BREAK_PAGE = 1;
    /** The block ends its section: Word ends a section on its own page, whatever is on it. */
    public static final int BREAK_SECTION = 2;

    /** The parts of a block that runs past its page: {block, fromChar, toChar}, in reading order. */
    public interface Splitter {
        /** Null when the block cannot split. */
        List<int[]> parts(int block, double topDp, double heightDp);

        /** Called when a block was split, with the height it was split at, so the next pass uses the same one. */
        void split(int block, double heightDp);
    }

    /** The pages a document's blocks fall on. */
    public static final class Result {
        /** The page of every block, 1-based, and one more entry holding the last page used. */
        public final int[] pages;
        /** The blocks of each page that has any, in reading order. */
        public final List<List<int[]>> segs;
        /** The parts of every block that was split. */
        public final Map<Integer, List<int[]>> splits;

        Result(int[] pages, List<List<int[]>> segs, Map<Integer, List<int[]>> splits) {
            this.pages = pages;
            this.segs = segs;
            this.splits = splits;
        }

        public int pageCount() {
            return pages[pages.length - 1];
        }
    }

    private WordPaginate() {
    }

    /**
     * True when the blocks from {@code from} on are nothing but bare marks up to the end of their section: no text, no
     * drawing, and the section break that ends it. A page break just before that has nothing to leave behind, because
     * the section break starts the new page on its own.
     */
    private static boolean restOfSectionIsMarks(int from, int n, boolean[] emptyMarks, int[] markBreak) {
        if (emptyMarks == null || markBreak == null) return false;
        for (int j = from; j < n; j++) {
            if (j >= emptyMarks.length || j >= markBreak.length || !emptyMarks[j]) return false;
            if (markBreak[j] == BREAK_SECTION) return true;
            if (markBreak[j] == BREAK_PAGE) return false;
        }
        return false;
    }

    /**
     * The pages of a document: heights in dp, a page break before a block, and whether a block has a place on the page
     * at all. A pass is a pure function of its inputs: the same heights give the same pages, every time.
     */
    public static Result paginate(double[] heights, boolean[] breaks, boolean[] present, double pageDp,
            Splitter splitter) {
        return paginate(heights, breaks, present, null, null, pageDp, splitter);
    }

    /**
     * The pages of a document, with the empty paragraph marks of the file laid out as Word lays them. A mark that
     * carries a break is put on the page the flow has reached, even when that page is full: it never takes a page of
     * its own, and the break it carries moves the flow on after it. Two page breaks with nothing between them are one
     * break; a section break always ends its page, so a section break and a page break in a row both stand.
     * {@code emptyMarks} is null, or one entry per block, true when the block is only its own mark and carries no
     * drawing of any kind; {@code markBreak} is null, or one entry per block holding the kind of break it carries
     * (BREAK_NONE, BREAK_PAGE, BREAK_SECTION). A page break is also dropped when the rest of its section is nothing but
     * those marks: the section break starts the new page anyway, so the page break would only make a page for marks.
     */
    public static Result paginate(double[] heights, boolean[] breaks, boolean[] present, boolean[] emptyMarks,
            int[] markBreak, double pageDp, Splitter splitter) {
        return paginate(heights, breaks, present, emptyMarks, markBreak, null, pageDp, splitter);
    }

    /**
     * The same pages, with the foot of each page reserved: {@code noteDp} is null, or one entry per block holding the
     * height the notes that block refers to need at the foot of the page it lands on. The reserve grows as the page
     * fills and starts again on the next page, so a page carrying a footnote breaks its text earlier by exactly the
     * room the footnote takes, which is what keeps the last line of the body off the footnote.
     */
    public static Result paginate(double[] heights, boolean[] breaks, boolean[] present, boolean[] emptyMarks,
            int[] markBreak, double[] noteDp, double pageDp, Splitter splitter) {
        int n = heights == null ? 0 : heights.length;
        int[] pages = new int[n + 1];
        Map<Integer, List<int[]>> splits = new HashMap<>();
        int page = 1;
        double used = 0;
        // The room the notes of the blocks already on this page take at its foot.
        double reserved = 0;
        for (int i = 0; i < n; i++) {
            double h = heights[i] > 0 ? heights[i] : 0;
            boolean mark = emptyMarks != null && i < emptyMarks.length && emptyMarks[i];
            int kind = mark && markBreak != null && i < markBreak.length ? markBreak[i] : BREAK_NONE;
            boolean ends = kind != BREAK_NONE;
            // Two page breaks with nothing between them are one break. A section break is not a page break with
            // extra decoration: it ends its section on its own page, so it always stands.
            boolean prevPage = i > 0 && markBreak != null && i - 1 < markBreak.length
                    && emptyMarks != null && i - 1 < emptyMarks.length && emptyMarks[i - 1]
                    && markBreak[i - 1] == BREAK_PAGE;
            if (breaks[i] && used > 0 && page < WordLayout.MAX_PAGES) {
                boolean collapse = kind == BREAK_PAGE && prevPage;
                boolean redundant = i > 0 && markBreak != null && i - 1 < markBreak.length
                        && markBreak[i - 1] == BREAK_PAGE && restOfSectionIsMarks(i, n, emptyMarks, markBreak);
                if (!collapse && !redundant) {
                    page++;
                    used = 0;
                    reserved = 0;
                }
            }
            double note = noteDp != null && i < noteDp.length && noteDp[i] > 0 ? noteDp[i] : 0;
            if (ends && used > 0 && page < WordLayout.MAX_PAGES) {
                pages[i] = page;
                reserved += note;
                used = Math.min(pageDp, used + h);
                continue;
            }
            if (used + h + reserved + note > pageDp && page < WordLayout.MAX_PAGES) {
                // A block that runs past the page keeps the lines that fit and goes on on the next page, as Word
                // breaks it; a block that cannot split starts the next page whole.
                List<int[]> parts = splitter.parts(i, used, h);
                if (parts == null && used > 0) {
                    page++;
                    used = 0;
                    reserved = 0;
                    parts = splitter.parts(i, 0, h);
                }
                if (parts != null) {
                    pages[i] = page;
                    splits.put(i, parts);
                    splitter.split(i, h);
                    page = Math.min(WordLayout.MAX_PAGES, page + parts.size() - 1);
                    used = Math.max(0, Math.min(pageDp, used + h - (parts.size() - 1) * pageDp));
                    reserved = used == 0 ? 0 : reserved + note;
                    continue;
                }
                pages[i] = page;
                // A block taller than the rest of its page that cannot split runs on over the pages it needs.
                double rest = h;
                while (rest > pageDp - used - reserved && page < WordLayout.MAX_PAGES) {
                    rest -= pageDp - used - reserved;
                    page++;
                    used = 0;
                    reserved = 0;
                }
                used = Math.min(pageDp, used + rest);
                reserved += note;
                continue;
            }
            pages[i] = page;
            reserved += note;
            used = Math.min(pageDp, used + h);
        }
        pages[n] = Math.min(page, WordLayout.MAX_PAGES);
        List<List<int[]>> segs = new ArrayList<>();
        for (int p = 1; p <= page; p++) segs.add(new ArrayList<>());
        for (int i = 0; i < n; i++) {
            if (!present[i] && !splits.containsKey(i)) continue;
            List<int[]> parts = splits.get(i);
            if (parts == null) {
                segs.get(pages[i] - 1).add(new int[] {i, 0, Integer.MAX_VALUE});
            } else {
                for (int k = 0; k < parts.size(); k++) {
                    int at = pages[i] + k - 1;
                    if (at >= 0 && at < segs.size()) segs.get(at).add(parts.get(k));
                }
            }
        }
        // A page the pass walked over but put no block on is not a page: the count of pages is the count of sheets
        // that carry something. Counting the running page instead is what let the page number grow past the sheets.
        int[] toSheet = new int[segs.size() + 1];
        List<List<int[]>> filled = new ArrayList<>();
        for (int p = 1; p <= segs.size(); p++) {
            List<int[]> sheet = segs.get(p - 1);
            if (sheet.isEmpty()) continue;
            filled.add(sheet);
            toSheet[p] = filled.size();
        }
        if (filled.isEmpty()) {
            filled.add(new ArrayList<int[]>());
            for (int p = 1; p < toSheet.length; p++) toSheet[p] = 1;
        }
        for (int i = 0; i < n; i++) {
            if (pages[i] >= 1 && pages[i] < toSheet.length) pages[i] = toSheet[pages[i]];
        }
        pages[n] = filled.size();
        return new Result(pages, filled, splits);
    }
}
