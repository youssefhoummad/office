package com.hyv.excelviewer;

import com.hyv.excelviewer.xlsx.Workbook;
import java.util.ArrayList;
import java.util.List;

/**
 * The page plan for a PDF copy of one sheet: orientation, scale, which columns go on which pages and which rows.
 * Pure arithmetic in points (1/72 inch), so the host tests can check it; the drawing itself is in PdfExport.
 *
 * Rules: an A4 page is landscape when the columns are too wide for portrait at full size. The columns are scaled
 * to the page width when that keeps the text at least half size; otherwise the text stays at half size and the
 * columns go on several pages side by side. The first visible row is the header: it is drawn at the top of
 * every page. Pages are counted in column groups first, then rows, and capped at PAGE_CAP.
 */
public final class PdfPages {
    private PdfPages() {}

    public static final int PAGE_CAP = 200;
    /** A4 in points. */
    public static final float A4_SHORT = 595f, A4_LONG = 842f;
    /** Margin on every side of a page. The page number sits in the bottom margin. */
    public static final float MARGIN = 36f;
    /** Pixels to points for the column widths of the grid (96 pixels to the inch). */
    public static final float PX_TO_PT = 0.75f;
    /** The smallest scale at which the columns are fitted to the width; below it they are split over pages. */
    static final float MIN_FIT_SCALE = 0.5f;

    /** One page of the plan: which columns and which body rows it shows; the header row is always row 0 of the plan. */
    public static final class Plan {
        public final boolean landscape;
        public final float scale;
        public final float pageW, pageH;
        /** Column groups as [from, to) indexes into the visible columns, in order. */
        public final List<int[]> colGroups;
        /** Body row pages as [from, to) indexes into the visible rows; index 0 is the header and is not in these. */
        public final List<int[]> rowPages;
        /** Pages the whole sheet needs, before the cap. */
        public final int pageCount;
        /** Pages written: pageCount, at most PAGE_CAP. */
        public final int pagesWritten;
        /** True when the sheet needs more pages than PAGE_CAP, so the end of it is left out. */
        public final boolean cut;

        Plan(boolean landscape, float scale, float pageW, float pageH, List<int[]> colGroups, List<int[]> rowPages) {
            this.landscape = landscape;
            this.scale = scale;
            this.pageW = pageW;
            this.pageH = pageH;
            this.colGroups = colGroups;
            this.rowPages = rowPages;
            this.pageCount = colGroups.size() * rowPages.size();
            this.pagesWritten = Math.min(pageCount, PAGE_CAP);
            this.cut = pageCount > PAGE_CAP;
        }
    }

    /**
     * The plan for a sheet. colPts are the visible column widths in points at full size; rowPts the visible row
     * heights in points, the first one being the header row. Empty input gives a plan with no pages.
     */
    public static Plan plan(float[] colPts, float[] rowPts) {
        List<int[]> groups = new ArrayList<>();
        List<int[]> rowPages = new ArrayList<>();
        float total = 0;
        for (float w : colPts) total += w;
        if (colPts.length == 0 || rowPts.length == 0 || total <= 0) {
            return new Plan(false, 1f, A4_SHORT, A4_LONG, groups, rowPages);
        }
        boolean landscape;
        float scale;
        float printableW;
        boolean split = false;
        float portraitW = A4_SHORT - 2 * MARGIN;
        float landscapeW = A4_LONG - 2 * MARGIN;
        if (total <= portraitW) {
            landscape = false;
            scale = 1f;
            printableW = portraitW;
        } else {
            landscape = true;
            printableW = landscapeW;
            if (total <= landscapeW) {
                scale = 1f;
            } else if (landscapeW / total >= MIN_FIT_SCALE) {
                scale = landscapeW / total;
            } else {
                scale = MIN_FIT_SCALE;
                split = true;
            }
        }
        float pageW = landscape ? A4_LONG : A4_SHORT;
        float pageH = landscape ? A4_SHORT : A4_LONG;
        float printableH = pageH - 2 * MARGIN;

        if (!split) {
            groups.add(new int[]{0, colPts.length});
        } else {
            int from = 0;
            float acc = 0;
            for (int c = 0; c < colPts.length; c++) {
                float w = colPts[c] * scale;
                if (c > from && acc + w > printableW) {
                    groups.add(new int[]{from, c});
                    from = c;
                    acc = 0;
                }
                acc += w;
            }
            groups.add(new int[]{from, colPts.length});
        }

        int n = rowPts.length;
        if (n == 1) {
            rowPages.add(new int[]{1, 1});
        } else {
            float headerH = rowPts[0] * scale;
            int i = 1;
            while (i < n) {
                int from = i;
                float used = headerH + rowPts[i] * scale;
                i++;
                while (i < n && used + rowPts[i] * scale <= printableH) {
                    used += rowPts[i] * scale;
                    i++;
                }
                rowPages.add(new int[]{from, i});
            }
        }
        return new Plan(landscape, scale, pageW, pageH, groups, rowPages);
    }

    /**
     * The parts of one page, in plan order: {column from, column to, body row from, body row to}. Pages run through
     * the column groups in turn, each group through all its row pages. The header row is drawn on every page.
     */
    public static int[] pageAt(Plan p, int page) {
        int perGroup = p.rowPages.size();
        int[] col = p.colGroups.get(page / perGroup);
        int[] rows = p.rowPages.get(page % perGroup);
        return new int[]{col[0], col[1], rows[0], rows[1]};
    }

    /** The row drawn at the top of every page: the first visible row of the sheet. */
    public static final int HEADER_PLAN_ROW = 0;

    /** Column widths in points for the visible columns, from the sheet's own widths. */
    public static float[] colPoints(Workbook.Sheet sh, List<Integer> cols) {
        float[] out = new float[cols.size()];
        for (int i = 0; i < out.length; i++) {
            Double w = sh.colWidths.get(cols.get(i));
            double width = w != null ? w : sh.defaultColWidth;
            out[i] = Workbook.columnPixels(width) * PX_TO_PT;
        }
        return out;
    }

    /** Row heights in points for the visible rows, from the sheet's own heights. */
    public static float[] rowPoints(Workbook.Sheet sh, List<Integer> rows) {
        float[] out = new float[rows.size()];
        for (int i = 0; i < out.length; i++) {
            Double h = sh.rowHeights.get(rows.get(i));
            out[i] = (float) (h != null ? h : sh.defaultRowHeight);
        }
        return out;
    }

    /**
     * The default file name: the opened file's name without its ending, then the sheet name and the date,
     * as in Budget-ورقة-Sheet1-2026-12-08.pdf. Characters a file name cannot hold become dashes.
     */
    public static String defaultName(String openedName, String sheetName, String isoDate) {
        String file = ShareFile.shareName(openedName);
        String base = file.substring(0, file.length() - ".xlsx".length());
        String sheet = clean(sheetName == null ? "" : sheetName.trim());
        if (sheet.isEmpty()) sheet = "ورقة";
        return base + "-ورقة-" + sheet + "-" + isoDate + ".pdf";
    }

    private static String clean(String s) {
        StringBuilder sb = new StringBuilder();
        for (char c : s.toCharArray()) {
            boolean bad = c < 0x20 || "/\\:*?\"<>|".indexOf(c) >= 0;
            sb.append(bad ? '-' : c);
        }
        return sb.toString().trim();
    }
}
