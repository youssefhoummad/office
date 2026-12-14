package com.hyv.excelviewer.xlsx;

import java.util.Locale;

/**
 * Finds the next or previous cell whose shown text contains the searched text, on one sheet. Cells are
 * ordered row by row, left to right in the sheet's order. The search wraps around at the ends of the sheet.
 * Hidden rows and columns are skipped. Pure Java, so it can be checked on the host JVM.
 */
public final class CellSearch {

    private CellSearch() {}

    /**
     * True when the shown text contains the query, ignoring letter case and the Arabic letter variants of
     * foldArabic. An empty query matches nothing.
     */
    public static boolean matches(String shown, String query) {
        if (shown == null || query == null || query.isEmpty()) return false;
        return foldArabic(shown.toLowerCase(Locale.ROOT)).contains(foldArabic(query.toLowerCase(Locale.ROOT)));
    }

    /**
     * The text with Arabic letter variants made alike, for matching only: alef with hamza or madda and alef
     * become alef, alef maksura becomes yeh, and teh marbuta becomes heh. The same length as the input.
     */
    public static String foldArabic(String s) {
        if (s == null) return null;
        StringBuilder sb = new StringBuilder(s.length());
        for (int i = 0; i < s.length(); i++) sb.append(foldChar(s.charAt(i)));
        return sb.toString();
    }

    /**
     * A regular expression that matches the query as typed, where each Arabic letter also matches its variants.
     * Used by the replace, so a word found by the search is the word replaced.
     */
    public static String variantPattern(String query) {
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < query.length(); i++) {
            char c = query.charAt(i);
            String group = variantGroup(c);
            if (group == null) sb.append(java.util.regex.Pattern.quote(String.valueOf(c)));
            else sb.append('[').append(group).append(']');
        }
        return sb.toString();
    }

    private static char foldChar(char c) {
        switch (c) {
            case 'أ': case 'إ': case 'آ': return 'ا';
            case 'ى': return 'ي';
            case 'ة': return 'ه';
            default:
                // Arabic-Indic and Persian digits match the normal digits, as the text is shown with normal digits.
                if (c >= '٠' && c <= '٩') return (char) ('0' + (c - '٠'));
                if (c >= '۰' && c <= '۹') return (char) ('0' + (c - '۰'));
                return c;
        }
    }

    private static String variantGroup(char c) {
        char f = foldChar(c);
        if (f >= '0' && f <= '9') return "" + f + (char) (0x0660 + (f - '0')) + (char) (0x06F0 + (f - '0'));
        switch (f) {
            case 'ا': return "اأإآ";
            case 'ي': return "يى";
            case 'ه': return "هة";
            default: return null;
        }
    }

    /**
     * The next match after the cell (fromRow, fromCol), 0-based, as {row, col}. Null when no cell matches.
     * When no match comes after it, the search wraps to the first match, which may be the cell itself.
     */
    public static int[] next(Workbook wb, Workbook.Sheet sh, int fromRow, int fromCol, String query) {
        return find(wb, sh, fromRow, fromCol, query, true);
    }

    /**
     * The previous match before the cell (fromRow, fromCol), 0-based, as {row, col}. Null when no cell matches.
     * When no match comes before it, the search wraps to the last match, which may be the cell itself.
     */
    public static int[] previous(Workbook wb, Workbook.Sheet sh, int fromRow, int fromCol, String query) {
        return find(wb, sh, fromRow, fromCol, query, false);
    }

    private static int[] find(Workbook wb, Workbook.Sheet sh, int fromRow, int fromCol, String query, boolean forward) {
        if (wb == null || sh == null || query == null || query.isEmpty()) return null;
        int[] nearest = null, wrapped = null;
        for (Workbook.Cell cell : sh.cells.values()) {
            int r = cell.row, c = cell.col;
            if (sh.isRowHidden(r) || sh.isColHidden(c)) continue;
            if (!matches(wb.displayText(cell), query)) continue;
            boolean after = r > fromRow || (r == fromRow && c > fromCol);
            boolean earlier = r < fromRow || (r == fromRow && c < fromCol);
            if (forward) {
                if (after && (nearest == null || before(r, c, nearest[0], nearest[1]))) nearest = new int[]{r, c};
                if (wrapped == null || before(r, c, wrapped[0], wrapped[1])) wrapped = new int[]{r, c};
            } else {
                if (earlier && (nearest == null || before(nearest[0], nearest[1], r, c))) nearest = new int[]{r, c};
                if (wrapped == null || before(wrapped[0], wrapped[1], r, c)) wrapped = new int[]{r, c};
            }
        }
        return nearest != null ? nearest : wrapped;
    }

    /** Row-major order: an earlier row first, then an earlier column. */
    private static boolean before(int r1, int c1, int r2, int c2) {
        return r1 < r2 || (r1 == r2 && c1 < c2);
    }
}
