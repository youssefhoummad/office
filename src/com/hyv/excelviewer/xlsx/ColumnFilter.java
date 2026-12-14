package com.hyv.excelviewer.xlsx;

import java.util.ArrayList;
import java.util.Arrays;
import java.util.HashSet;
import java.util.List;
import java.util.Set;

/**
 * A simple filter on one column. The first row of the sheet is the header and always stays on screen; a data row
 * stays only when its cell in the column shows the chosen text. It reads the sheet and changes nothing in it, so the
 * file is never written. Rows are the grid's row numbers, 0-based, as in the rest of the workbook. Pure Java, so the
 * host tests can check it.
 */
public final class ColumnFilter {

    private ColumnFilter() {}

    /** The header row: the first row of the sheet. It is never hidden by the filter. */
    public static final int HEADER_ROW = 0;

    /** Most distinct values offered for one column; a column with more shows only the first of them. */
    public static final int MAX_VALUES = 300;

    /** The text a cell shows in the grid, trimmed; blank for an empty cell. */
    public static String shownText(Workbook wb, Workbook.Cell cell) {
        if (wb == null || cell == null) return "";
        return wb.displayText(cell).trim();
    }

    /** The name of a column for the lists: the text of its header cell, or the column letter when the header is blank. */
    public static String headerName(Workbook wb, Workbook.Sheet sh, int col) {
        String h = sh == null ? "" : shownText(wb, sh.cell(HEADER_ROW, col));
        return h.isEmpty() ? "عمود " + Workbook.colName(col) : h;
    }

    /** The columns the filter can use: every column up to the last used one that is shown. */
    public static List<Integer> columns(Workbook.Sheet sh) {
        List<Integer> out = new ArrayList<>();
        if (sh == null) return out;
        for (int c = 0; c <= sh.maxCol; c++) if (!sh.isColHidden(c)) out.add(c);
        return out;
    }

    /**
     * The distinct texts under the header in one column, in the order they first appear from the top. Blank cells are
     * left out, so a blank row can never be picked; at most MAX_VALUES are returned.
     */
    public static List<String> values(Workbook wb, Workbook.Sheet sh, int col) {
        List<String> out = new ArrayList<>();
        if (wb == null || sh == null) return out;
        Set<String> seen = new HashSet<>();
        for (Workbook.Cell cell : dataCells(sh, col)) {
            String t = shownText(wb, cell);
            if (t.isEmpty() || !seen.add(t)) continue;
            out.add(t);
            if (out.size() >= MAX_VALUES) break;
        }
        return out;
    }

    /**
     * Which rows are hidden by the filter, indexed by row, for a grid of rows rows. A null value means no filter: no
     * row is hidden here. With a value, every row is hidden except the header and the data rows whose cell in column
     * col shows exactly that text (both sides trimmed).
     */
    public static boolean[] hiddenRows(Workbook wb, Workbook.Sheet sh, int col, String value, int rows) {
        int n = Math.max(rows, 0);
        boolean[] hidden = new boolean[n];
        if (value == null) return hidden;
        Arrays.fill(hidden, true);
        if (n > HEADER_ROW) hidden[HEADER_ROW] = false;
        if (wb == null || sh == null) return hidden;
        String want = value.trim();
        for (Workbook.Cell cell : dataCells(sh, col)) {
            if (cell.row >= n) continue;
            if (shownText(wb, cell).equals(want)) hidden[cell.row] = false;
        }
        return hidden;
    }

    /** How many data rows (below the header) are not hidden, given the hidden flags of the grid's rows. */
    public static int countShownDataRows(boolean[] hidden) {
        if (hidden == null) return 0;
        int n = 0;
        for (int r = HEADER_ROW + 1; r < hidden.length; r++) if (!hidden[r]) n++;
        return n;
    }

    /** The cells of one column below the header, in row order. */
    static List<Workbook.Cell> dataCells(Workbook.Sheet sh, int col) {
        List<Workbook.Cell> cells = new ArrayList<>();
        for (Workbook.Cell cell : sh.cells.values()) {
            if (cell.col == col && cell.row > HEADER_ROW) cells.add(cell);
        }
        cells.sort((a, b) -> Integer.compare(a.row, b.row));
        return cells;
    }
}
