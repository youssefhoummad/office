package com.hyv.excelviewer.xlsx;

import java.util.HashSet;
import java.util.List;
import java.util.Locale;
import java.util.Set;

/**
 * Finds repeated values in one column. Rows below the header are compared by the text each cell shows, with the spaces
 * at its ends dropped and the letters in lower case, so "Ali", " ali " and "ALI" are the same. The first row with a value
 * is kept; every later row with the same value is marked. Blank cells never count. It reads the sheet and changes nothing.
 * Rows are 0-based, as in the rest of the workbook. Pure Java, so the host tests can check it.
 */
public final class Duplicates {

    private Duplicates() { }

    /**
     * One flag per row of the sheet (up to its last row with a cell in the column): true for a row whose value repeats
     * an earlier data row. The header row is never marked and never counts as the first value.
     */
    public static boolean[] repeats(Workbook wb, Workbook.Sheet sh, int col) {
        if (wb == null || sh == null) return new boolean[0];
        List<Workbook.Cell> cells = ColumnFilter.dataCells(sh, col);
        int last = cells.isEmpty() ? -1 : cells.get(cells.size() - 1).row;
        boolean[] marks = new boolean[last + 1];
        Set<String> seen = new HashSet<>();
        for (Workbook.Cell cell : cells) {
            String key = ColumnFilter.shownText(wb, cell).toLowerCase(Locale.ROOT);
            if (key.isEmpty()) continue;
            if (!seen.add(key)) marks[cell.row] = true;
        }
        return marks;
    }

    /** How many rows are marked. */
    public static int count(boolean[] marks) {
        if (marks == null) return 0;
        int n = 0;
        for (boolean m : marks) if (m) n++;
        return n;
    }
}
