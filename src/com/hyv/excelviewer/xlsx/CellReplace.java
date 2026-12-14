package com.hyv.excelviewer.xlsx;

import java.util.ArrayList;
import java.util.List;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * Replace of text in the shown text of cells. Latin letters ignore case, Arabic is matched as typed.
 * A cell changes only when its shown text contains the searched text, so a number cell is not changed
 * by a text replace that does not touch its shown digits. Formula cells are not changed. Changes go through
 * Workbook.setValue, as typed values do. Hidden rows and columns are skipped, as in the search.
 * Pure Java, so it can be checked on the host JVM.
 */
public final class CellReplace {

    private CellReplace() {}

    /** One cell that was changed: where, the text before (as the value bar shows it) and the text written. */
    public static final class Change {
        public final int row, col;
        public final String before, after;

        Change(int row, int col, String before, String after) {
            this.row = row;
            this.col = col;
            this.before = before;
            this.after = after;
        }
    }

    /** The changes in sheet order, and how many matching formula cells were left as they are. */
    public static final class Result {
        public final List<Change> changes = new ArrayList<>();
        public int skippedFormulas;
    }

    /** The shown text with every match of the query replaced. Unchanged when the query is empty. */
    public static String replaceText(String shown, String query, String with) {
        if (shown == null || query == null || query.isEmpty() || with == null) return shown;
        return replaceWith(shown, patternFor(query), with);
    }

    /** The pattern for a query. Built once per query, so a Replace all does not build it for every cell. */
    static Pattern patternFor(String query) {
        return Pattern.compile(CellSearch.variantPattern(query), Pattern.CASE_INSENSITIVE | Pattern.UNICODE_CASE);
    }

    static String replaceWith(String shown, Pattern p, String with) {
        Matcher m = p.matcher(shown);
        return m.replaceAll(Matcher.quoteReplacement(with));
    }

    /**
     * The cell a Replace button works on: the selected cell when it matches, else the next match after it.
     * Null when no cell matches.
     */
    public static int[] target(Workbook wb, Workbook.Sheet sh, int selRow, int selCol, String query) {
        Workbook.Cell cur = sh.cell(selRow, selCol);
        if (cur != null && CellSearch.matches(wb.displayText(cur), query)) return new int[]{selRow, selCol};
        return CellSearch.next(wb, sh, selRow, selCol, query);
    }

    /**
     * Replaces the query in one cell. Returns the change, or null when the cell does not match, the new text
     * is the same as the old, or the cell cannot be written (a formula).
     */
    public static Change replaceIn(Workbook wb, Workbook.Sheet sh, int r, int c, String query, String with) {
        boolean usable = query != null && !query.isEmpty() && with != null;
        return replaceIn(wb, sh, r, c, query, with, usable ? patternFor(query) : null);
    }

    private static Change replaceIn(Workbook wb, Workbook.Sheet sh, int r, int c, String query, String with,
                                    Pattern p) {
        if (query == null || query.isEmpty() || with == null) return null;
        Workbook.Cell cell = sh.cell(r, c);
        if (cell == null || cell.formula != null) return null;
        String shown = wb.displayText(cell);
        if (!CellSearch.matches(shown, query)) return null;
        // Text is replaced in its stored form, so the digits that are not replaced stay as stored.
        String base = cell.type == Workbook.T_STR ? wb.editText(cell) : shown;
        String after = replaceWith(base, p, with);
        if (after.equals(base)) return null;
        String before = wb.editText(cell);
        if (wb.setValue(sh, r, c, after) != null) return null;
        // The shown text did not change after all (a removed percent sign reads back as the same number):
        // this is not a change, so the cell goes back as it was and nothing is reported.
        if (shown.equals(wb.displayText(sh.cell(r, c)))) {
            wb.setValue(sh, r, c, before);
            return null;
        }
        return new Change(r, c, before, after);
    }

    /** Replaces the query in every matching cell of the sheet, in sheet order. */
    public static Result replaceAll(Workbook wb, Workbook.Sheet sh, String query, String with) {
        Result res = new Result();
        if (wb == null || sh == null || query == null || query.isEmpty()) return res;
        Pattern p = patternFor(query);
        List<Workbook.Cell> hits = new ArrayList<>();
        for (Workbook.Cell cell : sh.cells.values()) {
            if (sh.isRowHidden(cell.row) || sh.isColHidden(cell.col)) continue;
            if (!CellSearch.matches(wb.displayText(cell), query)) continue;
            if (cell.formula != null) {
                res.skippedFormulas++;
                continue;
            }
            hits.add(cell);
        }
        hits.sort((a, b) -> a.row != b.row ? Integer.compare(a.row, b.row) : Integer.compare(a.col, b.col));
        for (Workbook.Cell cell : hits) {
            Change ch = replaceIn(wb, sh, cell.row, cell.col, query, with, p);
            if (ch != null) res.changes.add(ch);
        }
        return res;
    }
}
