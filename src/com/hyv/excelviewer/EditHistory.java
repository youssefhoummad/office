package com.hyv.excelviewer;

import com.hyv.excelviewer.xlsx.Workbook;
import java.util.ArrayList;
import java.util.Collections;
import java.util.List;

/**
 * Undo and redo for value edits. Each step is one typed edit, or one Replace all, which is undone as a whole.
 * Each edit keeps the text the cell had before and the text written. Pure Java, so it can be checked on the
 * host JVM. A new step clears the redo list, as in a spreadsheet.
 */
public final class EditHistory {

    /** Most steps kept; the oldest are dropped past this. */
    static final int LIMIT = 100;

    /**
     * One cell edit: the sheet index, the 0-based cell, the text before and the text written. An edit that
     * changes more than text (a copied formula, a pasted value of any type) also keeps the content before and
     * after as snapshots; those are put back exactly, and the text fields are only used when they are null.
     */
    public static final class Edit {
        public final int sheet, row, col;
        public final String before, after;
        public final Workbook.CellValue beforeValue, afterValue; // null for a text-only edit

        public Edit(int sheet, int row, int col, String before, String after) {
            this(sheet, row, col, before, after, null, null);
        }

        public Edit(int sheet, int row, int col, String before, String after,
                    Workbook.CellValue beforeValue, Workbook.CellValue afterValue) {
            this.sheet = sheet;
            this.row = row;
            this.col = col;
            this.before = before;
            this.after = after;
            this.beforeValue = beforeValue;
            this.afterValue = afterValue;
        }
    }

    private final List<List<Edit>> done = new ArrayList<>();
    private final List<List<Edit>> undone = new ArrayList<>();

    /** Records one typed edit that was just made. Clears the redo list. */
    public void record(int sheet, int row, int col, String before, String after) {
        recordStep(Collections.singletonList(new Edit(sheet, row, col, before, after)));
    }

    /** Records a step of one or more cell edits made together. An empty step is not recorded. */
    public void recordStep(List<Edit> edits) {
        if (edits == null || edits.isEmpty()) return;
        done.add(new ArrayList<>(edits));
        if (done.size() > LIMIT) done.remove(0);
        undone.clear();
    }

    public boolean canUndo() { return !done.isEmpty(); }

    public boolean canRedo() { return !undone.isEmpty(); }

    /** Takes back the last step and returns its edits, so the caller can write their before texts. Null when there is none. */
    public List<Edit> undo() {
        if (done.isEmpty()) return null;
        List<Edit> step = done.remove(done.size() - 1);
        undone.add(step);
        return step;
    }

    /** Puts back the last undone step and returns its edits, so the caller can write their after texts. Null when there is none. */
    public List<Edit> redo() {
        if (undone.isEmpty()) return null;
        List<Edit> step = undone.remove(undone.size() - 1);
        done.add(step);
        return step;
    }

    public void clear() {
        done.clear();
        undone.clear();
    }

    /** Number of steps kept for undo. */
    public int size() { return done.size(); }
}
