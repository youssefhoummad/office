package com.hyv.excelviewer.xlsx;

/**
 * A one-time, screen-only mark on the rows where one column's number meets a rule, for example "greater than 100".
 * Reads the sheet and changes nothing; the marks are shown as a tint and are never written to the file.
 */
public final class ConditionMark {
    public static final int GREATER = 0, LESS = 1, EQUAL = 2;
    /** The rule names shown in the list, in the order of the constants above. */
    public static final String[] NAMES = {"أكبر من", "أصغر من", "يساوي"};

    private ConditionMark() {
    }

    /**
     * Marks rows r1 to r2 of one column. The array runs from row 0 to r2, so it can be given to the grid as it is.
     * Text, empty cells and errors are never marked.
     */
    public static boolean[] mark(Workbook.Sheet sh, int col, int r1, int r2, int rule, double value) {
        boolean[] marks = new boolean[Math.max(0, r2 + 1)];
        for (int r = Math.max(0, r1); r <= r2; r++) {
            Workbook.Cell cell = sh.cell(r, col);
            if (cell == null || cell.type != Workbook.T_NUM) continue;
            double v = cell.num;
            if (Double.isNaN(v) || Double.isInfinite(v)) continue;
            marks[r] = meets(v, rule, value);
        }
        return marks;
    }

    static boolean meets(double v, int rule, double value) {
        switch (rule) {
            case GREATER: return v > value;
            case LESS: return v < value;
            default: return Math.abs(v - value) < 1e-9;
        }
    }

    /** How many rows are marked. */
    public static int count(boolean[] marks) {
        int n = 0;
        for (boolean m : marks) if (m) n++;
        return n;
    }
}
