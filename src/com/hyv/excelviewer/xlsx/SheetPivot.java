package com.hyv.excelviewer.xlsx;

import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;

/**
 * Screen-only pivot of a marked rectangle. The first row is the header and is left out. The first column gives the row
 * labels, and the last column gives the figures: for each label, how many rows carry it, and the sum and average of the
 * number cells in the figure column. Only number cells add into the figures, as the range figures do. Reads the sheet
 * and changes nothing.
 */
public final class SheetPivot {

    /** The label of rows whose label cell is empty. */
    public static final String BLANK = "(فارغ)";

    /** One line of the pivot: how many rows carry the label, and the figures of its numbers. */
    public static final class Group {
        public final String label;
        public int rows;
        public int numbers;
        public double sum;

        Group(String label) {
            this.label = label;
        }

        /** The average of the numbers, or null when the group has no numbers. */
        public Double average() {
            return numbers == 0 ? null : sum / numbers;
        }
    }

    private SheetPivot() {
    }

    /** The lines of the pivot in the order the labels first appear. Empty when the sheet is missing. */
    public static List<Group> build(Workbook.Sheet sh, int r1, int c1, int r2, int c2) {
        List<Group> out = new ArrayList<>();
        if (sh == null) return out;
        // The corners may come in either order, as a drag selection can give them.
        int ra = Math.min(r1, r2), rb = Math.max(r1, r2), ca = Math.min(c1, c2), cb = Math.max(c1, c2);
        Map<String, Group> byLabel = new LinkedHashMap<>();
        for (int r = ra + 1; r <= rb; r++) {
            String label = label(sh.cell(r, ca));
            Group g = byLabel.get(label);
            if (g == null) {
                g = new Group(label);
                byLabel.put(label, g);
                out.add(g);
            }
            g.rows++;
            if (cb > ca) {
                Workbook.Cell figure = sh.cell(r, cb);
                if (isNumber(figure)) {
                    g.numbers++;
                    g.sum += figure.num;
                }
            }
        }
        return out;
    }

    /** One line that adds up all the lines of a pivot: the rows, the numbers and the sum of every line. */
    public static Group total(List<Group> groups) {
        Group t = new Group("المجموع الكلي");
        for (Group g : groups) {
            t.rows += g.rows;
            t.numbers += g.numbers;
            t.sum += g.sum;
        }
        return t;
    }

    /** The text of a label cell: its text, its number, or the blank label when it has neither. */
    static String label(Workbook.Cell cell) {
        if (cell == null) return BLANK;
        String s = null;
        if (cell.type == Workbook.T_NUM) {
            if (isNumber(cell)) s = RangeStats.format(cell.num);
        } else if (cell.text != null) {
            s = cell.text.trim();
        }
        return s == null || s.isEmpty() ? BLANK : s;
    }

    static boolean isNumber(Workbook.Cell cell) {
        return cell != null && cell.type == Workbook.T_NUM && !Double.isNaN(cell.num) && !Double.isInfinite(cell.num);
    }
}
