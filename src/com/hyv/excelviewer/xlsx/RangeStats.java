package com.hyv.excelviewer.xlsx;

import java.math.BigDecimal;
import java.math.RoundingMode;

/**
 * Screen-only figures over a marked rectangle: sum, average, count of numbers, smallest and largest, and the numbers
 * of one column for a bar preview. Reads the sheet and changes nothing. Only number cells count, as the file's own sums do.
 */
public final class RangeStats {
    public static final int SUM = 0, AVERAGE = 1, COUNT = 2, MIN = 3, MAX = 4;
    /** The names shown in the function list, in the order of the constants above. */
    public static final String[] NAMES = {"المجموع", "المتوسط", "عدد الأرقام", "أصغر قيمة", "أكبر قيمة"};

    private RangeStats() {
    }

    /**
     * The figure for the rectangle, or null when the function needs numbers and the rectangle has none.
     * COUNT is 0 when there are no numbers.
     */
    public static Double compute(Workbook.Sheet sh, int fn, int r1, int c1, int r2, int c2) {
        if (sh == null) return fn == COUNT ? (Double) 0.0 : null;
        // The corners may come in either order, as a drag selection can give them.
        int ra = Math.min(r1, r2), rb = Math.max(r1, r2), ca = Math.min(c1, c2), cb = Math.max(c1, c2);
        int n = 0;
        double sum = 0, min = Double.POSITIVE_INFINITY, max = Double.NEGATIVE_INFINITY;
        for (int r = ra; r <= rb; r++) {
            for (int c = ca; c <= cb; c++) {
                Workbook.Cell cell = sh.cell(r, c);
                if (cell == null || cell.type != Workbook.T_NUM) continue;
                double v = cell.num;
                if (Double.isNaN(v) || Double.isInfinite(v)) continue;
                n++;
                sum += v;
                min = Math.min(min, v);
                max = Math.max(max, v);
            }
        }
        if (fn == COUNT) return (double) n;
        if (n == 0) return null;
        switch (fn) {
            case AVERAGE: return sum / n;
            case MIN: return min;
            case MAX: return max;
            default: return sum;
        }
    }

    /** The figure as plain text with at most four decimals and no trailing zeros. */
    public static String format(double v) {
        return BigDecimal.valueOf(v).setScale(4, RoundingMode.HALF_UP).stripTrailingZeros().toPlainString();
    }

    /** One value per row from r1 to r2 in one column: the number, or NaN where the cell holds no number. */
    public static double[] column(Workbook.Sheet sh, int col, int r1, int r2) {
        int n = Math.max(0, r2 - r1 + 1);
        double[] out = new double[n];
        for (int i = 0; i < n; i++) {
            Workbook.Cell cell = sh.cell(r1 + i, col);
            boolean number = cell != null && cell.type == Workbook.T_NUM
                    && !Double.isNaN(cell.num) && !Double.isInfinite(cell.num);
            out[i] = number ? cell.num : Double.NaN;
        }
        return out;
    }
}
