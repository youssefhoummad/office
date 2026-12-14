package com.hyv.excelviewer;

import com.hyv.excelviewer.xlsx.Workbook;
import java.math.BigDecimal;
import java.math.MathContext;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * Pure rules for several-cell selections, whole rows and columns, fill down and copy and paste of a cell.
 * Rows and columns are 0-based. Nothing here touches a workbook; the caller applies the decisions.
 * Values in a series are Double (a number), String (text) or null (a blank cell).
 */
public final class SelectionEdit {

    /** Rows and columns of a sheet, as the file format allows them (0-based counts). */
    public static final int MAX_ROWS = 1048576, MAX_COLS = 16384;

    // A column range such as A:A or $B:$C: whole columns are never shifted, so a formula with one is refused.
    private static final Pattern WHOLE_COL = Pattern.compile(
            "(?<![A-Za-z0-9_.])\\$?[A-Za-z]{1,3}:\\$?[A-Za-z]{1,3}(?![A-Za-z0-9_(])");
    // A row range such as 1:1 is refused for the same reason.
    private static final Pattern WHOLE_ROW = Pattern.compile(
            "(?<![A-Za-z0-9_.$])\\$?[0-9]+:\\$?[0-9]+(?![0-9A-Za-z_(])");
    // A cell reference: optional $ before the column and the row. A name followed by a bracket is a function.
    private static final Pattern REF = Pattern.compile(
            "(?<![A-Za-z0-9_.])(\\$?)([A-Za-z]{1,3})(\\$?)([0-9]{1,7})(?![A-Za-z0-9_(.])");
    // A bare word: a function name (when a bracket follows), a defined name, or TRUE and FALSE.
    private static final Pattern WORD = Pattern.compile("(?<![A-Za-z0-9_.])[A-Za-z_][A-Za-z0-9_.]*");

    /** Refusal shown when a fill or paste covers more cells than the limit. */
    public static final String REFUSE_TOO_MANY = "الاختيار كبير جدا لهذه العملية. لم يتغير شيء.";
    /** The most cells one fill or paste may write at once. */
    public static final int MAX_FILL_CELLS = 20000;

    private SelectionEdit() {}

    /** The rectangle {r1, c1, r2, c2} with the top-left corner first, from any two corners. */
    public static int[] rect(int r1, int c1, int r2, int c2) {
        return new int[]{Math.min(r1, r2), Math.min(c1, c2), Math.max(r1, r2), Math.max(c1, c2)};
    }

    /** A whole column from the top row to the last row of the grid. */
    public static int[] wholeColumn(int col, int rowCount) {
        return rect(0, col, Math.max(0, rowCount - 1), col);
    }

    /** A whole row from the first column to the last column of the grid. */
    public static int[] wholeRow(int row, int colCount) {
        return rect(row, 0, row, Math.max(0, colCount - 1));
    }

    /** Number of cells in a rectangle. */
    public static long cellCount(int[] r) {
        return (long) (r[2] - r[0] + 1) * (r[3] - r[1] + 1);
    }

    /** True when the rectangle holds no more cells than maxCells. */
    public static boolean fits(int[] r, int maxCells) {
        return cellCount(r) <= maxCells;
    }

    /**
     * The rows a fill down adds: from the row under the selection to the row the finger reached.
     * Null when the finger has not gone below the selection (nothing to fill).
     */
    public static int[] fillArea(int[] sel, int targetRow) {
        if (targetRow <= sel[2] || targetRow >= MAX_ROWS) return null;
        return new int[]{sel[2] + 1, sel[1], targetRow, sel[3]};
    }

    /**
     * The values a fill down writes into count rows, from the values of the selected rows of one column.
     * Two or more numbers with the same step continue that step. A single number, text or a mixed list
     * repeats the last value (a single number is the same step of zero).
     */
    public static Object[] fillSeries(Object[] source, int count) {
        Object[] out = new Object[Math.max(0, count)];
        if (out.length == 0 || source.length == 0) return out;
        Object last = source[source.length - 1];
        Double step = numberStep(source);
        for (int k = 0; k < out.length; k++) {
            if (step != null && last instanceof Double) {
                out[k] = roundSum((Double) last, step * (k + 1));
            } else {
                out[k] = last;
            }
        }
        return out;
    }

    /** The common step of a list of numbers, or null when the list is not a simple number pattern. */
    static Double numberStep(Object[] source) {
        for (Object o : source) if (!(o instanceof Double)) return null;
        if (source.length == 1) return 0.0;
        double d = (Double) source[1] - (Double) source[0];
        for (int i = 2; i < source.length; i++) {
            double di = (Double) source[i] - (Double) source[i - 1];
            if (Math.abs(di - d) > 1e-9 * Math.max(1, Math.abs(d))) return null;
        }
        return d;
    }

    private static double roundSum(double a, double b) {
        return new BigDecimal(a + b).round(new MathContext(15)).doubleValue();
    }

    /**
     * A formula moved by a row and column offset: relative references move, references with $ before the
     * row or the column stay. Returns null when the move is not safe: a reference to another sheet, a table
     * reference, a whole column or row range, a reference that would leave the sheet, or no formula text.
     */
    public static String shiftFormula(String formula, int dRow, int dCol) {
        if (formula == null || formula.trim().isEmpty()) return null;
        StringBuilder out = new StringBuilder();
        int i = 0, n = formula.length();
        while (i < n) {
            char ch = formula.charAt(i);
            if (ch == '"') {
                // A text literal is copied as it is; a doubled quote inside it does not end it.
                int j = i + 1;
                while (j < n) {
                    if (formula.charAt(j) == '"') {
                        if (j + 1 < n && formula.charAt(j + 1) == '"') { j += 2; continue; }
                        break;
                    }
                    j++;
                }
                int end = Math.min(j + 1, n);
                out.append(formula, i, end);
                i = end;
                continue;
            }
            int j = i;
            while (j < n && formula.charAt(j) != '"') j++;
            String seg = formula.substring(i, j);
            String moved = shiftSegment(seg, dRow, dCol);
            if (moved == null) return null;
            out.append(moved);
            i = j;
        }
        return out.toString();
    }

    private static String shiftSegment(String seg, int dRow, int dCol) {
        if (seg.indexOf('!') >= 0 || seg.indexOf('[') >= 0 || seg.indexOf('#') >= 0) return null;
        if (WHOLE_COL.matcher(seg).find() || WHOLE_ROW.matcher(seg).find()) return null;
        if (hasName(seg)) return null;
        Matcher m = REF.matcher(seg);
        StringBuilder sb = new StringBuilder();
        int last = 0;
        while (m.find()) {
            int col = colIndex(m.group(2));
            int row = Integer.parseInt(m.group(4)) - 1;
            if (col < 0 || col >= MAX_COLS || row < 0 || row >= MAX_ROWS) return null;
            int newCol = m.group(1).isEmpty() ? col + dCol : col;
            int newRow = m.group(3).isEmpty() ? row + dRow : row;
            if (newCol < 0 || newCol >= MAX_COLS || newRow < 0 || newRow >= MAX_ROWS) return null;
            sb.append(seg, last, m.start());
            sb.append(m.group(1)).append(Workbook.colName(newCol)).append(m.group(3)).append(newRow + 1);
            last = m.end();
        }
        sb.append(seg.substring(last));
        return sb.toString();
    }

    /** Column number from its letters (A is 0, Z is 25, AA is 26); -1 for an empty or bad string. */
    static int colIndex(String letters) {
        int n = 0;
        for (char ch : letters.toUpperCase().toCharArray()) {
            if (ch < 'A' || ch > 'Z') return -1;
            n = n * 26 + (ch - 'A' + 1);
        }
        return n - 1;
    }

    /** True when a formula can be copied to another cell (the shift is safe and the text is not empty). */
    public static boolean copyable(String formula) {
        return shiftFormula(formula, 0, 0) != null;
    }

    /** True when the text outside cell references holds a defined name (a bare word that is not a function or TRUE or FALSE). */
    static boolean hasName(String seg) {
        String rest = REF.matcher(seg).replaceAll(" ");
        Matcher m = WORD.matcher(rest);
        while (m.find()) {
            String w = m.group();
            boolean call = m.end() < rest.length() && rest.charAt(m.end()) == '(';
            if (!call && !"TRUE".equalsIgnoreCase(w) && !"FALSE".equalsIgnoreCase(w)) return true;
        }
        return false;
    }

    private static Workbook.CellValue formulaValue(String formula) {
        return new Workbook.CellValue(Workbook.T_EMPTY, 0, null, formula, true);
    }

    /**
     * The contents a fill down writes into count rows under a column of the selection. src holds the selected
     * cells of that column, from the top row to the bottom one. Numbers with a simple step continue the step;
     * anything else repeats the last cell, and a formula in it moves with the rows (relative references shift).
     * Returns one content per row, or null when a formula cannot be moved safely (then nothing is written).
     */
    public static Workbook.CellValue[] fillCells(Workbook.CellValue[] src, int count) {
        Workbook.CellValue[] out = new Workbook.CellValue[Math.max(0, count)];
        if (out.length == 0 || src.length == 0) return out;
        Workbook.CellValue last = src[src.length - 1];
        boolean numeric = true;
        Double[] nums = new Double[src.length];
        for (int i = 0; i < src.length && numeric; i++) {
            Workbook.CellValue v = src[i];
            if (v == null || v.type != Workbook.T_NUM || v.formula != null) numeric = false;
            else nums[i] = v.num;
        }
        Double step = numeric ? numberStep(nums) : null;
        if (step != null && step != 0.0) {
            for (int k = 0; k < out.length; k++) {
                out[k] = new Workbook.CellValue(Workbook.T_NUM, roundSum(nums[nums.length - 1], step * (k + 1)), null, null, false);
            }
            return out;
        }
        if (last == null) {
            for (int k = 0; k < out.length; k++) out[k] = Workbook.CellValue.EMPTY;
            return out;
        }
        if (last.formula != null) {
            if (!last.formulaPlain) return null;
            for (int k = 0; k < out.length; k++) {
                // The k-th row under the selection is k + 1 rows below the bottom selected row.
                String f = shiftFormula(last.formula, k + 1, 0);
                if (f == null) return null;
                out[k] = formulaValue(f);
            }
            return out;
        }
        for (int k = 0; k < out.length; k++) out[k] = last;
        return out;
    }

    /**
     * The content for one cell when a copied cell is pasted dRow rows and dCol columns away from where it was
     * copied. A formula moves with relative references. Null when a formula cannot be moved safely.
     */
    public static Workbook.CellValue pasteValue(Workbook.CellValue src, int dRow, int dCol) {
        if (src == null) return Workbook.CellValue.EMPTY;
        if (src.formula == null) return src;
        if (!src.formulaPlain) return null;
        String f = shiftFormula(src.formula, dRow, dCol);
        return f == null ? null : formulaValue(f);
    }

    /**
     * The contents for a whole target rectangle when one copied cell (at srcRow, srcCol) is pasted into it, in
     * row order. Null when the rectangle is too big or a formula cannot be moved safely.
     */
    public static Workbook.CellValue[] pasteRange(Workbook.CellValue src, int srcRow, int srcCol, int[] target) {
        if (!fits(target, MAX_FILL_CELLS)) return null;
        int h = target[2] - target[0] + 1, w = target[3] - target[1] + 1;
        Workbook.CellValue[] out = new Workbook.CellValue[h * w];
        for (int r = 0; r < h; r++) {
            for (int c = 0; c < w; c++) {
                Workbook.CellValue v = pasteValue(src, target[0] + r - srcRow, target[1] + c - srcCol);
                if (v == null) return null;
                out[r * w + c] = v;
            }
        }
        return out;
    }
}
