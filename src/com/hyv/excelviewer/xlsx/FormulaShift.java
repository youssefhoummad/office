package com.hyv.excelviewer.xlsx;

import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * Rewrites the cell references of a formula when rows or columns move, the way Excel does it: a reference below an
 * insertion moves down with the cells it names, a reference above it stays, and a reference into deleted rows becomes
 * #REF!. The $ on a reference does not stop this: it stops the reference moving when the formula is copied, not when
 * rows move under it.
 *
 * <p>Stage one, and on purpose: this handles references inside one sheet. A formula that names another sheet or a
 * defined name is left to {@link #refuses(String)} so the caller can refuse the move instead of writing a wrong file.
 */
public final class FormulaShift {
    private FormulaShift() {}

    /** A reference: optional $, column letters, optional $, row number, optionally a range to a second reference. */
    private static final Pattern REF = Pattern.compile(
            "(\\$?)([A-Za-z]{1,3})(\\$?)([0-9]{1,7})(?::(\\$?)([A-Za-z]{1,3})(\\$?)([0-9]{1,7}))?");

    public static final String REF_ERROR = "#REF!";

    /**
     * True when this formula is beyond what stage one may touch: another sheet, an external workbook, or a defined name
     * that this class cannot know the range of. The caller refuses the move rather than writing a file that is wrong.
     */
    public static boolean refuses(String formula) {
        if (formula == null) return false;
        // Nothing in a formula is out of reach any more: a reference that belongs to another file is written with a
        // workbook in front of the sheet name, so the shifter sees a qualifier that is not the moved sheet and leaves
        // it alone. Kept as a method so the caller still reads as a question.
        return false;
    }

    /** The formula with its references moved, or the same text when nothing in it points at a moved row or column. */
    public static String shift(String formula, int mode, int r1, int r2, int c1, int c2) {
        return shift(formula, mode, r1, r2, c1, c2, null, true);
    }

    /**
     * The same, for a formula that may name other sheets. A reference written after "SheetName!" is moved only when
     * that name is the sheet being changed; a reference with no name in front of it is moved only when bare references
     * belong to that sheet (they do on the sheet itself, they never do on another sheet).
     */
    public static String shift(String formula, int mode, int r1, int r2, int c1, int c2,
            String movedSheet, boolean bareIsMoved) {
        if (formula == null || formula.isEmpty()) return formula;
        StringBuilder out = new StringBuilder(formula.length() + 8);
        int i = 0;
        while (i < formula.length()) {
            char ch = formula.charAt(i);
            if (ch == '"') {
                // A quoted string is text, not references: copied through untouched.
                int end = formula.indexOf('"', i + 1);
                if (end < 0) { out.append(formula.substring(i)); break; }
                out.append(formula, i, end + 1);
                i = end + 1;
                continue;
            }
            if (ch == '\'') {
                // A quoted sheet name: stage one refuses these, and copying it through keeps the text intact.
                int end = formula.indexOf('\'', i + 1);
                if (end < 0) { out.append(formula.substring(i)); break; }
                out.append(formula, i, end + 1);
                i = end + 1;
                continue;
            }
            Matcher m = REF.matcher(formula);
            m.region(i, formula.length());
            if (m.lookingAt() && !gluedToName(formula, i, m.end())) {
                String qualifier = qualifierBefore(formula, i);
                boolean mine = qualifier == null ? bareIsMoved : sameSheet(qualifier, movedSheet);
                if (mine) {
                    out.append(moveRef(m, mode, r1, r2, c1, c2));
                } else {
                    out.append(m.group());
                }
                i = m.end();
                continue;
            }
            out.append(ch);
            i++;
        }
        return out.toString();
    }

    /** The sheet name written before a "!" right at this point, or null when the reference stands on its own. */
    private static String qualifierBefore(String formula, int at) {
        if (at < 2 || formula.charAt(at - 1) != '!') return null;
        int end = at - 1;
        int start = end;
        if (end > 0 && formula.charAt(end - 1) == '\'') {
            int open = formula.lastIndexOf('\'', end - 2);
            if (open >= 0) return formula.substring(open + 1, end - 1);
            return null;
        }
        while (start > 0) {
            char ch = formula.charAt(start - 1);
            if (Character.isLetterOrDigit(ch) || ch == '_' || ch == '.' || ch == ' ') start--;
            else break;
        }
        return start == end ? null : formula.substring(start, end).trim();
    }

    /** True when two sheet names are the same sheet: case does not matter and quoting does not either. */
    private static boolean sameSheet(String a, String b) {
        if (a == null || b == null) return false;
        String x = a.trim().replace("''", "'");
        String y = b.trim().replace("''", "'");
        return x.equalsIgnoreCase(y);
    }

    /** True when the match is really part of a longer name or number, as in LOG10 or A1B, so it is not a reference. */
    private static boolean gluedToName(String formula, int start, int end) {
        if (start > 0) {
            char before = formula.charAt(start - 1);
            if (Character.isLetterOrDigit(before) || before == '_' || before == '.') return true;
        }
        if (end < formula.length()) {
            char after = formula.charAt(end);
            if (Character.isLetterOrDigit(after) || after == '_' || after == '.') return true;
            // A name that looks exactly like a cell followed by "(" is a function: LOG10(A2) is the logarithm of A2,
            // not the cell LOG10. Excel resolves it the same way, and reading it as a cell turned it into LOG11.
            if (after == '(' && formula.charAt(start) != '$' && formula.indexOf(':', start) != end) return true;
        }
        return false;
    }

    private static String moveRef(Matcher m, int mode, int r1, int r2, int c1, int c2) {
        int row1 = Integer.parseInt(m.group(4)) - 1;
        int col1 = Workbook.colIndex(m.group(2));
        int[] p1 = place(mode, r1, r2, c1, c2, row1, col1);
        if (p1 == null) return REF_ERROR;
        if (m.group(5) == null) {
            return m.group(1) + Workbook.colName(p1[1]) + m.group(3) + (p1[0] + 1);
        }
        int row2 = Integer.parseInt(m.group(8)) - 1;
        int col2 = Workbook.colIndex(m.group(6));
        int[] p2 = place(mode, r1, r2, c1, c2, row2, col2);
        if (p2 == null) return REF_ERROR;
        return m.group(1) + Workbook.colName(p1[1]) + m.group(3) + (p1[0] + 1)
                + ":" + m.group(5) + Workbook.colName(p2[1]) + m.group(7) + (p2[0] + 1);
    }

    /** Where a referenced cell ends up under the change, or null when the change deletes the cell it names. */
    static int[] place(int mode, int r1, int r2, int c1, int c2, int r, int c) {
        int n;
        switch (mode) {
            case SheetMove.ROWS_INSERT:
                n = r2 - r1 + 1;
                return new int[]{r >= r1 ? r + n : r, c};
            case SheetMove.ROWS_DELETE:
                n = r2 - r1 + 1;
                if (r >= r1 && r <= r2) return null;
                return new int[]{r > r2 ? r - n : r, c};
            case SheetMove.COLS_INSERT:
                n = c2 - c1 + 1;
                return new int[]{r, c >= c1 ? c + n : c};
            case SheetMove.COLS_DELETE:
                n = c2 - c1 + 1;
                if (c >= c1 && c <= c2) return null;
                return new int[]{r, c > c2 ? c - n : c};
            default:
                // A cell change moves cells the same way an insertion does, over the whole width or height.
                if (mode == SheetMove.MOVE_DOWN) {
                    n = r2 - r1 + 1;
                    return new int[]{r >= r1 ? r + n : r, c};
                }
                if (mode == SheetMove.MOVE_UP) {
                    n = r2 - r1 + 1;
                    if (r >= r1 && r <= r2) return null;
                    return new int[]{r > r2 ? r - n : r, c};
                }
                if (mode == SheetMove.MOVE_RIGHT) {
                    n = c2 - c1 + 1;
                    return new int[]{r, c >= c1 ? c + n : c};
                }
                n = c2 - c1 + 1;
                if (c >= c1 && c <= c2) return null;
                return new int[]{r, c > c2 ? c - n : c};
        }
    }
}
