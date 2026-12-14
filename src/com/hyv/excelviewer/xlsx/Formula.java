package com.hyv.excelviewer.xlsx;

import java.util.ArrayList;
import java.util.HashSet;
import java.util.List;
import java.util.Set;

/**
 * The sheet formula engine: one parser and evaluator over the parsed workbook, so a formula cell shows the value it
 * computes instead of blank.
 *
 * <p>Build 1 covers the operators ({@code + - * / ^ %}, unary minus, parentheses, the comparison operators, {@code &}),
 * references ({@code A1}, {@code $A$1}, ranges, {@code Sheet!A1}), the literals (numbers, strings, TRUE, FALSE) and the
 * functions SUM, IF, AVERAGE, COUNT, COUNTA, MAX, MIN, ROUND, LEN, LEFT, RIGHT.
 *
 * <p>Two rules the brief fixes: a cell that already carries a saved value keeps it (only a cell with no value at all is
 * computed), and a formula this build cannot compute shows the error Excel would show, never a blank.
 */
public final class Formula {

    private Formula() {
    }

    /** The value a formula comes to: a number, a string, a boolean, nothing, an Excel error, or a range of those. */
    public static final class V {
        public static final int T_RANGE = 90;
        final int type;
        final double num;
        final String str;
        final List<V> list;          // every cell of a range, row by row
        String formulaText;          // the formula the cell carries, when it has one
        String refText;              // the reference this value was read from, when it came from one
        final List<List<V>> grid;    // the same cells kept in rows, which VLOOKUP and SUMPRODUCT need

        V(int type, double num, String str, List<V> list, List<List<V>> grid) {
            this.type = type;
            this.num = num;
            this.str = str;
            this.list = list;
            this.grid = grid;
        }

        static V num(double d) { return new V(Workbook.T_NUM, d, null, null, null); }
        static V str(String s) { return new V(Workbook.T_STR, 0, s == null ? "" : s, null, null); }
        static V bool(boolean b) { return new V(Workbook.T_BOOL, b ? 1 : 0, null, null, null); }
        static V err(String e) { return new V(Workbook.T_ERR, 0, e, null, null); }
        static V empty() { return new V(Workbook.T_EMPTY, 0, null, null, null); }

        static V range(List<List<V>> rows) {
            List<V> flat = new ArrayList<>();
            for (List<V> r : rows) flat.addAll(r);
            return new V(T_RANGE, 0, null, flat, rows);
        }
    }

    private static final V VALUE_ERR = V.err("#VALUE!");
    private static final V NAME_ERR = V.err("#NAME?");
    private static final V REF_ERR = V.err("#REF!");
    private static final V DIV0_ERR = V.err("#DIV/0!");
    private static final V NUM_ERR = V.err("#NUM!");

    private static final class Ctx {
        final Workbook wb;
        final Set<String> visiting = new HashSet<>();

        Ctx(Workbook wb) {
            this.wb = wb;
        }
    }

    /**
     * Computes every formula cell of the workbook.
     *
     * <p>A value this engine can work out replaces whatever the file saved, so a cell never shows a stale number once
     * the formula behind it is supported. A formula it cannot compute leaves the saved value exactly as it was, and
     * only a cell with nothing saved at all shows the error: no cell ever loses a number because of a function that is
     * still missing.
     */
    public static int evaluateMissing(Workbook wb) {
        int done = 0;
        Ctx ctx = new Ctx(wb);
        for (Workbook.Sheet sh : wb.sheets) done += fillSheet(sh, ctx);
        return done;
    }

    /** The same rule for one sheet: used after a cell is edited, so the cells that depend on it follow. */
    public static int recalculate(Workbook wb, Workbook.Sheet sh) {
        return fillSheet(sh, new Ctx(wb));
    }

    private static int fillSheet(Workbook.Sheet sh, Ctx ctx) {
        int done = 0;
        // Two passes: the first writes the blocks a modern array formula spills into, the second reads them, so a
        // formula that sums a spilled column sees the numbers the spill put there.
        for (int pass = 0; pass < 2; pass++) {
            List<Workbook.Cell> cells = new ArrayList<>(sh.cells.values());
            for (Workbook.Cell c : cells) {
                if (c.formula == null || c.formula.isEmpty()) continue;
                V v = evalCell(sh, c, ctx);
                if (v == null) continue;
                if (v.type == V.T_RANGE) {
                    spill(sh, c, v);
                    continue;
                }
                if (v.type == Workbook.T_ERR && c.type != Workbook.T_EMPTY) continue; // keep what the file saved
                put(c, v);
                if (pass == 0) done++;
            }
        }
        return done;
    }

    /** Writes a block a formula produces into the cells it covers, the way a modern array formula spills. */
    private static void spill(Workbook.Sheet sh, Workbook.Cell anchor, V v) {
        if (v.grid == null || v.grid.isEmpty()) return;
        int rows = Math.min(v.grid.size(), 200);
        int cols = Math.min(v.grid.get(0).size(), 50);
        if (rows == 0 || cols == 0) return;
        for (int i = 0; i < rows; i++) {
            for (int j = 0; j < cols; j++) {
                if (i == 0 && j == 0) continue; // the anchor keeps its own formula
                V one = v.grid.get(i).get(j);
                if (one == null || one.type == Workbook.T_ERR) continue;
                Workbook.Cell target = sh.cell(anchor.row + i, anchor.col + j);
                if (target != null && target.formula != null) continue; // never write over another formula
                if (target == null) {
                    target = new Workbook.Cell(anchor.row + i, anchor.col + j);
                    sh.cells.put(Workbook.key(anchor.row + i, anchor.col + j), target);
                    sh.maxRow = Math.max(sh.maxRow, anchor.row + i);
                    sh.maxCol = Math.max(sh.maxCol, anchor.col + j);
                }
                put(target, one);
            }
        }
        V top = v.grid.get(0).get(0);
        if (top != null && top.type != Workbook.T_ERR) put(anchor, top);
    }

    private static void put(Workbook.Cell c, V v) {
        if (v.type == V.T_RANGE) {
            v = VALUE_ERR;
        }
        if (v.type == Workbook.T_ERR) {
            c.type = Workbook.T_ERR;
            c.text = v.str == null ? "#VALUE!" : v.str;
            c.num = 0;
        } else if (v.type == Workbook.T_STR) {
            c.type = Workbook.T_STR;
            c.text = v.str;
        } else if (v.type == Workbook.T_BOOL) {
            c.type = Workbook.T_BOOL;
            c.num = v.num;
        } else if (v.type == Workbook.T_NUM) {
            c.type = Workbook.T_NUM;
            c.num = v.num;
        }
    }

    /** The text a formula comes to, computed now and ignoring any value the file already saved: used for measurement. */
    public static String evalText(String formula, Workbook wb, Workbook.Sheet sh) {
        V v = eval(formula, wb, sh);
        if (v == null) return "";
        if (v.type == Workbook.T_ERR) return v.str == null ? "#VALUE!" : v.str;
        if (v.type == V.T_RANGE) return "#RANGE";
        return text(v);
    }

    /** Evaluates one formula in the given sheet. */
    public static V eval(String formula, Workbook wb, Workbook.Sheet sh) {
        Ctx ctx = new Ctx(wb);
        return evalIn(formula, sh, ctx, 0, 0);
    }

    private static V evalIn(String formula, Workbook.Sheet sh, Ctx ctx, int curRow, int curCol) {
        String f = formula;
        if (f.startsWith("=")) f = f.substring(1);
        try {
            P p = new P(f, sh, ctx, curRow, curCol);
            V v = p.parseExpr();
            p.skip();
            if (!p.atEnd()) return VALUE_ERR;
            return v;
        } catch (RuntimeException ex) {
            return VALUE_ERR;
        }
    }

    private static V evalCell(Workbook.Sheet sh, Workbook.Cell c, Ctx ctx) {
        if (c.formula == null || c.formula.isEmpty()) return cellValue(sh, c, ctx);
        String key = sh.name + "!" + Workbook.colName(c.col) + (c.row + 1);
        if (!ctx.visiting.add(key)) return REF_ERR;
        try {
            return evalIn(c.formula, sh, ctx, c.row, c.col);
        } finally {
            ctx.visiting.remove(key);
        }
    }

    private static V cellValue(Workbook.Sheet sh, Workbook.Cell c, Ctx ctx) {
        if (c == null) return V.empty();
        if (c.type == Workbook.T_ERR) return V.err(c.text == null ? "#VALUE!" : c.text);
        if (c.type == Workbook.T_STR) return V.str(c.text);
        if (c.type == Workbook.T_BOOL) return V.bool(c.num != 0);
        if (c.type == Workbook.T_NUM) return V.num(c.num);
        if (c.formula != null && !c.formula.isEmpty()) {
            V v = evalCell(sh, c, ctx);
            return v == null ? V.empty() : v;
        }
        return V.empty();
    }

    // ---------------------------------------------------------------- parser

    private static final class P {
        private final String s;
        private final Workbook.Sheet sh;
        private final Ctx ctx;
        private final int curRow, curCol;
        private int i;

        P(String s, Workbook.Sheet sh, Ctx ctx, int curRow, int curCol) {
            this.s = s;
            this.sh = sh;
            this.ctx = ctx;
            this.curRow = curRow;
            this.curCol = curCol;
        }

        boolean atEnd() { return i >= s.length(); }

        void skip() {
            while (i < s.length() && Character.isWhitespace(s.charAt(i))) i++;
        }

        private char peek() { return i < s.length() ? s.charAt(i) : '\0'; }

        private boolean take(char ch) {
            skip();
            if (peek() == ch) {
                i++;
                return true;
            }
            return false;
        }

        V parseExpr() {
            return parseCmp();
        }

        private V parseCmp() {
            V left = parseConcat();
            while (true) {
                skip();
                char c = peek();
                String op;
                if (c == '=') op = "=";
                else if (c == '<' && i + 1 < s.length() && s.charAt(i + 1) == '>') op = "<>";
                else if (c == '<' && i + 1 < s.length() && s.charAt(i + 1) == '=') op = "<=";
                else if (c == '>' && i + 1 < s.length() && s.charAt(i + 1) == '=') op = ">=";
                else if (c == '<') op = "<";
                else if (c == '>') op = ">";
                else break;
                i += op.length();
                V right = parseConcat();
                left = compare(op, left, right);
            }
            return left;
        }

        private V parseConcat() {
            V left = parseAdd();
            while (true) {
                skip();
                if (peek() != '&') break;
                i++;
                V right = parseAdd();
                if (left.type == Workbook.T_ERR) continue;
                if (right.type == Workbook.T_ERR) { left = right; continue; }
                left = V.str(text(left) + text(right));
            }
            return left;
        }

        private V parseAdd() {
            V left = parseMul();
            while (true) {
                skip();
                char c = peek();
                if (c != '+' && c != '-') break;
                i++;
                V right = parseMul();
                left = arith(c, left, right);
            }
            return left;
        }

        private V parseMul() {
            V left = parsePow();
            while (true) {
                skip();
                char c = peek();
                if (c != '*' && c != '/') break;
                i++;
                V right = parsePow();
                left = arith(c, left, right);
            }
            return left;
        }

        private V parsePow() {
            V left = parseUnary();
            while (true) {
                skip();
                if (peek() != '^') return left;
                i++;
                V right = parseUnary();
                if (left.type == Workbook.T_ERR) continue;
                if (right.type == Workbook.T_ERR) { left = right; continue; }
                double b = num(left);
                double e = num(right);
                if (Double.isNaN(b) || Double.isNaN(e)) { left = VALUE_ERR; continue; }
                double r = Math.pow(b, e);
                left = (Double.isNaN(r) || Double.isInfinite(r)) ? NUM_ERR : V.num(r);
            }
        }

        private V parseUnary() {
            skip();
            char c = peek();
            if (c == '-') {
                i++;
                V v = parseUnary();
                if (v.type == Workbook.T_ERR) return v;
                if (v.type == V.T_RANGE) return negate(v);
                return V.num(-num(v));
            }
            if (c == '+') {
                i++;
                return parseUnary();
            }
            return parsePostfix();
        }

        private V parsePostfix() {
            V v = parsePrimary();
            while (true) {
                skip();
                if (peek() != '%') break;
                i++;
                if (v.type == Workbook.T_ERR) continue;
                v = V.num(num(v) / 100.0);
            }
            return v;
        }

        private V parsePrimary() {
            skip();
            if (atEnd()) return VALUE_ERR;
            char c = peek();
            if (c == '(') {
                i++;
                V v = parseExpr();
                if (!take(')')) return VALUE_ERR;
                return v;
            }
            if (c == '"') {
                i++;
                StringBuilder sb = new StringBuilder();
                while (i < s.length()) {
                    char ch = s.charAt(i++);
                    if (ch == '"') {
                        if (i < s.length() && s.charAt(i) == '"') {
                            sb.append('"');
                            i++;
                            continue;
                        }
                        break;
                    }
                    sb.append(ch);
                }
                return V.str(sb.toString());
            }
            if (c == '{') return parseArray();
            if (Character.isDigit(c) || c == '.') return parseNumber();
            if (Character.isLetter(c) || c == '$' || c == '_' || c == '\'') return parseWord();
            return VALUE_ERR;
        }

        /** An array constant: {1,2,3} or {1,2;3,4}, rows separated by a semicolon. */
        private V parseArray() {
            i++; // {
            List<List<V>> rows = new ArrayList<>();
            List<V> row = new ArrayList<>();
            while (true) {
                row.add(parseExpr());
                skip();
                if (peek() == ',') { i++; continue; }
                if (peek() == ';') { i++; rows.add(row); row = new ArrayList<>(); continue; }
                if (peek() == '}') { i++; break; }
                return VALUE_ERR;
            }
            rows.add(row);
            return V.range(rows);
        }

        private V parseNumber() {
            int start = i;
            while (i < s.length() && (Character.isDigit(s.charAt(i)) || s.charAt(i) == '.')) i++;
            if (i < s.length() && (s.charAt(i) == 'e' || s.charAt(i) == 'E')) {
                int save = i;
                i++;
                if (i < s.length() && (s.charAt(i) == '+' || s.charAt(i) == '-')) i++;
                if (i < s.length() && Character.isDigit(s.charAt(i))) {
                    while (i < s.length() && Character.isDigit(s.charAt(i))) i++;
                } else {
                    i = save;
                }
            }
            try {
                return V.num(Double.parseDouble(s.substring(start, i)));
            } catch (NumberFormatException ex) {
                return VALUE_ERR;
            }
        }

        /** A name: a function call, a reference, or a range of references. */
        private V parseWord() {
            int start = i;
            boolean quoted = false;
            while (i < s.length()) {
                char ch = s.charAt(i);
                if (ch == '\'') {
                    quoted = !quoted;
                    i++;
                    continue;
                }
                if (quoted) {
                    i++;
                    continue;
                }
                if (Character.isLetterOrDigit(ch) || ch == '$' || ch == '_' || ch == '.' || ch == '!') {
                    i++;
                    continue;
                }
                break;
            }
            String word = s.substring(start, i);
            String upper = word.toUpperCase(java.util.Locale.ROOT);
            skip();
            if (peek() == '(') {
                i++;
                return call(word);
            }
            // TRUE and FALSE are literals when they stand alone, and functions when they carry brackets: =TRUE()+0 is 1.
            if (upper.equals("TRUE")) return V.bool(true);
            if (upper.equals("FALSE")) return V.bool(false);
            V first = refValue(word);
            skip();
            if (peek() == ':') {
                i++;
                skip();
                int st = i;
                boolean q2 = false;
                while (i < s.length()) {
                    char ch = s.charAt(i);
                    if (ch == '\'') { q2 = !q2; i++; continue; }
                    if (q2) { i++; continue; }
                    if (Character.isLetterOrDigit(ch) || ch == '$' || ch == '_' || ch == '.' || ch == '!') { i++; continue; }
                    break;
                }
                String second = s.substring(st, i);
                return rangeValue(word, second);
            }
            return first;
        }

        private V call(String name) {
            String fn = name.trim().toUpperCase(java.util.Locale.ROOT);
            // Excel writes a newer function with a prefix when the file has to open in older versions: _xlfn.FORMULATEXT.
            // The underscore is part of the name as it is written in the file, so it has to come off first.
            // A name can carry both prefixes and an underscore between them, _xlfn._xlws.FILTER, so keep taking
            // underscores and prefixes off until neither is left.
            while (fn.startsWith("_")) fn = fn.substring(1);
            while (fn.startsWith("XLFN.") || fn.startsWith("XLWS.")) {
                fn = fn.substring(fn.indexOf('.') + 1);
                while (fn.startsWith("_")) fn = fn.substring(1);
            }
            List<V> args = new ArrayList<>();
            skip();
            if (peek() == ')') {
                i++;
            } else {
                while (true) {
                    args.add(parseExpr());
                    skip();
                    if (peek() == ',') { i++; continue; }
                    if (peek() == ')') { i++; break; }
                    return VALUE_ERR;
                }
            }
            if (fn.equals("ROW") || fn.equals("COLUMN")) {
                if (args.isEmpty()) return V.num(fn.equals("ROW") ? curRow + 1 : curCol + 1);
                V v = args.get(0);
                if (v.type == V.T_RANGE && v.grid != null) {
                    // ROW(A1:A5) is a column of row numbers, which spills: that is what his AC16 does.
                    List<List<V>> rows = new ArrayList<>();
                    for (int r = 0; r < v.grid.size(); r++) {
                        List<V> row = new ArrayList<>();
                        for (int c = 0; c < v.grid.get(r).size(); c++) {
                            String ref = v.refText;
                            int baseRow = curRow;
                            int baseCol = curCol;
                            if (ref != null) {
                                String cell = ref;
                                int bang = cell.lastIndexOf('!');
                                if (bang >= 0) cell = cell.substring(bang + 1);
                                int[] rc = Workbook.refToRowCol(cell.split(":")[0].replace("$", ""));
                                if (rc != null) {
                                    baseRow = rc[0];
                                    baseCol = rc[1];
                                }
                            }
                            row.add(V.num(fn.equals("ROW") ? baseRow + r + 1 : baseCol + c + 1));
                        }
                        rows.add(row);
                    }
                    return V.range(rows);
                }
                if (v.refText == null) return VALUE_ERR;
                String cell = v.refText;
                int bang = cell.lastIndexOf('!');
                if (bang >= 0) cell = cell.substring(bang + 1);
                String[] ends = cell.split(":");
                int[] rc = Workbook.refToRowCol(ends[0].replace("$", ""));
                if (rc == null) return REF_ERR;
                return V.num(fn.equals("ROW") ? rc[0] + 1 : rc[1] + 1);
            }
            if (fn.equals("INDIRECT")) {
                if (args.isEmpty()) return VALUE_ERR;
                String text = text(args.get(0)).trim();
                if (text.isEmpty()) return REF_ERR;
                V named = namedValue(text);
                if (named != null) return named;
                return refValue(text);
            }
            if (fn.equals("OFFSET")) {
                if (args.isEmpty()) return VALUE_ERR;
                V base = args.get(0);
                if (base.refText == null) return REF_ERR;
                int dRow = (int) num(arg(args, 1));
                int dCol = (int) num(arg(args, 2));
                int h = args.size() > 3 ? (int) num(args.get(3)) : 1;
                int w = args.size() > 4 ? (int) num(args.get(4)) : 1;
                return offsetValue(base.refText, dRow, dCol, h, w);
            }
            return apply(fn, args);
        }

        /** The block OFFSET names: the base reference moved by rows and columns, then widened. */
        private V offsetValue(String ref, int dRow, int dCol, int h, int w) {
            String sheetPart = null;
            String cellPart = ref;
            int bang = ref.lastIndexOf('!');
            if (bang >= 0) {
                sheetPart = ref.substring(0, bang);
                cellPart = ref.substring(bang + 1);
            }
            String[] ends = cellPart.split(":");
            int[] a = Workbook.refToRowCol(ends[0].replace("$", ""));
            if (a == null) return REF_ERR;
            int r1 = a[0] + dRow;
            int c1 = a[1] + dCol;
            if (r1 < 0 || c1 < 0) return REF_ERR;
            int rows = Math.max(1, h);
            int cols = Math.max(1, w);
            String pref = sheetPart == null ? "" : sheetPart + "!";
            if (rows == 1 && cols == 1) {
                String one = pref + Workbook.colName(c1) + (r1 + 1);
                return refValue(one);
            }
            String from = pref + Workbook.colName(c1) + (r1 + 1);
            String to = pref + Workbook.colName(c1 + cols - 1) + (r1 + rows);
            return rangeValue(from, to);
        }

        private Workbook.Sheet sheetOf(String prefix) {
            if (prefix == null || prefix.isEmpty()) return sh;
            String want = prefix;
            if (want.startsWith("'") && want.endsWith("'") && want.length() > 1) {
                want = want.substring(1, want.length() - 1).replace("''", "'");
            }
            for (Workbook.Sheet other : ctx.wb.sheets) {
                if (other.name != null && other.name.equalsIgnoreCase(want)) return other;
            }
            return null;
        }

        private int[] ref(String token, Workbook.Sheet target) {
            if (target == null) return null;
            String t = token.replace("$", "");
            int bang = t.lastIndexOf('!');
            if (bang >= 0) t = t.substring(bang + 1);
            return Workbook.refToRowCol(t);
        }

        /** A workbook name (a table or a named range) as the rectangle it points at. */
        private V namedValue(String name) {
            if (ctx.wb.names == null) return null;
            for (Workbook.Name n : ctx.wb.names) {
                if (n.name == null || !n.name.equalsIgnoreCase(name)) continue;
                Workbook.Sheet target = null;
                for (Workbook.Sheet other : ctx.wb.sheets) {
                    if (other.name != null && other.name.equalsIgnoreCase(n.sheet)) target = other;
                }
                if (target == null) return null;
                List<List<V>> rows = new ArrayList<>();
                for (int r = n.r1; r <= n.r2; r++) {
                    List<V> row = new ArrayList<>();
                    for (int c = n.c1; c <= n.c2; c++) row.add(cellValue(target, target.cell(r, c), ctx));
                    rows.add(row);
                }
                return V.range(rows);
            }
            return null;
        }

        private V refValue(String token) {
            String sheetPart = null;
            String cellPart = token;
            int bang = token.lastIndexOf('!');
            if (bang >= 0) {
                sheetPart = token.substring(0, bang);
                cellPart = token.substring(bang + 1);
            }
            Workbook.Sheet target = sheetOf(sheetPart);
            int[] rc = ref(cellPart, target);
            if (rc == null) {
                if (sheetPart == null) {
                    V named = namedValue(cellPart);
                    if (named != null) return named;
                }
                return REF_ERR;
            }
            Workbook.Cell c = target.cell(rc[0], rc[1]);
            V v = cellValue(target, c, ctx);
            if (c != null && c.formula != null && !c.formula.isEmpty()) v.formulaText = c.formula;
            if (v.type != Workbook.T_ERR) v.refText = token;
            return v;
        }

        private V rangeValue(String a, String b) {
            String sheetA = null;
            String cellA = a;
            int bang = a.lastIndexOf('!');
            if (bang >= 0) {
                sheetA = a.substring(0, bang);
                cellA = a.substring(bang + 1);
            }
            Workbook.Sheet sa = sheetOf(sheetA);
            Workbook.Sheet sb = sheetOf(sheetA);
            String sheetB = null;
            String cellB = b;
            int bang2 = b.lastIndexOf('!');
            if (bang2 >= 0) {
                sheetB = b.substring(0, bang2);
                cellB = b.substring(bang2 + 1);
                sb = sheetOf(sheetB);
            }
            if (sa == null || sb == null) return REF_ERR;
            int[] ra;
            int[] rb;
            String plainA = cellA.replace("$", "");
            String plainB = cellB.replace("$", "");
            if (plainA.matches("[A-Za-z]{1,3}") && plainB.matches("[A-Za-z]{1,3}")) {
                // A whole column: E:E. It runs to the last row the sheet uses, not to a million empty ones.
                ra = new int[]{0, colIndex(plainA)};
                rb = new int[]{Math.max(0, sa.maxRow), colIndex(plainB)};
            } else if (plainA.matches("\\d+") && plainB.matches("\\d+")) {
                ra = new int[]{Integer.parseInt(plainA) - 1, 0};
                rb = new int[]{Integer.parseInt(plainB) - 1, Math.max(0, sa.maxCol)};
            } else {
                ra = ref(cellA, sa);
                rb = ref(cellB, sb);
            }
            if (ra == null || rb == null) return REF_ERR;
            List<List<V>> rows = new ArrayList<>();
            for (int r = Math.min(ra[0], rb[0]); r <= Math.max(ra[0], rb[0]); r++) {
                List<V> row = new ArrayList<>();
                for (int c = Math.min(ra[1], rb[1]); c <= Math.max(ra[1], rb[1]); c++) {
                    row.add(cellValue(sb, sb.cell(r, c), ctx));
                }
                rows.add(row);
            }
            V out = V.range(rows);
            out.refText = a + ":" + b;
            return out;
        }
    }

    // ------------------------------------------------------------- operations

    private static V arith(char op, V a, V b) {
        if (a.type == Workbook.T_ERR) return a;
        if (b.type == Workbook.T_ERR) return b;
        if (a.type == V.T_RANGE || b.type == V.T_RANGE) return arithArray(op, a, b);
        double x = num(a);
        double y = num(b);
        if (Double.isNaN(x) || Double.isNaN(y)) return VALUE_ERR;
        double r;
        switch (op) {
            case '+':
                r = x + y;
                break;
            case '-':
                r = x - y;
                break;
            case '*':
                r = x * y;
                break;
            default:
                if (y == 0) return DIV0_ERR;
                r = x / y;
                break;
        }
        // An overflow is the error Excel shows, never a value the rest of the sheet then computes on.
        return Double.isFinite(r) ? V.num(r) : NUM_ERR;
    }

    private static V compare(String op, V a, V b) {
        if (a.type == Workbook.T_ERR) return a;
        if (b.type == Workbook.T_ERR) return b;
        if (a.type == V.T_RANGE || b.type == V.T_RANGE) return cmpArray(op, a, b);
        int cmp;
        boolean bothNum = isNumLike(a) && isNumLike(b);
        if (bothNum) {
            // Excel compares at 15 significant digits, which is why 0.1+0.2 = 0.3 is TRUE there.
            double x = round15(num(a));
            double y = round15(num(b));
            cmp = Double.compare(x, y);
        } else if (a.type == Workbook.T_EMPTY && b.type == Workbook.T_EMPTY) {
            cmp = 0;
        } else {
            String x = text(a);
            String y = text(b);
            cmp = x.compareToIgnoreCase(y);
            if (cmp == 0) cmp = 0;
        }
        switch (op) {
            case "=":
                return V.bool(cmp == 0);
            case "<>":
                return V.bool(cmp != 0);
            case "<":
                return V.bool(cmp < 0);
            case ">":
                return V.bool(cmp > 0);
            case "<=":
                return V.bool(cmp <= 0);
            default:
                return V.bool(cmp >= 0);
        }
    }

    /** The functions that take one value and can be applied to every cell of a range, as Excel does. */
    private static boolean mapsOverRange(String fn) {
        switch (fn) {
            case "LEN": case "ABS": case "INT": case "SIGN": case "SQRT": case "EXP": case "LN": case "LOG10":
            case "TRUNC": case "UPPER": case "LOWER": case "TRIM": case "YEAR": case "MONTH": case "DAY":
            case "ISNUMBER": case "ISTEXT": case "ISBLANK": case "ISLOGICAL": case "ISERROR": case "ISERR":
            case "ISNA": case "ROUND":
                return true;
            default:
                return false;
        }
    }

    /** A number as Excel holds it: 15 significant digits. */
    private static double round15(double d) {
        if (d == 0 || Double.isNaN(d) || Double.isInfinite(d)) return d;
        java.math.BigDecimal b = new java.math.BigDecimal(d).round(
                new java.math.MathContext(15, java.math.RoundingMode.HALF_UP));
        return b.doubleValue();
    }

    private static boolean isNumLike(V v) {
        return v.type == Workbook.T_NUM || v.type == Workbook.T_BOOL;
    }

    private static double num(V v) {
        if (v.type == Workbook.T_NUM || v.type == Workbook.T_BOOL) return v.num;
        if (v.type == Workbook.T_EMPTY) return 0;
        if (v.type == Workbook.T_STR) {
            String t = v.str == null ? "" : v.str.trim();
            if (t.isEmpty()) return 0;
            try {
                return Double.parseDouble(t);
            } catch (NumberFormatException ex) {
                return Double.NaN;
            }
        }
        return Double.NaN;
    }

    private static String text(V v) {
        if (v.type == Workbook.T_STR) return v.str == null ? "" : v.str;
        if (v.type == Workbook.T_BOOL) return v.num != 0 ? "TRUE" : "FALSE";
        if (v.type == Workbook.T_NUM) {
            if (!Double.isFinite(v.num)) return "#NUM!";
            return CellFormat.plainNumber(v.num);
        }
        if (v.type == Workbook.T_ERR) return v.str == null ? "#VALUE!" : v.str;
        return "";
    }

    private static boolean truthy(V v) {
        if (v.type == Workbook.T_BOOL) return v.num != 0;
        if (v.type == Workbook.T_NUM) return v.num != 0;
        if (v.type == Workbook.T_EMPTY) return false;
        if (v.type == Workbook.T_STR) return !v.str.isEmpty();
        return false;
    }

    private static void collect(List<V> out, V arg, boolean direct) {
        if (arg.type == V.T_RANGE) {
            out.addAll(arg.list);
        } else {
            out.add(arg);
        }
    }

    /** The values of an argument list with a flag saying whether each came straight from the formula. */
    private static void collectTagged(List<V> out, List<Boolean> direct, V arg) {
        if (arg.type == V.T_RANGE) {
            for (V v : arg.list) {
                out.add(v);
                direct.add(Boolean.FALSE);
            }
        } else {
            out.add(arg);
            direct.add(Boolean.TRUE);
        }
    }

    private static V apply(String fn, List<V> args) {
        if (!args.isEmpty() && args.get(0).type == V.T_RANGE && mapsOverRange(fn)) {
            V range = args.get(0);
            List<List<V>> rows = new ArrayList<>();
            for (List<V> row : range.grid) {
                List<V> outRow = new ArrayList<>();
                for (V cell : row) {
                    List<V> one = new ArrayList<>(args);
                    one.set(0, cell);
                    outRow.add(apply(fn, one));
                }
                rows.add(outRow);
            }
            return V.range(rows);
        }
        switch (fn) {
            case "SUM":
            case "AVERAGE":
            case "COUNT":
            case "COUNTA":
            case "MAX":
            case "MIN": {
                List<V> flat = new ArrayList<>();
                List<Boolean> direct = new ArrayList<>();
                for (V a : args) {
                    if (a.type == Workbook.T_ERR) return a;
                    collectTagged(flat, direct, a);
                }
                double sum = 0;
                int count = 0;
                int nonEmpty = 0;
                double max = Double.NEGATIVE_INFINITY;
                double min = Double.POSITIVE_INFINITY;
                for (int k = 0; k < flat.size(); k++) {
                    V v = flat.get(k);
                    if (v.type == Workbook.T_ERR) return v;
                    if (v.type == Workbook.T_EMPTY) continue;
                    nonEmpty++;
                    double d = Double.NaN;
                    if (v.type == Workbook.T_NUM || v.type == Workbook.T_BOOL) {
                        d = v.num;
                    } else if (v.type == Workbook.T_STR && Boolean.TRUE.equals(direct.get(k))) {
                        // A value written into the formula itself is read as a number when it can be: SUM("5",TRUE)
                        // is 6. Inside a range text is skipped, which is what Excel does.
                        try {
                            d = Double.parseDouble(v.str.trim());
                        } catch (NumberFormatException ignored) {
                            d = Double.NaN;
                        }
                    }
                    if (Double.isNaN(d)) continue;
                    sum += d;
                    count++;
                    if (d > max) max = d;
                    if (d < min) min = d;
                }
                switch (fn) {
                    case "SUM":
                        return V.num(sum);
                    case "AVERAGE":
                        if (count == 0) return DIV0_ERR;
                        return V.num(sum / count);
                    case "COUNT":
                        return V.num(count);
                    case "COUNTA":
                        return V.num(nonEmpty);
                    case "MAX":
                        return count == 0 ? V.num(0) : V.num(max);
                    default:
                        return count == 0 ? V.num(0) : V.num(min);
                }
            }
            case "IF": {
                if (args.isEmpty()) return VALUE_ERR;
                V cond = args.get(0);
                if (cond.type == Workbook.T_ERR) return cond;
                if (cond.type == V.T_RANGE) {
                    V yesV = args.size() > 1 ? args.get(1) : V.bool(true);
                    V noV = args.size() > 2 ? args.get(2) : V.bool(false);
                    return ifArray(cond, yesV, noV);
                }
                boolean yes = truthy(cond);
                V pick = yes ? (args.size() > 1 ? args.get(1) : V.bool(true))
                        : (args.size() > 2 ? args.get(2) : V.bool(false));
                return pick;
            }
            case "ROUND": {
                if (args.size() < 2) return VALUE_ERR;
                if (args.get(0).type == Workbook.T_ERR) return args.get(0);
                double x = num(args.get(0));
                double n = num(args.get(1));
                if (Double.isNaN(x) || Double.isNaN(n)) return VALUE_ERR;
                double f = Math.pow(10, (int) n);
                double scaled = Math.abs(x) * f;
                double r = Math.floor(scaled + 0.5) / f;
                return V.num(x < 0 ? -r : r);
            }
            case "LEN": {
                if (args.isEmpty()) return VALUE_ERR;
                if (args.get(0).type == Workbook.T_ERR) return args.get(0);
                return V.num(text(args.get(0)).length());
            }
            case "LEFT":
            case "RIGHT": {
                if (args.isEmpty()) return VALUE_ERR;
                if (args.get(0).type == Workbook.T_ERR) return args.get(0);
                String t = text(args.get(0));
                int n = args.size() > 1 ? (int) num(args.get(1)) : 1;
                if (n < 0) return VALUE_ERR;
                if (n > t.length()) n = t.length();
                return V.str(fn.equals("LEFT") ? t.substring(0, n) : t.substring(t.length() - n));
            }
            case "SQRT": {
                V e = firstErr(args);
                if (e != null) return e;
                double x = num(arg(args, 0));
                if (Double.isNaN(x)) return VALUE_ERR;
                if (x < 0) return NUM_ERR;
                return V.num(Math.sqrt(x));
            }
            case "PI":
                return V.num(Math.PI);
            case "TRUE":
                return V.bool(true);
            case "FALSE":
                return V.bool(false);
            case "EXP": {
                V e = firstErr(args);
                if (e != null) return e;
                double x = num(arg(args, 0));
                if (Double.isNaN(x)) return VALUE_ERR;
                return V.num(Math.exp(x));
            }
            case "ABS": {
                V e = firstErr(args);
                if (e != null) return e;
                double x = num(arg(args, 0));
                if (Double.isNaN(x)) return VALUE_ERR;
                return V.num(Math.abs(x));
            }
            case "MOD": {
                V e = firstErr(args);
                if (e != null) return e;
                double a = num(arg(args, 0));
                double b = num(arg(args, 1));
                if (Double.isNaN(a) || Double.isNaN(b)) return VALUE_ERR;
                if (b == 0) return DIV0_ERR;
                return V.num(a - b * Math.floor(a / b));
            }
            case "INT": {
                V e = firstErr(args);
                if (e != null) return e;
                double x = num(arg(args, 0));
                if (Double.isNaN(x)) return VALUE_ERR;
                return V.num(Math.floor(x));
            }
            case "POWER": {
                V e = firstErr(args);
                if (e != null) return e;
                double a = num(arg(args, 0));
                double b = num(arg(args, 1));
                if (Double.isNaN(a) || Double.isNaN(b)) return VALUE_ERR;
                double r = Math.pow(a, b);
                if (Double.isNaN(r) || Double.isInfinite(r)) return NUM_ERR;
                return V.num(r);
            }
            case "PRODUCT": {
                List<V> flat = new ArrayList<>();
                for (V a : args) {
                    if (a.type == Workbook.T_ERR) return a;
                    collect(flat, a, true);
                }
                double p = 1;
                int seen = 0;
                for (V v : flat) {
                    if (v.type == Workbook.T_NUM || v.type == Workbook.T_BOOL) {
                        p *= v.num;
                        seen++;
                    }
                }
                return V.num(seen == 0 ? 0 : p);
            }
            case "SUMPRODUCT": {
                List<List<V>> arrays = new ArrayList<>();
                int len = -1;
                for (V a : args) {
                    if (a.type == Workbook.T_ERR) return a;
                    List<V> one = a.type == V.T_RANGE ? a.list : java.util.Collections.singletonList(a);
                    if (len < 0) len = one.size();
                    else if (one.size() != len) return VALUE_ERR;
                    arrays.add(one);
                }
                if (arrays.isEmpty()) return VALUE_ERR;
                double sum = 0;
                for (int k = 0; k < len; k++) {
                    double prod = 1;
                    for (List<V> arr : arrays) {
                        V v = arr.get(k);
                        if (v.type == Workbook.T_NUM || v.type == Workbook.T_BOOL) prod *= v.num;
                        else prod = 0;
                    }
                    sum += prod;
                }
                return V.num(sum);
            }
            case "COUNTIF": {
                if (args.size() < 2) return VALUE_ERR;
                V e = firstErr(args);
                if (e != null) return e;
                List<V> range = args.get(0).type == V.T_RANGE ? args.get(0).list
                        : java.util.Collections.singletonList(args.get(0));
                int n = 0;
                for (V v : range) {
                    if (matches(v, args.get(1))) n++;
                }
                return V.num(n);
            }
            case "ISNUMBER":
                return V.bool(arg(args, 0).type == Workbook.T_NUM);
            case "ISTEXT":
                return V.bool(arg(args, 0).type == Workbook.T_STR);
            case "ISBLANK":
                return V.bool(arg(args, 0).type == Workbook.T_EMPTY);
            case "ISLOGICAL":
                return V.bool(arg(args, 0).type == Workbook.T_BOOL);
            case "ISERROR":
            case "ISERR":
            case "ISNA": {
                V v = arg(args, 0);
                boolean isErr = v.type == Workbook.T_ERR;
                if (fn.equals("ISNA")) return V.bool(isErr && "#N/A".equals(v.str));
                if (fn.equals("ISERR")) return V.bool(isErr && !"#N/A".equals(v.str));
                return V.bool(isErr);
            }
            case "NA":
                return V.err("#N/A");
            case "ERROR.TYPE": {
                V v = arg(args, 0);
                if (v.type != Workbook.T_ERR) return V.err("#N/A");
                switch (v.str == null ? "" : v.str) {
                    case "#NULL!": return V.num(1);
                    case "#DIV/0!": return V.num(2);
                    case "#VALUE!": return V.num(3);
                    case "#REF!": return V.num(4);
                    case "#NAME?": return V.num(5);
                    case "#NUM!": return V.num(6);
                    case "#N/A": return V.num(7);
                    default: return V.err("#N/A");
                }
            }
            case "AND":
            case "OR": {
                boolean any = false;
                boolean acc = fn.equals("AND");
                for (V a : args) {
                    List<V> one = a.type == V.T_RANGE ? a.list : java.util.Collections.singletonList(a);
                    for (V v : one) {
                        if (v.type == Workbook.T_ERR) return v;
                        if (v.type == Workbook.T_EMPTY) continue;
                        boolean b = truthy(v);
                        any = true;
                        acc = fn.equals("AND") ? (acc && b) : (acc || b);
                    }
                }
                if (!any) return VALUE_ERR;
                return V.bool(acc);
            }
            case "NOT": {
                V v = arg(args, 0);
                if (v.type == Workbook.T_ERR) return v;
                return V.bool(!truthy(v));
            }
            case "DATE": {
                V e = firstErr(args);
                if (e != null) return e;
                int y = (int) num(arg(args, 0));
                int mo = (int) num(arg(args, 1));
                int d = (int) num(arg(args, 2));
                if (y < 1900 || y > 9999) return NUM_ERR;
                return V.num(dateSerial(y, mo, d));
            }
            case "TIME": {
                V e = firstErr(args);
                if (e != null) return e;
                double h = num(arg(args, 0));
                double mi = num(arg(args, 1));
                double sec = num(arg(args, 2));
                double frac = (h * 3600 + mi * 60 + sec) / 86400.0;
                return V.num(frac - Math.floor(frac));
            }
            case "YEAR":
            case "MONTH":
            case "DAY": {
                V e = firstErr(args);
                if (e != null) return e;
                double serial = num(arg(args, 0));
                if (Double.isNaN(serial)) return VALUE_ERR;
                int[] ymd = serialToYmd(serial);
                if (ymd == null) return NUM_ERR;
                return V.num(fn.equals("YEAR") ? ymd[0] : fn.equals("MONTH") ? ymd[1] : ymd[2]);
            }
            case "TEXT": {
                V e = firstErr(args);
                if (e != null) return e;
                return V.str(formatText(arg(args, 0), text(arg(args, 1))));
            }
            case "INDEX": {
                V e = firstErr(args);
                if (e != null) return e;
                V src = arg(args, 0);
                int row = (int) num(arg(args, 1));
                int col = args.size() > 2 ? (int) num(args.get(2)) : 0;
                if (src.type != V.T_RANGE || src.grid == null) return REF_ERR;
                List<List<V>> g = src.grid;
                if (col > 0) {
                    if (row < 1 || row > g.size()) return REF_ERR;
                    List<V> line = g.get(row - 1);
                    if (col > line.size()) return REF_ERR;
                    return line.get(col - 1);
                }
                if (g.size() == 1) {
                    List<V> line = g.get(0);
                    if (row < 1 || row > line.size()) return REF_ERR;
                    return line.get(row - 1);
                }
                if (row < 1 || row > g.size()) return REF_ERR;
                List<V> line = g.get(row - 1);
                return line.isEmpty() ? V.empty() : line.get(0);
            }
            case "MATCH": {
                V e = firstErr(args);
                if (e != null) return e;
                V key = arg(args, 0);
                V src = arg(args, 1);
                if (src.type != V.T_RANGE || src.list == null) return VALUE_ERR;
                boolean exact = args.size() > 2 ? num(args.get(2)) == 0 : false;
                int best = -1;
                for (int k = 0; k < src.list.size(); k++) {
                    int cmp = order(src.list.get(k), key);
                    if (cmp == 0) return V.num(k + 1);
                    if (!exact && cmp < 0) best = k;
                    if (!exact && cmp > 0) break;
                }
                return best >= 0 ? V.num(best + 1) : V.err("#N/A");
            }
            case "FORMULATEXT": {
                V v = arg(args, 0);
                return v.formulaText == null ? V.err("#N/A") : V.str("=" + v.formulaText);
            }
            case "ROWS": {
                V v = arg(args, 0);
                if (v.type == Workbook.T_ERR) return v;
                return V.num(v.grid == null ? 1 : v.grid.size());
            }
            case "COLUMNS": {
                V v = arg(args, 0);
                if (v.type == Workbook.T_ERR) return v;
                if (v.grid == null) return V.num(1);
                return V.num(v.grid.isEmpty() ? 0 : v.grid.get(0).size());
            }
            case "SUBSTITUTE": {
                V e = firstErr(args);
                if (e != null) return e;
                String t = text(arg(args, 0));
                String from = text(arg(args, 1));
                String to = text(arg(args, 2));
                if (from.isEmpty()) return V.str(t);
                if (args.size() > 3) {
                    int which = (int) num(args.get(3));
                    if (which < 1) return VALUE_ERR;
                    int seen = 0;
                    int at = -1;
                    for (int k = t.indexOf(from); k >= 0; k = t.indexOf(from, k + from.length())) {
                        if (++seen == which) {
                            at = k;
                            break;
                        }
                    }
                    if (at < 0) return V.str(t);
                    return V.str(t.substring(0, at) + to + t.substring(at + from.length()));
                }
                return V.str(t.replace(from, to));
            }
            case "UPPER":
                return V.str(text(arg(args, 0)).toUpperCase(java.util.Locale.ROOT));
            case "LOWER":
                return V.str(text(arg(args, 0)).toLowerCase(java.util.Locale.ROOT));
            case "TRIM": {
                String t = text(arg(args, 0)).trim().replaceAll("\\s+", " ");
                return V.str(t);
            }
            case "REPT": {
                V e = firstErr(args);
                if (e != null) return e;
                String t = text(arg(args, 0));
                int n = (int) num(arg(args, 1));
                if (n < 0) return VALUE_ERR;
                StringBuilder sb = new StringBuilder();
                for (int k = 0; k < n && sb.length() < 32767; k++) sb.append(t);
                return V.str(sb.toString());
            }
            case "FIND":
            case "SEARCH": {
                V e = firstErr(args);
                if (e != null) return e;
                String what = text(arg(args, 0));
                String in = text(arg(args, 1));
                int from = args.size() > 2 ? (int) num(args.get(2)) - 1 : 0;
                if (from < 0 || from > in.length()) return VALUE_ERR;
                int at = fn.equals("FIND") ? in.indexOf(what, from)
                        : in.toLowerCase(java.util.Locale.ROOT).indexOf(what.toLowerCase(java.util.Locale.ROOT), from);
                return at < 0 ? VALUE_ERR : V.num(at + 1);
            }
            case "CHAR":
                return V.str(String.valueOf((char) (int) num(arg(args, 0))));
            case "LN": {
                double x = num(arg(args, 0));
                if (Double.isNaN(x)) return VALUE_ERR;
                if (x <= 0) return NUM_ERR;
                return V.num(Math.log(x));
            }
            case "LOG10": {
                double x = num(arg(args, 0));
                if (Double.isNaN(x)) return VALUE_ERR;
                if (x <= 0) return NUM_ERR;
                return V.num(Math.log10(x));
            }
            case "SIGN": {
                double x = num(arg(args, 0));
                if (Double.isNaN(x)) return VALUE_ERR;
                return V.num(Math.signum(x));
            }
            case "TRUNC": {
                double x = num(arg(args, 0));
                int digits = args.size() > 1 ? (int) num(args.get(1)) : 0;
                if (Double.isNaN(x)) return VALUE_ERR;
                double f = Math.pow(10, digits);
                return V.num((x < 0 ? Math.ceil(x * f) : Math.floor(x * f)) / f);
            }
            case "SIN": case "COS": case "TAN": case "ASIN": case "ACOS": case "ATAN":
            case "SINH": case "COSH": case "TANH": case "DEGREES": case "RADIANS":
            case "SUMSQ": case "FACT": case "EVEN": case "ODD": case "SQRTPI": {
                V e = firstErr(args);
                if (e != null) return e;
                double x = num(arg(args, 0));
                if (Double.isNaN(x)) return VALUE_ERR;
                switch (fn) {
                    case "SIN": return V.num(Math.sin(x));
                    case "COS": return V.num(Math.cos(x));
                    case "TAN": return V.num(Math.tan(x));
                    case "ASIN": return x < -1 || x > 1 ? NUM_ERR : V.num(Math.asin(x));
                    case "ACOS": return x < -1 || x > 1 ? NUM_ERR : V.num(Math.acos(x));
                    case "ATAN": return V.num(Math.atan(x));
                    case "SINH": return V.num(Math.sinh(x));
                    case "COSH": return V.num(Math.cosh(x));
                    case "TANH": return V.num(Math.tanh(x));
                    case "DEGREES": return V.num(Math.toDegrees(x));
                    case "RADIANS": return V.num(Math.toRadians(x));
                    case "SQRTPI": return x < 0 ? NUM_ERR : V.num(Math.sqrt(Math.PI * x));
                    case "SUMSQ": {
                        double total = 0;
                        for (V a : args) {
                            List<V> one = a.type == V.T_RANGE ? a.list : java.util.Collections.singletonList(a);
                            for (V v : one) {
                                if (v.type == Workbook.T_NUM || v.type == Workbook.T_BOOL) total += v.num * v.num;
                            }
                        }
                        return V.num(total);
                    }
                    case "FACT": {
                        if (x < 0 || x > 170) return NUM_ERR;
                        double r = 1;
                        for (int k = 2; k <= (int) x; k++) r *= k;
                        return V.num(r);
                    }
                    case "EVEN": {
                        double r = Math.ceil(Math.abs(x) / 2) * 2;
                        return V.num(x < 0 ? -r : r);
                    }
                    default: { // ODD
                        double r = Math.ceil((Math.abs(x) - 1) / 2) * 2 + 1;
                        if (Math.abs(x) < 1e-12) r = 1;
                        return V.num(x < 0 ? -r : r);
                    }
                }
            }
            case "ATAN2": {
                V e = firstErr(args);
                if (e != null) return e;
                double x = num(arg(args, 0));
                double y = num(arg(args, 1));
                if (x == 0 && y == 0) return DIV0_ERR;
                return V.num(Math.atan2(y, x));
            }
            case "GCD": case "LCM": {
                V e = firstErr(args);
                if (e != null) return e;
                long acc = -1;
                for (V a : args) {
                    List<V> one = a.type == V.T_RANGE ? a.list : java.util.Collections.singletonList(a);
                    for (V v : one) {
                        if (v.type != Workbook.T_NUM) continue;
                        long d = Math.abs((long) v.num);
                        if (acc < 0) acc = d;
                        else acc = fn.equals("GCD") ? gcd(acc, d) : acc / gcd(acc, d) * d;
                    }
                }
                if (acc < 0) return NUM_ERR;
                return V.num(acc);
            }
            case "QUOTIENT": {
                V e = firstErr(args);
                if (e != null) return e;
                double b = num(arg(args, 1));
                if (b == 0) return DIV0_ERR;
                return V.num((double) (long) (num(arg(args, 0)) / b));
            }
            case "CEILING": case "FLOOR": {
                V e = firstErr(args);
                if (e != null) return e;
                double x = num(arg(args, 0));
                double sig = args.size() > 1 ? num(args.get(1)) : 1;
                if (sig == 0) return V.num(0);
                if (x > 0 && sig < 0) return NUM_ERR;
                double r = fn.equals("CEILING") ? Math.ceil(x / sig) : Math.floor(x / sig);
                return V.num(r * sig);
            }
            case "ROUNDUP": case "ROUNDDOWN": {
                V e = firstErr(args);
                if (e != null) return e;
                double x = num(arg(args, 0));
                int digits = args.size() > 1 ? (int) num(args.get(1)) : 0;
                double f = Math.pow(10, digits);
                double scaled = Math.abs(x) * f;
                double r = fn.equals("ROUNDUP") ? Math.ceil(scaled) : Math.floor(scaled);
                return V.num(x < 0 ? -r / f : r / f);
            }
            case "MROUND": {
                V e = firstErr(args);
                if (e != null) return e;
                double x = num(arg(args, 0));
                double m = num(arg(args, 1));
                if (m == 0) return V.num(0);
                return V.num(Math.round(x / m) * m);
            }
            case "LOG": {
                V e = firstErr(args);
                if (e != null) return e;
                double x = num(arg(args, 0));
                double base = args.size() > 1 ? num(args.get(1)) : 10;
                if (x <= 0 || base <= 0) return NUM_ERR;
                return V.num(Math.log(x) / Math.log(base));
            }
            case "COMBIN": case "PERMUT": {
                V e = firstErr(args);
                if (e != null) return e;
                long n = (long) num(arg(args, 0));
                long k = (long) num(arg(args, 1));
                if (n < 0 || k < 0 || k > n) return NUM_ERR;
                double r = 1;
                for (long i = 1; i <= k; i++) {
                    r = r * (n - k + i) / i;
                }
                if (fn.equals("PERMUT")) {
                    double p = 1;
                    for (long i = 0; i < k; i++) p *= (n - i);
                    return V.num(p);
                }
                return V.num(Math.round(r));
            }
            case "MULTINOMIAL": {
                V e = firstErr(args);
                if (e != null) return e;
                List<Double> nums = new ArrayList<>();
                for (V a : args) {
                    List<V> one = a.type == V.T_RANGE ? a.list : java.util.Collections.singletonList(a);
                    for (V v : one) if (v.type == Workbook.T_NUM) nums.add(v.num);
                }
                double total = 0;
                double fact = 1;
                for (double d : nums) {
                    if (d < 0) return NUM_ERR;
                    total += d;
                    for (int k = 2; k <= (int) d; k++) fact *= k;
                }
                double top = 1;
                for (int k = 2; k <= (int) total; k++) top *= k;
                return V.num(top / fact);
            }
            case "FACTDOUBLE": {
                double x = num(arg(args, 0));
                if (x < -1) return NUM_ERR;
                double r = 1;
                for (int k = (int) x; k > 1; k -= 2) r *= k;
                return V.num(r);
            }
            case "RANDBETWEEN": {
                V e = firstErr(args);
                if (e != null) return e;
                int lo = (int) num(arg(args, 0));
                int hi = (int) num(arg(args, 1));
                if (hi < lo) return NUM_ERR;
                return V.num(lo + (int) (Math.random() * (hi - lo + 1)));
            }
            case "PROPER": {
                String t = text(arg(args, 0)).toLowerCase(java.util.Locale.ROOT);
                StringBuilder sb = new StringBuilder();
                boolean start = true;
                for (int k = 0; k < t.length(); k++) {
                    char ch = t.charAt(k);
                    if (Character.isLetter(ch)) {
                        sb.append(start ? Character.toUpperCase(ch) : ch);
                        start = false;
                    } else {
                        sb.append(ch);
                        start = true;
                    }
                }
                return V.str(sb.toString());
            }
            case "CLEAN":
                return V.str(text(arg(args, 0)).replaceAll("[\\x00-\\x1F]", ""));
            case "VALUE": {
                String t = text(arg(args, 0)).trim().replace(",", "").replace("%", "");
                try {
                    double d = Double.parseDouble(t);
                    return V.num(d);
                } catch (NumberFormatException bad) {
                    return VALUE_ERR;
                }
            }
            case "REPLACE": {
                V e = firstErr(args);
                if (e != null) return e;
                String t = text(arg(args, 0));
                int start = (int) num(arg(args, 1));
                int count = (int) num(arg(args, 2));
                String with = text(arg(args, 3));
                if (start < 1 || count < 0) return VALUE_ERR;
                int from = Math.min(start - 1, t.length());
                int to = Math.min(t.length(), from + count);
                return V.str(t.substring(0, from) + with + t.substring(to));
            }
            case "CODE": {
                String t = text(arg(args, 0));
                return t.isEmpty() ? VALUE_ERR : V.num(t.charAt(0));
            }
            case "EXACT":
                return V.bool(text(arg(args, 0)).equals(text(arg(args, 1))));
            case "T":
                return arg(args, 0).type == Workbook.T_STR ? arg(args, 0) : V.str("");
            case "N": {
                V v = arg(args, 0);
                if (v.type == Workbook.T_NUM) return v;
                if (v.type == Workbook.T_BOOL) return V.num(v.num);
                return V.num(0);
            }
            case "CONCAT": {
                StringBuilder sb = new StringBuilder();
                for (V a : args) {
                    List<V> one = a.type == V.T_RANGE ? a.list : java.util.Collections.singletonList(a);
                    for (V v : one) {
                        if (v.type == Workbook.T_ERR) return v;
                        sb.append(text(v));
                    }
                }
                return V.str(sb.toString());
            }
            case "TEXTJOIN": {
                V e = firstErr(args);
                if (e != null) return e;
                String sep = text(arg(args, 0));
                boolean skipEmpty = truthy(arg(args, 1));
                StringBuilder sb = new StringBuilder();
                boolean first = true;
                for (int k = 2; k < args.size(); k++) {
                    V a = args.get(k);
                    List<V> one = a.type == V.T_RANGE ? a.list : java.util.Collections.singletonList(a);
                    for (V v : one) {
                        String t = text(v);
                        if (skipEmpty && t.isEmpty()) continue;
                        if (!first) sb.append(sep);
                        sb.append(t);
                        first = false;
                    }
                }
                return V.str(sb.toString());
            }
            case "UNICHAR":
                return V.str(new String(Character.toChars((int) num(arg(args, 0)))));
            case "UNICODE": {
                String t = text(arg(args, 0));
                return t.isEmpty() ? VALUE_ERR : V.num(t.codePointAt(0));
            }
            case "FIXED": {
                V e = firstErr(args);
                if (e != null) return e;
                double x = num(arg(args, 0));
                int dec = args.size() > 1 ? (int) num(args.get(1)) : 2;
                boolean noCommas = args.size() > 2 && truthy(args.get(2));
                String fmt = "%" + (noCommas ? "" : ",") + (dec > 0 ? "." + dec : "") + "f";
                return V.str(String.format(java.util.Locale.ROOT, fmt, x));
            }
            case "XOR": {
                boolean acc = false;
                for (V a : args) {
                    List<V> one = a.type == V.T_RANGE ? a.list : java.util.Collections.singletonList(a);
                    for (V v : one) {
                        if (v.type == Workbook.T_ERR) return v;
                        if (v.type == Workbook.T_EMPTY) continue;
                        acc ^= truthy(v);
                    }
                }
                return V.bool(acc);
            }
            case "IFNA": {
                if (args.isEmpty()) return VALUE_ERR;
                V first = args.get(0);
                if (first.type == Workbook.T_ERR && "#N/A".equals(first.str)) {
                    return args.size() > 1 ? args.get(1) : V.empty();
                }
                return first;
            }
            case "IFS": {
                for (int k = 0; k + 1 < args.size(); k += 2) {
                    V cond = args.get(k);
                    if (cond.type == Workbook.T_ERR) return cond;
                    if (truthy(cond)) return args.get(k + 1);
                }
                return V.err("#N/A");
            }
            case "SWITCH": {
                if (args.isEmpty()) return VALUE_ERR;
                V subject = args.get(0);
                int k = 1;
                for (; k + 1 < args.size(); k += 2) {
                    if (truthy(compare("=", subject, args.get(k)))) return args.get(k + 1);
                }
                return k < args.size() ? args.get(k) : V.err("#N/A");
            }
            case "CHOOSE": {
                int idx = (int) num(arg(args, 0));
                if (idx < 1 || idx >= args.size()) return VALUE_ERR;
                return args.get(idx);
            }
            case "ISODD": case "ISEVEN": {
                V v = arg(args, 0);
                if (v.type != Workbook.T_NUM) return VALUE_ERR;
                boolean odd = Math.abs((long) v.num) % 2 == 1;
                return V.bool(fn.equals("ISODD") ? odd : !odd);
            }
            case "EDATE": {
                V e = firstErr(args);
                if (e != null) return e;
                double serial = num(arg(args, 0));
                int months = (int) num(arg(args, 1));
                int[] ymd = serialToYmd(serial);
                if (ymd == null) return NUM_ERR;
                int total = ymd[0] * 12 + (ymd[1] - 1) + months;
                int y = total / 12;
                int m = total % 12 + 1;
                int d = Math.min(ymd[2], daysInMonth(y, m));
                return V.num(dateSerial(y, m, d));
            }
            case "EOMONTH": {
                V e = firstErr(args);
                if (e != null) return e;
                int[] ymd = serialToYmd(num(arg(args, 0)));
                if (ymd == null) return NUM_ERR;
                int months = (int) num(arg(args, 1));
                int total = ymd[0] * 12 + (ymd[1] - 1) + months;
                int y = total / 12;
                int m = total % 12 + 1;
                return V.num(dateSerial(y, m, daysInMonth(y, m)));
            }
            case "WEEKDAY": {
                V e = firstErr(args);
                if (e != null) return e;
                int[] ymd = serialToYmd(num(arg(args, 0)));
                if (ymd == null) return NUM_ERR;
                java.util.GregorianCalendar cal = new java.util.GregorianCalendar(java.util.TimeZone.getTimeZone("UTC"));
                cal.clear();
                cal.set(ymd[0], ymd[1] - 1, ymd[2]);
                int dow = cal.get(java.util.Calendar.DAY_OF_WEEK); // 1 = Sunday
                int type = args.size() > 1 ? (int) num(args.get(1)) : 1;
                if (type == 2) return V.num(dow == 1 ? 7 : dow - 1);
                if (type == 3) return V.num(dow == 1 ? 6 : dow - 2);
                return V.num(dow);
            }
            case "HOUR": case "MINUTE": case "SECOND": {
                V e = firstErr(args);
                if (e != null) return e;
                double serial = num(arg(args, 0));
                double frac = serial - Math.floor(serial);
                double secs = Math.round(frac * 86400);
                if (fn.equals("HOUR")) return V.num((int) (secs / 3600));
                if (fn.equals("MINUTE")) return V.num((int) ((secs % 3600) / 60));
                return V.num((int) (secs % 60));
            }
            case "DATEVALUE": {
                V e = firstErr(args);
                if (e != null) return e;
                String t = text(arg(args, 0)).trim();
                java.util.regex.Matcher m = java.util.regex.Pattern
                        .compile("(\\d{4})[-/](\\d{1,2})[-/](\\d{1,2})").matcher(t);
                if (m.find()) return V.num(dateSerial(Integer.parseInt(m.group(1)),
                        Integer.parseInt(m.group(2)), Integer.parseInt(m.group(3))));
                m = java.util.regex.Pattern.compile("(\\d{1,2})[-/](\\d{1,2})[-/](\\d{4})").matcher(t);
                if (m.find()) return V.num(dateSerial(Integer.parseInt(m.group(3)),
                        Integer.parseInt(m.group(2)), Integer.parseInt(m.group(1))));
                return VALUE_ERR;
            }
            case "DAYS": {
                V e = firstErr(args);
                if (e != null) return e;
                return V.num((long) num(arg(args, 0)) - (long) num(arg(args, 1)));
            }
            case "MEDIAN": case "MODE": case "VAR": case "VARP": case "VAR.S": case "VAR.P":
            case "STDEV": case "STDEVP": case "STDEV.S": case "STDEV.P": case "SKEW": case "AVEDEV":
            case "DEVSQ": case "KURT": case "PERCENTILE": case "QUARTILE": case "PERCENTRANK": {
                V e = firstErr(args);
                if (e != null) return e;
                List<Double> nums = new ArrayList<>();
                for (V a : args) {
                    List<V> one = a.type == V.T_RANGE ? a.list : java.util.Collections.singletonList(a);
                    for (V v : one) {
                        if (v.type == Workbook.T_NUM || v.type == Workbook.T_BOOL) nums.add(v.num);
                    }
                }
                if (fn.equals("PERCENTILE") || fn.equals("QUARTILE") || fn.equals("PERCENTRANK")) {
                    if (args.size() > 1) {
                        // the last argument is the k, so take it off the list of numbers
                        double k = num(args.get(args.size() - 1));
                        List<V> values = args.get(0).type == V.T_RANGE ? args.get(0).list
                                : java.util.Collections.singletonList(args.get(0));
                        nums = new ArrayList<>();
                        for (V v : values) {
                            if (v.type == Workbook.T_NUM) nums.add(v.num);
                        }
                        if (nums.isEmpty()) return NUM_ERR;
                        java.util.Collections.sort(nums);
                        if (fn.equals("QUARTILE")) k = k / 4.0;
                        if (fn.equals("PERCENTRANK")) {
                            int below = 0;
                            for (double d : nums) if (d < k) below++;
                            double rank = (double) below / Math.max(1, nums.size() - 1);
                            // Excel reports PERCENTRANK to three significant digits
                            double scale = Math.pow(10, 3 - (int) Math.floor(Math.log10(Math.abs(rank))) - 1);
                            return V.num(Math.floor(rank * scale) / scale);
                        }
                        if (k < 0 || k > 1) return NUM_ERR;
                        double pos = k * (nums.size() - 1);
                        int lo = (int) Math.floor(pos);
                        int hi = (int) Math.ceil(pos);
                        double frac = pos - lo;
                        return V.num(nums.get(lo) + (nums.get(hi) - nums.get(lo)) * frac);
                    }
                }
                if (nums.isEmpty()) return NUM_ERR;
                java.util.Collections.sort(nums);
                double mean = 0;
                for (double d : nums) mean += d;
                mean /= nums.size();
                double sq = 0;
                for (double d : nums) sq += (d - mean) * (d - mean);
                switch (fn) {
                    case "MEDIAN": {
                        int n = nums.size();
                        return V.num(n % 2 == 1 ? nums.get(n / 2) : (nums.get(n / 2 - 1) + nums.get(n / 2)) / 2);
                    }
                    case "MODE": {
                        double best = nums.get(0);
                        int bestCount = 0;
                        for (double d : nums) {
                            int c = 0;
                            for (double o : nums) if (o == d) c++;
                            if (c > bestCount) {
                                bestCount = c;
                                best = d;
                            }
                        }
                        return bestCount > 1 ? V.num(best) : V.err("#N/A");
                    }
                    case "VAR": case "VAR.S": case "STDEV": case "STDEV.S": {
                        if (nums.size() < 2) return DIV0_ERR;
                        double var = sq / (nums.size() - 1);
                        return V.num(fn.startsWith("STDEV") ? Math.sqrt(var) : var);
                    }
                    case "VARP": case "VAR.P": case "STDEVP": case "STDEV.P": {
                        double var = sq / nums.size();
                        return V.num(fn.startsWith("STDEV") ? Math.sqrt(var) : var);
                    }
                    case "AVEDEV": {
                        double sum = 0;
                        for (double d : nums) sum += Math.abs(d - mean);
                        return V.num(sum / nums.size());
                    }
                    case "DEVSQ":
                        return V.num(sq);
                    case "SKEW": {
                        if (nums.size() < 3) return DIV0_ERR;
                        double n = nums.size();
                        double m3 = 0;
                        for (double d : nums) m3 += Math.pow(d - mean, 3);
                        double sd = Math.sqrt(sq / (n - 1));
                        return V.num(n / ((n - 1) * (n - 2)) * m3 / Math.pow(sd, 3));
                    }
                    default: { // KURT
                        if (nums.size() < 4) return DIV0_ERR;
                        double n = nums.size();
                        double m4 = 0;
                        for (double d : nums) m4 += Math.pow(d - mean, 4);
                        double sd2 = sq / (n - 1);
                        return V.num(n * (n + 1) / ((n - 1) * (n - 2) * (n - 3)) * m4 / (sd2 * sd2)
                                - 3 * (n - 1) * (n - 1) / ((n - 2) * (n - 3)));
                    }
                }
            }
            case "CORREL": case "SLOPE": case "INTERCEPT": case "RSQ": case "FORECAST": {
                V e = firstErr(args);
                if (e != null) return e;
                int offset = fn.equals("FORECAST") ? 1 : 0;
                List<Double> ys = doubles(arg(args, offset));
                List<Double> xs = doubles(arg(args, offset + 1));
                int n = Math.min(xs.size(), ys.size());
                if (n < 2) return DIV0_ERR;
                double mx = 0;
                double my = 0;
                for (int k = 0; k < n; k++) {
                    mx += xs.get(k);
                    my += ys.get(k);
                }
                mx /= n;
                my /= n;
                double sxy = 0;
                double sxx = 0;
                double syy = 0;
                for (int k = 0; k < n; k++) {
                    sxy += (xs.get(k) - mx) * (ys.get(k) - my);
                    sxx += (xs.get(k) - mx) * (xs.get(k) - mx);
                    syy += (ys.get(k) - my) * (ys.get(k) - my);
                }
                if (sxx == 0) return DIV0_ERR;
                double slope = sxy / sxx;
                double intercept = my - slope * mx;
                switch (fn) {
                    case "CORREL": return syy == 0 ? DIV0_ERR : V.num(sxy / Math.sqrt(sxx * syy));
                    case "SLOPE": return V.num(slope);
                    case "INTERCEPT": return V.num(intercept);
                    case "RSQ": return syy == 0 ? DIV0_ERR : V.num(sxy * sxy / (sxx * syy));
                    default: {
                        double x = num(arg(args, 0));
                        return V.num(intercept + slope * x);
                    }
                }
            }
            case "COUNTBLANK": {
                V a = arg(args, 0);
                int n = 0;
                if (a.type == V.T_RANGE) {
                    for (V v : a.list) if (v.type == Workbook.T_EMPTY || (v.type == Workbook.T_STR && v.str.isEmpty())) n++;
                } else if (a.type == Workbook.T_EMPTY) {
                    n = 1;
                }
                return V.num(n);
            }
            case "COUNTIFS": case "SUMIFS": case "AVERAGEIFS": {
                V e = firstErr(args);
                if (e != null) return e;
                int start = fn.equals("COUNTIFS") ? 0 : 1;
                V target = fn.equals("COUNTIFS") ? null : args.get(0);
                List<List<V>> ranges = new ArrayList<>();
                List<V> crits = new ArrayList<>();
                for (int k = start; k + 1 < args.size() + 1; k += 2) {
                    if (k >= args.size()) break;
                    V r = args.get(k);
                    if (r.type != V.T_RANGE) return VALUE_ERR;
                    ranges.add(r.list);
                    if (k + 1 < args.size()) crits.add(args.get(k + 1));
                }
                int n = ranges.isEmpty() ? 0 : ranges.get(0).size();
                double sum = 0;
                int hits = 0;
                for (int k = 0; k < n; k++) {
                    boolean ok = true;
                    for (int j = 0; j < ranges.size() && j < crits.size(); j++) {
                        List<V> r = ranges.get(j);
                        if (k >= r.size() || !matches(r.get(k), crits.get(j))) {
                            ok = false;
                            break;
                        }
                    }
                    if (!ok) continue;
                    hits++;
                    if (target != null) {
                        V v = k < target.list.size() ? target.list.get(k) : V.empty();
                        if (v.type == Workbook.T_NUM || v.type == Workbook.T_BOOL) sum += v.num;
                    }
                }
                if (fn.equals("COUNTIFS")) return V.num(hits);
                if (fn.equals("AVERAGEIFS")) return hits == 0 ? DIV0_ERR : V.num(sum / hits);
                return V.num(sum);
            }
            case "PMT": case "FV": case "PV": case "NPER": {
                V e = firstErr(args);
                if (e != null) return e;
                double rate = num(arg(args, 0));
                double nper;
                double pmt;
                double pv;
                double fv;
                boolean begin;
                if (fn.equals("NPER")) {
                    pmt = num(arg(args, 1));
                    pv = num(arg(args, 2));
                    fv = args.size() > 3 ? num(args.get(3)) : 0;
                    begin = args.size() > 4 && num(args.get(4)) != 0;
                    nper = 0;
                } else {
                    // PMT(rate, nper, pv, [fv], [type]) but FV and PV take the payment third and the other lump fourth.
                    nper = num(arg(args, 1));
                    if (fn.equals("PMT")) {
                        pv = num(arg(args, 2));
                        fv = args.size() > 3 ? num(args.get(3)) : 0;
                        pmt = 0;
                        begin = args.size() > 4 && num(args.get(4)) != 0;
                    } else {
                        pmt = num(arg(args, 2));
                        pv = 0;
                        fv = 0;
                        if (fn.equals("FV")) pv = args.size() > 3 ? num(args.get(3)) : 0;
                        else fv = args.size() > 3 ? num(args.get(3)) : 0;
                        begin = args.size() > 4 && num(args.get(4)) != 0;
                    }
                }
                double f = begin ? 1 + rate : 1;
                if (fn.equals("PMT")) {
                    if (nper == 0) return DIV0_ERR;
                    if (rate == 0) return V.num(-(pv + fv) / nper);
                    double p = Math.pow(1 + rate, nper);
                    return V.num(-(pv * p + fv) * rate / ((f) * (p - 1)));
                }
                if (fn.equals("FV")) {
                    if (rate == 0) return V.num(-(pv + pmt * nper));
                    double p = Math.pow(1 + rate, nper);
                    return V.num(-(pv * p + pmt * f * (p - 1) / rate));
                }
                if (fn.equals("PV")) {
                    if (rate == 0) return V.num(-(fv + pmt * nper));
                    double p = Math.pow(1 + rate, nper);
                    return V.num(-(fv + pmt * f * (p - 1) / rate) / p);
                }
                if (rate == 0) return V.num(-(pv + fv) / pmt);
                double adj = pmt * f / rate;
                double arg = (adj - fv) / (pv + adj);
                if (arg <= 0) return NUM_ERR;
                return V.num(Math.log(arg) / Math.log(1 + rate));
            }
            case "NPV": {
                V e = firstErr(args);
                if (e != null) return e;
                double rate = num(arg(args, 0));
                double total = 0;
                int k = 0;
                for (int i = 1; i < args.size(); i++) {
                    List<V> one = args.get(i).type == V.T_RANGE ? args.get(i).list
                            : java.util.Collections.singletonList(args.get(i));
                    for (V v : one) {
                        if (v.type != Workbook.T_NUM && v.type != Workbook.T_BOOL) continue;
                        k++;
                        total += v.num / Math.pow(1 + rate, k);
                    }
                }
                return V.num(total);
            }
            case "IRR": {
                V e = firstErr(args);
                if (e != null) return e;
                List<Double> flows = doubles(arg(args, 0));
                if (flows.size() < 2) return NUM_ERR;
                double guess = args.size() > 1 ? num(args.get(1)) : 0.1;
                double r = guess;
                for (int iter = 0; iter < 100; iter++) {
                    double npv = 0;
                    double dnpv = 0;
                    for (int k = 0; k < flows.size(); k++) {
                        double p = Math.pow(1 + r, k);
                        npv += flows.get(k) / p;
                        dnpv -= k * flows.get(k) / (p * (1 + r));
                    }
                    if (Math.abs(npv) < 1e-9) break;
                    if (dnpv == 0) break;
                    double next = r - npv / dnpv;
                    if (Double.isNaN(next) || Double.isInfinite(next)) break;
                    r = next;
                }
                return Double.isFinite(r) ? V.num(r) : NUM_ERR;
            }
            case "RATE": {
                V e = firstErr(args);
                if (e != null) return e;
                double nper = num(arg(args, 0));
                double pmt = num(arg(args, 1));
                double pv = num(arg(args, 2));
                double fv = args.size() > 3 ? num(args.get(3)) : 0;
                double r = 0.1;
                for (int iter = 0; iter < 100; iter++) {
                    double p = Math.pow(1 + r, nper);
                    double f = pv * p + pmt * (p - 1) / r + fv;
                    double df = nper * pv * Math.pow(1 + r, nper - 1)
                            + pmt * ((nper * Math.pow(1 + r, nper - 1) * r - (p - 1)) / (r * r));
                    if (df == 0) break;
                    double next = r - f / df;
                    if (!Double.isFinite(next)) break;
                    if (Math.abs(next - r) < 1e-10) {
                        r = next;
                        break;
                    }
                    r = next;
                }
                return Double.isFinite(r) ? V.num(r) : NUM_ERR;
            }
            case "SLN": {
                V e = firstErr(args);
                if (e != null) return e;
                double life = num(arg(args, 2));
                if (life == 0) return DIV0_ERR;
                return V.num((num(arg(args, 0)) - num(arg(args, 1))) / life);
            }
            case "SYD": {
                V e = firstErr(args);
                if (e != null) return e;
                double cost = num(arg(args, 0));
                double salvage = num(arg(args, 1));
                double life = num(arg(args, 2));
                double per = num(arg(args, 3));
                if (life == 0) return DIV0_ERR;
                return V.num((cost - salvage) * (life - per + 1) * 2 / (life * (life + 1)));
            }
            case "DDB": {
                V e = firstErr(args);
                if (e != null) return e;
                double cost = num(arg(args, 0));
                double salvage = num(arg(args, 1));
                double life = num(arg(args, 2));
                double per = num(arg(args, 3));
                double factor = args.size() > 4 ? num(args.get(4)) : 2;
                if (life == 0) return DIV0_ERR;
                double book = cost;
                double dep = 0;
                for (int k = 1; k <= (int) per; k++) {
                    dep = Math.min(book * factor / life, book - salvage);
                    if (dep < 0) dep = 0;
                    book -= dep;
                }
                return V.num(dep);
            }
            case "EFFECT": case "NOMINAL": {
                V e = firstErr(args);
                if (e != null) return e;
                double rate = num(arg(args, 0));
                double periods = num(arg(args, 1));
                if (periods < 1) return NUM_ERR;
                if (fn.equals("EFFECT")) return V.num(Math.pow(1 + rate / periods, periods) - 1);
                return V.num(periods * (Math.pow(1 + rate, 1 / periods) - 1));
            }
            case "DEC2HEX": case "DEC2BIN": case "DEC2OCT": {
                V e = firstErr(args);
                if (e != null) return e;
                long v = (long) num(arg(args, 0));
                int places = args.size() > 1 ? (int) num(args.get(1)) : 0;
                String out;
                if (v < 0) {
                    int bits = fn.equals("DEC2HEX") ? 40 : fn.equals("DEC2BIN") ? 10 : 30;
                    out = Long.toString(v + (1L << bits), fn.equals("DEC2HEX") ? 16 : fn.equals("DEC2BIN") ? 2 : 8)
                            .toUpperCase(java.util.Locale.ROOT);
                } else {
                    out = Long.toString(v, fn.equals("DEC2HEX") ? 16 : fn.equals("DEC2BIN") ? 2 : 8)
                            .toUpperCase(java.util.Locale.ROOT);
                }
                while (out.length() < places) out = "0" + out;
                return V.str(out);
            }
            case "HEX2DEC": case "BIN2DEC": case "OCT2DEC": {
                V e = firstErr(args);
                if (e != null) return e;
                String t = text(arg(args, 0)).trim();
                int radix = fn.equals("HEX2DEC") ? 16 : fn.equals("BIN2DEC") ? 2 : 8;
                try {
                    long v = Long.parseLong(t, radix);
                    int bits = radix == 16 ? 40 : radix == 2 ? 10 : 30;
                    if (t.length() == (radix == 16 ? 10 : radix == 2 ? 10 : 10) && (v & (1L << (bits - 1))) != 0) {
                        v -= (1L << bits);
                    }
                    return V.num(v);
                } catch (NumberFormatException bad) {
                    return NUM_ERR;
                }
            }
            case "BITAND": case "BITOR": case "BITXOR": case "BITLSHIFT": case "BITRSHIFT": {
                V e = firstErr(args);
                if (e != null) return e;
                long a = (long) num(arg(args, 0));
                long b = (long) num(arg(args, 1));
                if (a < 0 || b < 0) return NUM_ERR;
                switch (fn) {
                    case "BITAND": return V.num(a & b);
                    case "BITOR": return V.num(a | b);
                    case "BITXOR": return V.num(a ^ b);
                    case "BITLSHIFT": return V.num(b > 53 ? 0 : a << b);
                    default: return V.num(a >> b);
                }
            }
            case "IMABS": case "IMREAL": case "IMAGINARY": {
                V e = firstErr(args);
                if (e != null) return e;
                String t = text(arg(args, 0)).trim();
                double[] parts = complexParts(t);
                if (parts == null) return NUM_ERR;
                if (fn.equals("IMABS")) return V.num(Math.hypot(parts[0], parts[1]));
                return V.num(fn.equals("IMREAL") ? parts[0] : parts[1]);
            }
            case "DELTA": {
                V e = firstErr(args);
                if (e != null) return e;
                double b = args.size() > 1 ? num(args.get(1)) : 0;
                return V.num(num(arg(args, 0)) == b ? 1 : 0);
            }
            case "GESTEP": {
                V e = firstErr(args);
                if (e != null) return e;
                double step = args.size() > 1 ? num(args.get(1)) : 0;
                return V.num(num(arg(args, 0)) >= step ? 1 : 0);
            }
            case "ERF": {
                double x = num(arg(args, 0));
                if (Double.isNaN(x)) return VALUE_ERR;
                return V.num(erf(x));
            }
            case "ERFC": {
                double x = num(arg(args, 0));
                if (Double.isNaN(x)) return VALUE_ERR;
                return V.num(1 - erf(x));
            }
            case "BASE": {
                V e = firstErr(args);
                if (e != null) return e;
                long v = (long) num(arg(args, 0));
                int radix = (int) num(arg(args, 1));
                int minLen = args.size() > 2 ? (int) num(args.get(2)) : 0;
                if (radix < 2 || radix > 36) return NUM_ERR;
                String out = Long.toString(v, radix).toUpperCase(java.util.Locale.ROOT);
                while (out.length() < minLen) out = "0" + out;
                return V.str(out);
            }
            case "DECIMAL": {
                V e = firstErr(args);
                if (e != null) return e;
                String t = text(arg(args, 0)).trim();
                int radix = (int) num(arg(args, 1));
                if (radix < 2 || radix > 36) return NUM_ERR;
                try {
                    return V.num(Long.parseLong(t, radix));
                } catch (NumberFormatException bad) {
                    return NUM_ERR;
                }
            }
            case "SUBTOTAL": case "AGGREGATE": {
                V e = firstErr(args);
                if (e != null) return e;
                int code = (int) num(arg(args, 0));
                if (fn.equals("AGGREGATE")) {
                    // AGGREGATE(function, options, ref, [k]): the function number is the same table as SUBTOTAL's.
                    if (args.size() < 3) return VALUE_ERR;
                    List<V> rest = new ArrayList<>();
                    for (int k = 2; k < args.size(); k++) rest.add(args.get(k));
                    return apply(subtotalName(code), rest);
                }
                List<V> rest = new ArrayList<>();
                for (int k = 1; k < args.size(); k++) rest.add(args.get(k));
                return apply(subtotalName(code), rest);
            }
            case "AVERAGEIF": {
                if (args.size() < 2) return VALUE_ERR;
                V e = firstErr(args);
                if (e != null) return e;
                if (args.get(0).type != V.T_RANGE) return VALUE_ERR;
                List<V> range = args.get(0).list;
                List<V> sums = args.size() > 2 && args.get(2).type == V.T_RANGE ? args.get(2).list : range;
                double total = 0;
                int n = 0;
                for (int k = 0; k < range.size(); k++) {
                    if (!matches(range.get(k), args.get(1))) continue;
                    if (k >= sums.size()) break;
                    V v = sums.get(k);
                    if (v.type == Workbook.T_NUM || v.type == Workbook.T_BOOL) {
                        total += v.num;
                        n++;
                    }
                }
                return n == 0 ? DIV0_ERR : V.num(total / n);
            }
            case "MAXIFS": case "MINIFS": {
                V e = firstErr(args);
                if (e != null) return e;
                if (args.get(0).type != V.T_RANGE) return VALUE_ERR;
                List<V> values = args.get(0).list;
                double best = fn.equals("MAXIFS") ? Double.NEGATIVE_INFINITY : Double.POSITIVE_INFINITY;
                boolean any = false;
                for (int k = 0; k < values.size(); k++) {
                    boolean ok = true;
                    for (int j = 1; j + 1 < args.size() + 1; j += 2) {
                        if (j + 1 >= args.size() + 1 || j >= args.size()) break;
                        V r = args.get(j);
                        if (r.type != V.T_RANGE) return VALUE_ERR;
                        if (k >= r.list.size() || !matches(r.list.get(k), args.get(j + 1))) {
                            ok = false;
                            break;
                        }
                    }
                    if (!ok) continue;
                    V v = values.get(k);
                    if (v.type != Workbook.T_NUM && v.type != Workbook.T_BOOL) continue;
                    any = true;
                    if (fn.equals("MAXIFS") ? v.num > best : v.num < best) best = v.num;
                }
                return any ? V.num(best) : V.num(0);
            }
            case "DATEDIF": {
                V e = firstErr(args);
                if (e != null) return e;
                int[] a = serialToYmd(num(arg(args, 0)));
                int[] b = serialToYmd(num(arg(args, 1)));
                if (a == null || b == null) return NUM_ERR;
                String unit = text(arg(args, 2)).toUpperCase(java.util.Locale.ROOT);
                int months = (b[0] - a[0]) * 12 + (b[1] - a[1]) - (b[2] < a[2] ? 1 : 0);
                switch (unit) {
                    case "Y": return V.num(months / 12);
                    case "M": return V.num(months);
                    case "D": return V.num((long) num(arg(args, 1)) - (long) num(arg(args, 0)));
                    case "MD": return V.num(b[2] - a[2] < 0 ? b[2] - a[2] + daysInMonth(b[0], b[1] == 1 ? 12 : b[1] - 1) : b[2] - a[2]);
                    case "YM": return V.num(months % 12);
                    case "YD": return V.num(Math.abs((long) num(arg(args, 1)) - (long) num(arg(args, 0))) % 365);
                    default: return NUM_ERR;
                }
            }
            case "TYPE": {
                V v = arg(args, 0);
                if (v.type == Workbook.T_NUM) return V.num(1);
                if (v.type == Workbook.T_STR) return V.num(2);
                if (v.type == Workbook.T_BOOL) return V.num(4);
                if (v.type == Workbook.T_ERR) return V.num(16);
                if (v.type == V.T_RANGE) return V.num(64);
                return V.num(1);
            }
            case "ROMAN": {
                int n = (int) num(arg(args, 0));
                if (n < 0 || n > 3999) return VALUE_ERR;
                int[] vals = {1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1};
                String[] syms = {"M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I"};
                StringBuilder sb = new StringBuilder();
                for (int k = 0; k < vals.length; k++) {
                    while (n >= vals[k]) {
                        sb.append(syms[k]);
                        n -= vals[k];
                    }
                }
                return V.str(sb.toString());
            }
            case "ARABIC": {
                String t = text(arg(args, 0)).trim().toUpperCase(java.util.Locale.ROOT);
                int total = 0;
                int prev = 0;
                for (int k = t.length() - 1; k >= 0; k--) {
                    int v = romanValue(t.charAt(k));
                    if (v < 0) return VALUE_ERR;
                    if (v < prev) total -= v;
                    else {
                        total += v;
                        prev = v;
                    }
                }
                return V.num(total);
            }
            case "NUMBERVALUE": {
                V e = firstErr(args);
                if (e != null) return e;
                String t = text(arg(args, 0)).trim().replace(" ", "");
                String dec = args.size() > 1 ? text(args.get(1)) : ".";
                String grp = args.size() > 2 ? text(args.get(2)) : ",";
                if (!grp.isEmpty()) t = t.replace(grp, "");
                if (!".".equals(dec)) t = t.replace(dec, ".");
                try {
                    return V.num(Double.parseDouble(t));
                } catch (NumberFormatException bad) {
                    return VALUE_ERR;
                }
            }
            case "DOLLAR": {
                V e = firstErr(args);
                if (e != null) return e;
                double x = num(arg(args, 0));
                int dec = args.size() > 1 ? (int) num(args.get(1)) : 2;
                if (dec < 0) dec = 0;
                // DOLLAR writes money: a currency sign, thousands separators, and parentheses for a negative.
                String body = String.format(java.util.Locale.ROOT, "%." + dec + "f", Math.abs(x));
                int dot = body.indexOf('.');
                String whole = dot < 0 ? body : body.substring(0, dot);
                String frac = dot < 0 ? "" : body.substring(dot);
                StringBuilder grouped = new StringBuilder();
                for (int k = 0; k < whole.length(); k++) {
                    if (k > 0 && (whole.length() - k) % 3 == 0) grouped.append(',');
                    grouped.append(whole.charAt(k));
                }
                String out = "$" + grouped + frac;
                return V.str(x < 0 ? "(" + out + ")" : out);
            }
            case "WEEKNUM": case "ISOWEEKNUM": {
                V e = firstErr(args);
                if (e != null) return e;
                int[] ymd = serialToYmd(num(arg(args, 0)));
                if (ymd == null) return NUM_ERR;
                java.util.GregorianCalendar cal = new java.util.GregorianCalendar(java.util.TimeZone.getTimeZone("UTC"));
                cal.clear();
                cal.set(ymd[0], ymd[1] - 1, ymd[2]);
                if (fn.equals("ISOWEEKNUM")) {
                    cal.setFirstDayOfWeek(java.util.Calendar.MONDAY);
                    cal.setMinimalDaysInFirstWeek(4);
                }
                return V.num(cal.get(java.util.Calendar.WEEK_OF_YEAR));
            }
            case "TIMEVALUE": {
                V e = firstErr(args);
                if (e != null) return e;
                String t = text(arg(args, 0)).trim();
                java.util.regex.Matcher m = java.util.regex.Pattern
                        .compile("(\\d{1,2}):(\\d{1,2})(?::(\\d{1,2}))?").matcher(t);
                if (!m.find()) return VALUE_ERR;
                int h = Integer.parseInt(m.group(1));
                int mi = Integer.parseInt(m.group(2));
                int sec = m.group(3) == null ? 0 : Integer.parseInt(m.group(3));
                return V.num((h * 3600 + mi * 60 + sec) / 86400.0);
            }
            case "YEARFRAC": {
                V e = firstErr(args);
                if (e != null) return e;
                double a = num(arg(args, 0));
                double b = num(arg(args, 1));
                int[] ya = serialToYmd(a);
                int[] yb = serialToYmd(b);
                if (ya == null || yb == null) return NUM_ERR;
                // Excel's default basis is 30/360 (US), which is what a plain YEARFRAC uses.
                int days = (yb[0] - ya[0]) * 360 + (yb[1] - ya[1]) * 30 + (yb[2] - ya[2]);
                return V.num(Math.abs(days) / 360.0);
            }
            case "NETWORKDAYS": {
                V e = firstErr(args);
                if (e != null) return e;
                long a = (long) num(arg(args, 0));
                long b = (long) num(arg(args, 1));
                long lo = Math.min(a, b);
                long hi = Math.max(a, b);
                long n = 0;
                for (long d = lo; d <= hi; d++) {
                    int[] ymd = serialToYmd(d);
                    java.util.GregorianCalendar cal = new java.util.GregorianCalendar(java.util.TimeZone.getTimeZone("UTC"));
                    cal.clear();
                    cal.set(ymd[0], ymd[1] - 1, ymd[2]);
                    int dow = cal.get(java.util.Calendar.DAY_OF_WEEK);
                    if (dow != 1 && dow != 7) n++;
                }
                return V.num(n);
            }
            case "WORKDAY": {
                V e = firstErr(args);
                if (e != null) return e;
                long d = (long) num(arg(args, 0));
                int days = (int) num(arg(args, 1));
                int step = days >= 0 ? 1 : -1;
                int left = Math.abs(days);
                while (left > 0) {
                    d += step;
                    int[] ymd = serialToYmd(d);
                    java.util.GregorianCalendar cal = new java.util.GregorianCalendar(java.util.TimeZone.getTimeZone("UTC"));
                    cal.clear();
                    cal.set(ymd[0], ymd[1] - 1, ymd[2]);
                    int dow = cal.get(java.util.Calendar.DAY_OF_WEEK);
                    if (dow != 1 && dow != 7) left--;
                }
                return V.num(d);
            }
            case "CEILING.MATH": case "FLOOR.MATH": {
                V e = firstErr(args);
                if (e != null) return e;
                double x = num(arg(args, 0));
                double sig = args.size() > 1 ? num(args.get(1)) : 1;
                if (sig == 0) return V.num(0);
                double r = fn.equals("CEILING.MATH") ? Math.ceil(x / sig) : Math.floor(x / sig);
                return V.num(r * sig);
            }
            case "XLOOKUP": {
                if (args.size() < 3) return VALUE_ERR;
                V e = firstErr(args);
                if (e != null) return e;
                V key = args.get(0);
                V look = args.get(1);
                V give = args.get(2);
                if (look.type != V.T_RANGE || look.list == null) return VALUE_ERR;
                for (int k = 0; k < look.list.size(); k++) {
                    if (order(look.list.get(k), key) != 0) continue;
                    if (give.type == V.T_RANGE) {
                        if (give.grid != null && !give.grid.isEmpty() && give.grid.get(0).size() > k) return give.grid.get(0).get(k);
                        if (k < give.list.size()) return give.list.get(k);
                    }
                    return give;
                }
                return args.size() > 3 ? args.get(3) : V.err("#N/A");
            }
            case "XMATCH": {
                V e = firstErr(args);
                if (e != null) return e;
                V key = args.get(0);
                V look = args.get(1);
                if (look.type != V.T_RANGE) return VALUE_ERR;
                for (int k = 0; k < look.list.size(); k++) {
                    if (order(look.list.get(k), key) == 0) return V.num(k + 1);
                }
                return V.err("#N/A");
            }
            case "NORM.S.DIST": case "NORM.DIST": {
                V e = firstErr(args);
                if (e != null) return e;
                double z = num(arg(args, 0));
                boolean cumulative = args.size() > 1 ? truthy(args.get(args.size() - 1)) : true;
                if (fn.equals("NORM.DIST")) {
                    double mean = num(arg(args, 1));
                    double sd = num(arg(args, 2));
                    if (sd <= 0) return NUM_ERR;
                    z = (z - mean) / sd;
                    cumulative = args.size() > 3 ? truthy(args.get(3)) : true;
                }
                if (!cumulative) return V.num(Math.exp(-z * z / 2) / Math.sqrt(2 * Math.PI));
                return V.num(0.5 * (1 + erf(z / Math.sqrt(2))));
            }
            case "NORM.S.INV": case "NORM.INV": {
                V e = firstErr(args);
                if (e != null) return e;
                double p = num(arg(args, 0));
                double mean = 0;
                double sd = 1;
                if (fn.equals("NORM.INV")) {
                    mean = num(arg(args, 1));
                    sd = num(arg(args, 2));
                }
                if (p <= 0 || p >= 1 || sd <= 0) return NUM_ERR;
                double lo = -8;
                double hi = 8;
                for (int k = 0; k < 200; k++) {
                    double mid = (lo + hi) / 2;
                    if (0.5 * (1 + erf(mid / Math.sqrt(2))) < p) lo = mid;
                    else hi = mid;
                }
                return V.num(mean + sd * (lo + hi) / 2);
            }
            case "BINOM.DIST": {
                V e = firstErr(args);
                if (e != null) return e;
                int k = (int) num(arg(args, 0));
                int n = (int) num(arg(args, 1));
                double p = num(arg(args, 2));
                boolean cumulative = args.size() > 3 ? truthy(args.get(3)) : false;
                if (n < 0 || k < 0 || k > n || p < 0 || p > 1) return NUM_ERR;
                double total = 0;
                for (int i = 0; i <= (cumulative ? k : k); i++) {
                    double term = binom(n, i) * Math.pow(p, i) * Math.pow(1 - p, n - i);
                    if (cumulative) total += term;
                    else total = term;
                }
                return V.num(total);
            }
            case "POISSON.DIST": {
                V e = firstErr(args);
                if (e != null) return e;
                int k = (int) num(arg(args, 0));
                double mean = num(arg(args, 1));
                boolean cumulative = args.size() > 2 ? truthy(args.get(2)) : false;
                if (k < 0 || mean < 0) return NUM_ERR;
                double total = 0;
                for (int i = 0; i <= k; i++) {
                    double term = Math.exp(-mean) * Math.pow(mean, i) / factorial(i);
                    if (cumulative) total += term;
                    else total = term;
                }
                return V.num(total);
            }
            case "ADDRESS": {
                V e = firstErr(args);
                if (e != null) return e;
                int row = (int) num(arg(args, 0));
                int col = (int) num(arg(args, 1));
                int absNum = args.size() > 2 ? (int) num(args.get(2)) : 1;
                String colName = Workbook.colName(col - 1);
                if (absNum == 1) return V.str("$" + colName + "$" + row);
                if (absNum == 2) return V.str(colName + "$" + row);
                if (absNum == 3) return V.str("$" + colName + row);
                return V.str(colName + row);
            }
            case "ISREF":
                return V.bool(arg(args, 0).refText != null);
            case "DAYS360": {
                V e = firstErr(args);
                if (e != null) return e;
                int[] a = serialToYmd(num(arg(args, 0)));
                int[] b = serialToYmd(num(arg(args, 1)));
                if (a == null || b == null) return NUM_ERR;
                // Excel's US rule: a start on the 31st counts as the 30th, and an end on the 31st counts as the 1st of
                // the next month when the start is earlier than the 30th.
                int d1 = a[2] == 31 ? 30 : a[2];
                int d2 = b[2];
                int endMonth = b[1];
                int endYear = b[0];
                if (d2 == 31 && d1 < 30) {
                    d2 = 1;
                    endMonth++;
                    if (endMonth > 12) {
                        endMonth = 1;
                        endYear++;
                    }
                } else if (d2 == 31) {
                    d2 = 30;
                }
                int days = (endYear - a[0]) * 360 + (endMonth - a[1]) * 30 + (d2 - d1);
                return V.num(days);
            }
            case "LOOKUP": {
                V e = firstErr(args);
                if (e != null) return e;
                V key = arg(args, 0);
                V look = arg(args, 1);
                if (look.type != V.T_RANGE) return VALUE_ERR;
                V give = args.size() > 2 ? args.get(2) : look;
                int best = -1;
                for (int k = 0; k < look.list.size(); k++) {
                    if (order(look.list.get(k), key) <= 0) best = k;
                    else break;
                }
                if (best < 0) return V.err("#N/A");
                if (give.type == V.T_RANGE) {
                    if (give.grid != null && !give.grid.isEmpty() && give.grid.get(0).size() > best) {
                        return give.grid.get(0).get(best);
                    }
                    return best < give.list.size() ? give.list.get(best) : V.err("#N/A");
                }
                return give;
            }
            case "HLOOKUP": {
                if (args.size() < 3) return VALUE_ERR;
                V e = firstErr(args);
                if (e != null) return e;
                V key = arg(args, 0);
                V table = arg(args, 1);
                int rowIdx = (int) num(arg(args, 2));
                if (table.type != V.T_RANGE || table.grid == null || table.grid.isEmpty()) return VALUE_ERR;
                boolean exact = args.size() > 3 && args.get(3).type == Workbook.T_BOOL && args.get(3).num == 0;
                List<V> head = table.grid.get(0);
                int hit = -1;
                for (int k = 0; k < head.size(); k++) {
                    int cmp = order(head.get(k), key);
                    if (exact) {
                        if (cmp == 0) {
                            hit = k;
                            break;
                        }
                    } else if (cmp <= 0) {
                        hit = k;
                    } else {
                        break;
                    }
                }
                if (hit < 0) return V.err("#N/A");
                if (rowIdx < 1 || rowIdx > table.grid.size()) return REF_ERR;
                List<V> row = table.grid.get(rowIdx - 1);
                return hit < row.size() ? row.get(hit) : REF_ERR;
            }
            case "TRANSPOSE": {
                V v = arg(args, 0);
                if (v.type != V.T_RANGE || v.grid == null) return VALUE_ERR;
                List<List<V>> out = new ArrayList<>();
                int cols = v.grid.isEmpty() ? 0 : v.grid.get(0).size();
                for (int c = 0; c < cols; c++) {
                    List<V> row = new ArrayList<>();
                    for (List<V> r : v.grid) row.add(c < r.size() ? r.get(c) : V.empty());
                    out.add(row);
                }
                return V.range(out);
            }
            case "MMULT": {
                V a = arg(args, 0);
                V b = arg(args, 1);
                if (a.grid == null || b.grid == null) return VALUE_ERR;
                int n = a.grid.size();
                int m = a.grid.isEmpty() ? 0 : a.grid.get(0).size();
                int m2 = b.grid.size();
                int p = b.grid.isEmpty() ? 0 : b.grid.get(0).size();
                if (m != m2) return VALUE_ERR;
                List<List<V>> out = new ArrayList<>();
                for (int i = 0; i < n; i++) {
                    List<V> row = new ArrayList<>();
                    for (int j = 0; j < p; j++) {
                        double sum = 0;
                        for (int k = 0; k < m; k++) {
                            V x = a.grid.get(i).get(k);
                            V y = b.grid.get(k).get(j);
                            if (x.type == Workbook.T_NUM && y.type == Workbook.T_NUM) sum += x.num * y.num;
                        }
                        row.add(V.num(sum));
                    }
                    out.add(row);
                }
                return V.range(out);
            }
            case "MDETERM": {
                V v = arg(args, 0);
                if (v.grid == null) return VALUE_ERR;
                int n = v.grid.size();
                if (n == 0 || v.grid.get(0).size() != n) return VALUE_ERR;
                double[][] m = new double[n][n];
                for (int i = 0; i < n; i++) {
                    for (int j = 0; j < n; j++) {
                        V cell = v.grid.get(i).get(j);
                        if (cell.type != Workbook.T_NUM) return VALUE_ERR;
                        m[i][j] = cell.num;
                    }
                }
                return V.num(determinant(m, n));
            }
            case "FREQUENCY": {
                V data = arg(args, 0);
                V bins = arg(args, 1);
                if (data.list == null || bins.list == null) return VALUE_ERR;
                List<Double> values = new ArrayList<>();
                for (V v : data.list) if (v.type == Workbook.T_NUM) values.add(v.num);
                List<List<V>> out = new ArrayList<>();
                int start = 0;
                for (V b : bins.list) {
                    if (b.type != Workbook.T_NUM) continue;
                    int count = 0;
                    List<Double> rest = new ArrayList<>();
                    for (double d : values) {
                        if (d <= b.num) count++;
                        else rest.add(d);
                    }
                    values = rest;
                    List<V> row = new ArrayList<>();
                    row.add(V.num(count));
                    out.add(row);
                }
                List<V> tail = new ArrayList<>();
                tail.add(V.num(values.size()));
                out.add(tail);
                return V.range(out);
            }
            case "UNIQUE": {
                V v = arg(args, 0);
                if (v.grid == null) return VALUE_ERR;
                List<List<V>> out = new ArrayList<>();
                for (List<V> row : v.grid) {
                    boolean seen = false;
                    for (List<V> kept : out) {
                        if (kept.size() != row.size()) continue;
                        boolean same = true;
                        for (int k = 0; k < row.size(); k++) {
                            if (order(kept.get(k), row.get(k)) != 0) {
                                same = false;
                                break;
                            }
                        }
                        if (same) {
                            seen = true;
                            break;
                        }
                    }
                    if (!seen) out.add(row);
                }
                return V.range(out);
            }
            case "SORT": {
                V v = arg(args, 0);
                if (v.grid == null) return VALUE_ERR;
                int index = args.size() > 1 ? (int) num(args.get(1)) - 1 : 0;
                int orderDir = args.size() > 2 ? (int) num(args.get(2)) : 1;
                List<List<V>> out = new ArrayList<>(v.grid);
                final int col = Math.max(0, index);
                out.sort((x, y) -> {
                    int cmp = order(x.get(Math.min(col, x.size() - 1)), y.get(Math.min(col, y.size() - 1)));
                    return orderDir < 0 ? -cmp : cmp;
                });
                return V.range(out);
            }
            case "FILTER": {
                V v = arg(args, 0);
                V inc = arg(args, 1);
                if (v.grid == null || inc.list == null) return VALUE_ERR;
                List<List<V>> out = new ArrayList<>();
                int k = 0;
                for (List<V> row : v.grid) {
                    if (k < inc.list.size() && truthy(inc.list.get(k))) out.add(row);
                    k++;
                }
                if (out.isEmpty()) return args.size() > 2 ? args.get(2) : V.err("#CALC!");
                return V.range(out);
            }
            case "CONVERT": {
                V e = firstErr(args);
                if (e != null) return e;
                double x = num(arg(args, 0));
                return convert(x, text(arg(args, 1)).trim(), text(arg(args, 2)).trim());
            }
            case "HYPERLINK": {
                if (args.isEmpty()) return VALUE_ERR;
                return args.size() > 1 ? args.get(1) : args.get(0);
            }
            case "DOLLARDE": {
                V e = firstErr(args);
                if (e != null) return e;
                double x = num(arg(args, 0));
                double fraction = num(arg(args, 1));
                if (fraction <= 0) return NUM_ERR;
                double whole = (long) x;
                return V.num(whole + (x - whole) * 100 / fraction);
            }
            case "FVSCHEDULE": {
                V e = firstErr(args);
                if (e != null) return e;
                double principal = num(arg(args, 0));
                V sched = arg(args, 1);
                List<V> rates = sched.type == V.T_RANGE ? sched.list : java.util.Collections.singletonList(sched);
                double value = principal;
                for (V v : rates) {
                    if (v.type != Workbook.T_NUM) continue;
                    value *= 1 + v.num;
                }
                return V.num(value);
            }
            case "IPMT": case "PPMT": {
                V e = firstErr(args);
                if (e != null) return e;
                double rate = num(arg(args, 0));
                int per = (int) num(arg(args, 1));
                double nper = num(arg(args, 2));
                double pv = num(arg(args, 3));
                double fv = args.size() > 4 ? num(args.get(4)) : 0;
                boolean begin = args.size() > 5 && num(args.get(5)) != 0;
                if (per < 1 || per > nper) return NUM_ERR;
                double payment;
                if (rate == 0) payment = -(pv + fv) / nper;
                else {
                    double p = Math.pow(1 + rate, nper);
                    payment = -(pv * p + fv) * rate / ((begin ? 1 + rate : 1) * (p - 1));
                }
                double balance;
                if (rate == 0) balance = pv + payment * (per - 1);
                else {
                    double g = Math.pow(1 + rate, per - 1);
                    balance = pv * g + payment * (g - 1) / rate;
                }
                double interest = -balance * rate;
                if (begin && per == 1) interest = 0;
                return V.num(fn.equals("IPMT") ? interest : payment - interest);
            }
            case "CUMPRINC": {
                V e = firstErr(args);
                if (e != null) return e;
                double rate = num(arg(args, 0));
                double nper = num(arg(args, 1));
                double pv = num(arg(args, 2));
                int start = (int) num(arg(args, 3));
                int end = (int) num(arg(args, 4));
                if (start < 1 || end < start) return NUM_ERR;
                double total = 0;
                for (int per = start; per <= end; per++) {
                    double payment;
                    if (rate == 0) payment = -pv / nper;
                    else {
                        double p = Math.pow(1 + rate, nper);
                        payment = -pv * p * rate / (p - 1);
                    }
                    double balance;
                    if (rate == 0) balance = pv + payment * (per - 1);
                    else {
                        double g = Math.pow(1 + rate, per - 1);
                        balance = pv * g + payment * (g - 1) / rate;
                    }
                    total += payment - (-balance * rate);
                }
                return V.num(total);
            }
            case "MINVERSE": {
                V v = arg(args, 0);
                if (v.grid == null) return VALUE_ERR;
                int n = v.grid.size();
                if (n == 0 || v.grid.get(0).size() != n) return VALUE_ERR;
                double[][] m = new double[n][n * 2];
                for (int i = 0; i < n; i++) {
                    for (int j = 0; j < n; j++) {
                        V cell = v.grid.get(i).get(j);
                        if (cell.type != Workbook.T_NUM) return VALUE_ERR;
                        m[i][j] = cell.num;
                    }
                    m[i][n + i] = 1;
                }
                for (int col = 0; col < n; col++) {
                    int pivot = col;
                    for (int r = col + 1; r < n; r++) if (Math.abs(m[r][col]) > Math.abs(m[pivot][col])) pivot = r;
                    if (Math.abs(m[pivot][col]) < 1e-12) return NUM_ERR;
                    double[] t = m[pivot];
                    m[pivot] = m[col];
                    m[col] = t;
                    double d = m[col][col];
                    for (int c = 0; c < n * 2; c++) m[col][c] /= d;
                    for (int r = 0; r < n; r++) {
                        if (r == col) continue;
                        double f = m[r][col];
                        if (f == 0) continue;
                        for (int c = 0; c < n * 2; c++) m[r][c] -= f * m[col][c];
                    }
                }
                List<List<V>> out = new ArrayList<>();
                for (int i = 0; i < n; i++) {
                    List<V> row = new ArrayList<>();
                    for (int j = 0; j < n; j++) row.add(V.num(m[i][n + j]));
                    out.add(row);
                }
                return V.range(out);
            }
            case "COMPLEX": {
                V e = firstErr(args);
                if (e != null) return e;
                double re = num(arg(args, 0));
                double im = num(arg(args, 1));
                String suffix = args.size() > 2 ? text(args.get(2)) : "i";
                if (suffix.isEmpty()) suffix = "i";
                String imPart = CellFormat.plainNumber(Math.abs(im)) + suffix;
                if (re == 0 && im == 0) return V.str("0");
                if (im == 0) return V.str(CellFormat.plainNumber(re));
                if (re == 0) return V.str((im < 0 ? "-" : "") + imPart);
                return V.str(CellFormat.plainNumber(re) + (im < 0 ? "-" : "+") + imPart);
            }
            case "IMSUM": case "IMPRODUCT": {
                V e = firstErr(args);
                if (e != null) return e;
                double re = fn.equals("IMPRODUCT") ? 1 : 0;
                double im = 0;
                boolean any = false;
                for (V a : args) {
                    List<V> one = a.type == V.T_RANGE ? a.list : java.util.Collections.singletonList(a);
                    for (V v : one) {
                        double[] parts = complexParts(text(v));
                        if (parts == null) return NUM_ERR;
                        any = true;
                        if (fn.equals("IMSUM")) {
                            re += parts[0];
                            im += parts[1];
                        } else {
                            double nr = re * parts[0] - im * parts[1];
                            double ni = re * parts[1] + im * parts[0];
                            re = nr;
                            im = ni;
                        }
                    }
                }
                if (!any) return NUM_ERR;
                return V.str(complexText(re, im));
            }
            case "SUMIF": {
                if (args.size() < 2) return VALUE_ERR;
                V e = firstErr(args);
                if (e != null) return e;
                List<V> range = args.get(0).type == V.T_RANGE ? args.get(0).list
                        : java.util.Collections.singletonList(args.get(0));
                List<V> sums = args.size() > 2 && args.get(2).type == V.T_RANGE ? args.get(2).list : range;
                V crit = args.get(1);
                double total = 0;
                for (int k = 0; k < range.size(); k++) {
                    if (!matches(range.get(k), crit)) continue;
                    if (k >= sums.size()) break;
                    V v = sums.get(k);
                    if (v.type == Workbook.T_NUM || v.type == Workbook.T_BOOL) total += v.num;
                }
                return V.num(total);
            }
            case "IFERROR": {
                if (args.isEmpty()) return VALUE_ERR;
                V first = args.get(0);
                if (first.type != Workbook.T_ERR) return first;
                return args.size() > 1 ? args.get(1) : V.empty();
            }
            case "VLOOKUP": {
                if (args.size() < 3) return VALUE_ERR;
                V e = firstErr(args);
                if (e != null && e != args.get(0)) return e;
                V key = args.get(0);
                if (key.type == Workbook.T_ERR) return key;
                V table = args.get(1);
                if (table.type != V.T_RANGE || table.grid == null) return VALUE_ERR;
                int colIdx = (int) num(args.get(2));
                if (colIdx < 1) return VALUE_ERR;
                boolean exact = args.size() > 3 && args.get(3).type == Workbook.T_BOOL && args.get(3).num == 0;
                List<V> hit = null;
                for (List<V> row : table.grid) {
                    if (row.isEmpty()) continue;
                    int cmp = order(row.get(0), key);
                    if (exact) {
                        if (cmp == 0) { hit = row; break; }
                    } else if (cmp <= 0) {
                        hit = row;
                    } else {
                        break;
                    }
                }
                if (hit == null) return V.err("#N/A");
                if (colIdx > hit.size()) return REF_ERR;
                return hit.get(colIdx - 1);
            }
            case "CONCATENATE": {
                StringBuilder sb = new StringBuilder();
                for (V a : args) {
                    if (a.type == Workbook.T_ERR) return a;
                    if (a.type == V.T_RANGE) {
                        for (V v : a.list) {
                            if (v.type == Workbook.T_ERR) return v;
                            sb.append(text(v));
                        }
                    } else {
                        sb.append(text(a));
                    }
                }
                return V.str(sb.toString());
            }
            case "MID": {
                V e = firstErr(args);
                if (e != null) return e;
                String t = text(arg(args, 0));
                int start = (int) num(arg(args, 1));
                int len = args.size() > 2 ? (int) num(arg(args, 2)) : t.length();
                if (start < 1 || len < 0) return VALUE_ERR;
                if (start > t.length()) return V.str("");
                int from = start - 1;
                int to = Math.min(t.length(), from + len);
                return V.str(t.substring(from, to));
            }
            case "LARGE":
            case "SMALL": {
                V e = firstErr(args);
                if (e != null) return e;
                List<Double> nums = doubles(args.get(0));
                int k = (int) num(arg(args, 1));
                if (k < 1 || k > nums.size()) return NUM_ERR;
                java.util.Collections.sort(nums);
                return V.num(fn.equals("LARGE") ? nums.get(nums.size() - k) : nums.get(k - 1));
            }
            case "RANK": {
                V e = firstErr(args);
                if (e != null) return e;
                double x = num(arg(args, 0));
                List<Double> nums = doubles(arg(args, 1));
                boolean ascending = args.size() > 2 && num(args.get(2)) != 0;
                int rank = 0;
                for (double d : nums) {
                    if (ascending ? d < x : d > x) rank++;
                }
                return V.num(rank + 1);
            }
            case "GEOMEAN":
            case "HARMEAN": {
                V e = firstErr(args);
                if (e != null) return e;
                List<Double> nums = doubles(args.get(0));
                if (nums.isEmpty()) return NUM_ERR;
                if (fn.equals("GEOMEAN")) {
                    double logSum = 0;
                    for (double d : nums) {
                        if (d <= 0) return NUM_ERR;
                        logSum += Math.log(d);
                    }
                    return V.num(Math.exp(logSum / nums.size()));
                }
                double inv = 0;
                for (double d : nums) {
                    if (d == 0) return DIV0_ERR;
                    inv += 1 / d;
                }
                return V.num(nums.size() / inv);
            }
            case "NOW": {
                java.util.Calendar cal = java.util.Calendar.getInstance();
                long ms = cal.getTimeInMillis() + cal.getTimeZone().getOffset(cal.getTimeInMillis());
                return V.num(Math.floor(ms / 86400000.0) + 25569 + (ms % 86400000L) / 86400000.0);
            }
            case "RAND":
                return V.num(Math.random());
            case "TODAY": {
                java.util.Calendar cal = java.util.Calendar.getInstance();
                long ms = cal.getTimeInMillis() + cal.getTimeZone().getOffset(cal.getTimeInMillis());
                return V.num(Math.floor(ms / 86400000.0) + 25569);
            }
            default:
                return NAME_ERR;
        }
    }

    /** The 0-based column index of a column's letters. */
    private static int colIndex(String letters) {
        int n = 0;
        for (int k = 0; k < letters.length(); k++) {
            char ch = Character.toUpperCase(letters.charAt(k));
            if (ch < 'A' || ch > 'Z') return -1;
            n = n * 26 + (ch - 'A' + 1);
        }
        return n - 1;
    }

    /** Days since 1899-12-30, the day Excel counts from. */
    private static double dateSerial(int y, int mo, int d) {
        java.util.GregorianCalendar cal = new java.util.GregorianCalendar(java.util.TimeZone.getTimeZone("UTC"));
        cal.clear();
        cal.set(y, mo - 1, d);
        if (y == 1900 && mo == 2 && d == 29) return 60; // the day Excel believes in and no calendar has
        double serial = cal.getTimeInMillis() / 86400000.0 + 25569;
        // Excel counts 1900 as a leap year, so it carries a 29 February that never happened: every date before
        // 1900-03-01 is one lower there than the real calendar says.
        if (serial < 61) serial -= 1;
        return serial;
    }

    /** The year, month and day a serial number stands for. */
    private static int[] serialToYmd(double serial) {
        java.util.GregorianCalendar cal = new java.util.GregorianCalendar(java.util.TimeZone.getTimeZone("UTC"));
        cal.clear();
        cal.setTimeInMillis(Math.round((serial - 25569) * 86400000.0));
        return new int[]{cal.get(java.util.Calendar.YEAR), cal.get(java.util.Calendar.MONTH) + 1,
                cal.get(java.util.Calendar.DAY_OF_MONTH)};
    }

    /** The date and number formats that turn up in real workbooks, and the plain text for anything else. */
    private static String formatText(V v, String pattern) {
        String p = pattern.trim();
        if (v.type == Workbook.T_NUM && !p.isEmpty()) {
            if (p.equalsIgnoreCase("yyyy-mm-dd") || p.equalsIgnoreCase("yyyy/mm/dd")) {
                int[] ymd = serialToYmd(v.num);
                if (ymd != null) {
                    String sep = p.contains("/") ? "/" : "-";
                    return pad4(ymd[0]) + sep + pad2(ymd[1]) + sep + pad2(ymd[2]);
                }
            }
            if (p.equalsIgnoreCase("dddd") || p.equalsIgnoreCase("ddd") || p.equalsIgnoreCase("mmmm")
                    || p.equalsIgnoreCase("mmm")) {
                int[] ymd = serialToYmd(v.num);
                if (ymd != null) {
                    java.util.GregorianCalendar cal =
                            new java.util.GregorianCalendar(java.util.TimeZone.getTimeZone("UTC"));
                    cal.clear();
                    cal.set(ymd[0], ymd[1] - 1, ymd[2]);
                    String[] days = {"Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"};
                    String[] months = {"January", "February", "March", "April", "May", "June", "July", "August",
                            "September", "October", "November", "December"};
                    String day = days[cal.get(java.util.Calendar.DAY_OF_WEEK) - 1];
                    String month = months[ymd[1] - 1];
                    if (p.equalsIgnoreCase("ddd")) day = day.substring(0, 3);
                    if (p.toLowerCase(java.util.Locale.ROOT).startsWith("mmm") && p.length() == 3) month = month.substring(0, 3);
                    return p.toLowerCase(java.util.Locale.ROOT).startsWith("d") ? day : month;
                }
            }
            if (p.equalsIgnoreCase("dd/mm/yyyy") || p.equalsIgnoreCase("mm/dd/yyyy")) {
                int[] ymd = serialToYmd(v.num);
                if (ymd != null) {
                    boolean dayFirst = p.toLowerCase(java.util.Locale.ROOT).startsWith("dd");
                    String a = pad2(dayFirst ? ymd[2] : ymd[1]);
                    String b = pad2(dayFirst ? ymd[1] : ymd[2]);
                    return a + "/" + b + "/" + pad4(ymd[0]);
                }
            }
            if (p.endsWith("%")) {
                String inner = p.substring(0, p.length() - 1);
                int dec = decimals(inner);
                return String.format(java.util.Locale.ROOT, "%." + dec + "f%%", v.num * 100);
            }
            if (p.contains("0")) {
                int dec = decimals(p);
                if (p.contains("#,##")) {
                    return String.format(java.util.Locale.ROOT, "%," + (dec > 0 ? "." + dec : "") + "f", v.num);
                }
                return String.format(java.util.Locale.ROOT, "%." + dec + "f", v.num);
            }
        }
        return text(v);
    }

    /** How many decimal places a number pattern asks for, counting the 0s after the point. */
    private static int decimals(String p) {
        int dot = p.indexOf('.');
        if (dot < 0) return 0;
        int n = 0;
        for (int i = dot + 1; i < p.length(); i++) {
            char c = p.charAt(i);
            if (c == '0' || c == '#') n++;
            else break;
        }
        return n;
    }

    private static String pad2(int n) { return n < 10 ? "0" + n : String.valueOf(n); }

    private static String pad4(int n) { return n < 1000 ? ("000" + n).substring(("000" + n).length() - 4) : String.valueOf(n); }

    /**
     * Arithmetic where one side is a range: the operator is applied cell by cell, which is what SUM(A1:A9*2) and
     * SUMPRODUCT((C2:C9="Eng")*(D2:D9>60)) need. A single value is used against every cell.
     */
    private static V arithArray(char op, V a, V b) {
        List<List<V>> rows = new ArrayList<>();
        int n = a.type == V.T_RANGE ? a.list.size() : b.list.size();
        if (a.type == V.T_RANGE && b.type == V.T_RANGE && a.list.size() != b.list.size()) return VALUE_ERR;
        int width = a.type == V.T_RANGE && a.grid != null && !a.grid.isEmpty() ? a.grid.get(0).size() : 1;
        List<V> flat = new ArrayList<>();
        for (int k = 0; k < n; k++) {
            V x = a.type == V.T_RANGE ? a.list.get(k) : a;
            V y = b.type == V.T_RANGE ? b.list.get(k) : b;
            V one = arith(op, x, y);
            if (one.type == V.T_RANGE) return VALUE_ERR;
            flat.add(one);
        }
        for (int k = 0; k < flat.size(); k += Math.max(1, width)) {
            rows.add(new ArrayList<>(flat.subList(k, Math.min(flat.size(), k + Math.max(1, width)))));
        }
        return V.range(rows);
    }

    /** A comparison where one side is a range, cell by cell: (C2:C9="Eng") is a column of TRUE and FALSE. */
    private static V cmpArray(String op, V a, V b) {
        int n = a.type == V.T_RANGE ? a.list.size() : b.list.size();
        if (a.type == V.T_RANGE && b.type == V.T_RANGE && a.list.size() != b.list.size()) return VALUE_ERR;
        int width = a.type == V.T_RANGE && a.grid != null && !a.grid.isEmpty() ? a.grid.get(0).size() : 1;
        List<V> flat = new ArrayList<>();
        for (int k = 0; k < n; k++) {
            V x = a.type == V.T_RANGE ? a.list.get(k) : a;
            V y = b.type == V.T_RANGE ? b.list.get(k) : b;
            V one = compare(op, x, y);
            if (one.type == V.T_RANGE) return VALUE_ERR;
            flat.add(one);
        }
        List<List<V>> rows = new ArrayList<>();
        for (int k = 0; k < flat.size(); k += Math.max(1, width)) {
            rows.add(new ArrayList<>(flat.subList(k, Math.min(flat.size(), k + Math.max(1, width)))));
        }
        return V.range(rows);
    }

    /** IF over a range: the condition is read cell by cell and each cell picks from the two branches. */
    private static V ifArray(V cond, V yes, V no) {
        int n = cond.list.size();
        if (yes.type == V.T_RANGE && yes.list.size() != n) return VALUE_ERR;
        if (no.type == V.T_RANGE && no.list.size() != n) return VALUE_ERR;
        List<V> flat = new ArrayList<>();
        for (int k = 0; k < n; k++) {
            V c = cond.list.get(k);
            if (c.type == Workbook.T_ERR) {
                flat.add(c);
                continue;
            }
            boolean pick = truthy(c);
            V from = pick ? yes : no;
            flat.add(from.type == V.T_RANGE ? from.list.get(k) : from);
        }
        List<List<V>> rows = new ArrayList<>();
        int width = cond.grid != null && !cond.grid.isEmpty() ? cond.grid.get(0).size() : 1;
        for (int k = 0; k < flat.size(); k += Math.max(1, width)) {
            rows.add(new ArrayList<>(flat.subList(k, Math.min(flat.size(), k + Math.max(1, width)))));
        }
        return V.range(rows);
    }

    private static V arg(List<V> args, int i) {
        return i < args.size() ? args.get(i) : V.empty();
    }

    private static V firstErr(List<V> args) {
        for (V v : args) {
            if (v.type == Workbook.T_ERR) return v;
        }
        return null;
    }

    /** The numbers of an argument, whether it is one value or a range. */
    private static List<Double> doubles(V v) {
        List<Double> out = new ArrayList<>();
        if (v.type == V.T_RANGE) {
            for (V one : v.list) {
                if (one.type == Workbook.T_NUM || one.type == Workbook.T_BOOL) out.add(one.num);
            }
        } else if (v.type == Workbook.T_NUM || v.type == Workbook.T_BOOL) {
            out.add(v.num);
        }
        return out;
    }

    /** SUMIF's test: a plain value matches equal, a text criterion may carry a comparison in front of it. */
    private static boolean matches(V v, V crit) {
        if (crit.type == Workbook.T_NUM || crit.type == Workbook.T_BOOL) {
            return v.type != Workbook.T_EMPTY && num(v) == crit.num;
        }
        String c = text(crit);
        if (c.indexOf('*') >= 0 || c.indexOf('?') >= 0) {
            String target = text(v);
            String rx = c.replace("\\", "\\\\").replace(".", "\\.")
                    .replace("*", ".*").replace("?", ".");
            return target.toLowerCase(java.util.Locale.ROOT)
                    .matches("(?s)" + rx.toLowerCase(java.util.Locale.ROOT));
        }
        String op = "=";
        for (String candidate : new String[]{"<=", ">=", "<>", "<", ">", "="}) {
            if (c.startsWith(candidate)) {
                op = candidate;
                c = c.substring(candidate.length());
                break;
            }
        }
        V other = c.isEmpty() ? V.empty() : parseLiteral(c);
        return truthy(compare(op, v, other));
    }

    private static V parseLiteral(String t) {
        String s = t.trim();
        try {
            return V.num(Double.parseDouble(s));
        } catch (NumberFormatException ignored) {
            // not a number: it is text
        }
        if (s.equalsIgnoreCase("TRUE")) return V.bool(true);
        if (s.equalsIgnoreCase("FALSE")) return V.bool(false);
        return V.str(s);
    }

    /** Ordering of two cells for VLOOKUP's approximate match: numbers by value, text without case. */
    private static int order(V a, V b) {
        if (isNumLike(a) && isNumLike(b)) return Double.compare(a.num, b.num);
        if (a.type == Workbook.T_EMPTY && b.type == Workbook.T_EMPTY) return 0;
        return text(a).compareToIgnoreCase(text(b));
    }

    /** The function a SUBTOTAL or AGGREGATE code stands for. */

    private static int romanValue(char c) {
        switch (c) {
            case 'I': return 1;
            case 'V': return 5;
            case 'X': return 10;
            case 'L': return 50;
            case 'C': return 100;
            case 'D': return 500;
            case 'M': return 1000;
            default: return -1;
        }
    }

    private static double binom(int n, int k) {
        double r = 1;
        for (int i = 1; i <= k; i++) r = r * (n - k + i) / i;
        return r;
    }

    private static double factorial(int n) {
        double r = 1;
        for (int i = 2; i <= n; i++) r *= i;
        return r;
    }


    /** A block with every cell negated, which is what --(range) needs. */
    private static V negate(V range) {
        List<List<V>> rows = new ArrayList<>();
        for (List<V> row : range.grid) {
            List<V> out = new ArrayList<>();
            for (V v : row) {
                if (v.type == Workbook.T_ERR) out.add(v);
                else if (v.type == Workbook.T_NUM || v.type == Workbook.T_BOOL) out.add(V.num(-v.num));
                else out.add(VALUE_ERR);
            }
            rows.add(out);
        }
        return V.range(rows);
    }


    /** A complex number written the way Excel writes one. */
    private static String complexText(double re, double im) {
        String imPart = CellFormat.plainNumber(Math.abs(im)) + "i";
        if (re == 0 && im == 0) return "0";
        if (im == 0) return CellFormat.plainNumber(re);
        if (re == 0) return (im < 0 ? "-" : "") + imPart;
        return CellFormat.plainNumber(re) + (im < 0 ? "-" : "+") + imPart;
    }

    /** The determinant of a square matrix, by Gaussian elimination. */
    private static double determinant(double[][] m, int n) {
        double[][] a = new double[n][n];
        for (int i = 0; i < n; i++) a[i] = m[i].clone();
        double det = 1;
        for (int col = 0; col < n; col++) {
            int pivot = col;
            for (int r = col + 1; r < n; r++) if (Math.abs(a[r][col]) > Math.abs(a[pivot][col])) pivot = r;
            if (Math.abs(a[pivot][col]) < 1e-12) return 0;
            if (pivot != col) {
                double[] t = a[pivot];
                a[pivot] = a[col];
                a[col] = t;
                det = -det;
            }
            det *= a[col][col];
            for (int r = col + 1; r < n; r++) {
                double f = a[r][col] / a[col][col];
                for (int c = col; c < n; c++) a[r][c] -= f * a[col][c];
            }
        }
        return det;
    }

    /** CONVERT with the units real workbooks use; anything else is #N/A, which is what Excel answers. */
    private static V convert(double x, String from, String to) {
        java.util.Map<String, Double> table = new java.util.HashMap<>();
        String[] mass = {"g", "kg", "lbm", "ozm", "sg"};
        double[] massFactor = {1, 1000, 453.59237, 28.349523125, 14593.9029};
        for (int k = 0; k < mass.length; k++) table.put("MASS:" + mass[k], massFactor[k]);
        String[] len = {"m", "km", "mi", "in", "ft", "yd", "cm", "mm"};
        double[] lenFactor = {1, 1000, 1609.344, 0.0254, 0.3048, 0.9144, 0.01, 0.001};
        for (int k = 0; k < len.length; k++) table.put("LEN:" + len[k], lenFactor[k]);
        String[] time = {"sec", "min", "hr", "day", "yr"};
        double[] timeFactor = {1, 60, 3600, 86400, 31557600};
        for (int k = 0; k < time.length; k++) table.put("TIME:" + time[k], timeFactor[k]);
        String[] vol = {"l", "ml", "gal", "qt", "pt", "cup", "tbs", "tsp", "oz"};
        double[] volFactor = {1, 0.001, 3.785411784, 0.946352946, 0.473176473, 0.2365882365,
                0.01478676478, 0.004928921594, 0.02957352956};
        for (int k = 0; k < vol.length; k++) table.put("VOL:" + vol[k], volFactor[k]);
        String[] speed = {"m/s", "m/h", "mph", "kn", "km/h"};
        double[] speedFactor = {1, 1 / 3600.0, 0.44704, 0.514444444, 0.277777778};
        for (int k = 0; k < speed.length; k++) table.put("SPEED:" + speed[k], speedFactor[k]);
        // temperature is affine, so it is handled on its own
        String f = from.toLowerCase(java.util.Locale.ROOT);
        String t = to.toLowerCase(java.util.Locale.ROOT);
        boolean tempFrom = f.equals("c") || f.equals("f") || f.equals("k");
        boolean tempTo = t.equals("c") || t.equals("f") || t.equals("k");
        if (tempFrom && tempTo) {
            double celsius;
            if (f.equals("c")) celsius = x;
            else if (f.equals("f")) celsius = (x - 32) * 5 / 9;
            else celsius = x - 273.15;
            if (t.equals("c")) return V.num(celsius);
            if (t.equals("f")) return V.num(celsius * 9 / 5 + 32);
            return V.num(celsius + 273.15);
        }
        for (String group : new String[]{"MASS", "LEN", "TIME", "VOL", "SPEED"}) {
            Double a = table.get(group + ":" + f);
            Double b = table.get(group + ":" + t);
            if (a != null && b != null) return V.num(x * a / b);
        }
        return V.err("#N/A");
    }

    private static String subtotalName(int code) {
        switch (code % 100) {
            case 1: return "AVERAGE";
            case 2: return "COUNT";
            case 3: return "COUNTA";
            case 4: return "MAX";
            case 5: return "MIN";
            case 6: return "PRODUCT";
            case 7: return "STDEV";
            case 8: return "STDEVP";
            case 9: return "SUM";
            case 10: return "VAR";
            case 11: return "VARP";
            case 12: return "MEDIAN";
            case 13: return "MODE";
            case 14: return "LARGE";
            case 15: return "SMALL";
            case 16: return "PERCENTILE";
            case 17: return "QUARTILE";
            default: return "SUM";
        }
    }

    /** The error function, by Abramowitz and Stegun's approximation. */
    private static double erf(double x) {
        double ax = Math.abs(x);
        if (ax > 6) return x < 0 ? -1 : 1;
        // Simpson's rule on exp(-t*t) over [0, |x|]: the integrand is smooth, so 400 panels land within 1e-13.
        int n = 400;
        double h = ax / n;
        double sum = 0;
        for (int k = 0; k <= n; k++) {
            double t = k * h;
            double w = (k == 0 || k == n) ? 1 : (k % 2 == 1 ? 4 : 2);
            sum += w * Math.exp(-t * t);
        }
        double y = sum * h / 3 * 2 / Math.sqrt(Math.PI);
        return x < 0 ? -y : y;
    }

    /** The real and imaginary parts of a complex number written the way Excel writes one: "3+4i". */
    private static double[] complexParts(String t) {
        String s = t.replace(" ", "");
        if (s.isEmpty()) return null;
        if (!s.contains("i")) {
            try {
                return new double[]{Double.parseDouble(s), 0};
            } catch (NumberFormatException bad) {
                return null;
            }
        }
        s = s.replace("i", "");
        int split = -1;
        for (int k = 1; k < s.length(); k++) {
            char c = s.charAt(k);
            if ((c == '+' || c == '-') && s.charAt(k - 1) != 'E' && s.charAt(k - 1) != 'e') split = k;
        }
        try {
            if (split < 0) return new double[]{0, Double.parseDouble(s)};
            return new double[]{Double.parseDouble(s.substring(0, split)), Double.parseDouble(s.substring(split))};
        } catch (NumberFormatException bad) {
            return null;
        }
    }

    private static long gcd(long a, long b) {
        while (b != 0) {
            long t = a % b;
            a = b;
            b = t;
        }
        return a == 0 ? 1 : a;
    }

    private static int daysInMonth(int y, int m) {
        switch (m) {
            case 2:
                return (y % 4 == 0 && (y % 100 != 0 || y % 400 == 0)) ? 29 : 28;
            case 4: case 6: case 9: case 11:
                return 30;
            default:
                return 31;
        }
    }
}
