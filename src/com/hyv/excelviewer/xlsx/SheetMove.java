package com.hyv.excelviewer.xlsx;

import java.util.ArrayList;
import java.util.HashMap;
import java.util.HashSet;
import java.util.List;
import java.util.Map;
import java.util.Objects;
import java.util.Set;
import java.util.TreeMap;
import java.util.TreeSet;
import java.util.function.IntUnaryOperator;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * Inserts and deletes rows, columns and cells on one sheet of the working copy. Each cell keeps its own XML and only
 * its reference changes. A change is refused, with a plain reason, when the workbook or the sheet has parts it does not
 * move (formulas, names, pictures, notes, links, rules, filters, tables, charts, page breaks) or when a merged area
 * would be cut. Nothing is changed unless the whole change can be made.
 */
public final class SheetMove {
    private SheetMove() {}

    /** Insert cells and push the cells below them down. */
    public static final int MOVE_DOWN = 0;
    /** Delete cells and pull the cells below them up. */
    public static final int MOVE_UP = 1;
    /** Insert cells and push the cells to their right to the right. */
    public static final int MOVE_RIGHT = 2;
    /** Delete cells and pull the cells to their right to the left. */
    public static final int MOVE_LEFT = 3;
    public static final int ROWS_INSERT = 4, ROWS_DELETE = 5, COLS_INSERT = 6, COLS_DELETE = 7;

    /** The sheet limits of the file format: rows and columns that exist. */
    public static final int MAX_ROWS = 1048576, MAX_COLS = 16384;
    /** The most rows or columns one change may add or remove at once. */
    public static final int MAX_LINES = 1000;

    public static final String NO_SHEET = "لا توجد صفحة لتغييرها";
    public static final String BAD_RANGE = "المكان المختار خارج حدود الصفحة";
    public static final String TOO_BIG = "المنطقة المختارة كبيرة جدا";
    public static final String UNREADABLE = "تعذر قراءة هذه الصفحة، فلم يتغير شيء";
    public static final String NO_ROOM = "لا توجد مساحة كافية في آخر الصفحة لهذا التغيير";
    public static final String FORMULA = "في الملف معادلات، وتغيير الصفوف والأعمدة معها غير مدعوم بعد";
    /** A formula that names another sheet, another file, or a defined name: stage two, so the move is refused. */
    public static final String FORMULA_WIDE = "في الملف معادلات تشير إلى صفحة أخرى أو إلى اسم، وتغيير الصفوف معها غير مدعوم بعد";
    /** A shared or array formula: one formula serving many cells, so shifting it by text would break the group. */
    public static final String FORMULA_SHARED = "في الملف معادلة مشتركة بين عدة خلايا، وتغيير الصفوف معها غير مدعوم بعد";
    public static final String NAMES = "هذه الصفحة فيها أسماء لنطاقات، وتغييرها غير مدعوم بعد";
    public static final String CHARTS = "في الملف رسوم بيانية، وتغييرها غير مدعوم بعد";
    public static final String NOTES = "هذه الصفحة فيها ملاحظات أو روابط، وتغييرها غير مدعوم بعد";
    public static final String PICTURES = "هذه الصفحة فيها صور أو أشكال، وتغييرها غير مدعوم بعد";
    public static final String RULES = "هذه الصفحة فيها تنسيق شرطي أو قواعد إدخال أو تصفية أو جدول، وتغييرها غير مدعوم بعد";
    public static final String BREAKS = "هذه الصفحة فيها فواصل طباعة، وتغييرها غير مدعوم بعد";
    public static final String MERGED = "يوجد دمج خلايا قرب المنطقة المختارة، ولا يمكن تغييره هنا";
    public static final String MERGED_ROWS = "يوجد دمج خلايا يمتد خارج الصفوف المختارة، ولا يمكن تغييره هنا";
    public static final String MERGED_COLS = "يوجد دمج خلايا يمتد خارج الأعمدة المختارة، ولا يمكن تغييره هنا";

    private static final Pattern SHEET_DATA = Pattern.compile("<sheetData\\b[^>]*?(?:/>|>(.*?)</sheetData>)", Pattern.DOTALL);
    private static final Pattern ROW = Pattern.compile("<row\\b([^>]*?)(?:/>|>(.*?)</row>)", Pattern.DOTALL);
    private static final Pattern ROW_NUM = Pattern.compile("\\sr=\"(\\d+)\"");
    private static final Pattern ROW_EXTRA = Pattern.compile("\\s(?:r|spans)=\"[^\"]*\"");
    private static final Pattern CELL = Pattern.compile("<c\\b([^>]*?)(?:/>|>(.*?)</c>)", Pattern.DOTALL);
    private static final Pattern CELL_REF = Pattern.compile("^<c\\s+r=\"([A-Z]+)(\\d+)\"");
    private static final Pattern COLS = Pattern.compile("<cols>(.*?)</cols>", Pattern.DOTALL);
    private static final Pattern COL = Pattern.compile("<col\\b([^>]*?)/>");
    private static final Pattern COL_MIN = Pattern.compile("\\smin=\"(\\d+)\"");
    private static final Pattern COL_MAX = Pattern.compile("\\smax=\"(\\d+)\"");
    private static final Pattern COL_EXTRA = Pattern.compile("\\s(?:min|max)=\"[^\"]*\"");
    private static final Pattern MERGES = Pattern.compile("<mergeCells\\b[^>]*?(?:/>|>.*?</mergeCells>)", Pattern.DOTALL);
    private static final Pattern DIMENSION = Pattern.compile("<dimension ref=\"[^\"]*\"");
    private static final Pattern FORMULA_XML = Pattern.compile("<f[\\s>/]");
    private static final Pattern SHARED_FORMULA = Pattern.compile("<f[^>]*\\st=\"(?:shared|array)\"");
    private static final Pattern SHARED_RECT = Pattern.compile(
            "<f[^>]*\\st=\"(?:shared|array)\"[^>]*\\sref=\"([^\"]*)\"");
    private static final Pattern FORMULA_BODY = Pattern.compile("<f([^>]*)>(.*?)</f>", Pattern.DOTALL);
    private static final Pattern FORMULA_REF_ATTR = Pattern.compile("(\\sref=\")([^\"]*)(\")");
    /** Nothing is left in this group: rules, filters, validation and tables all move with the change now. */
    private static final Pattern RULES_XML = Pattern.compile("\\u0000");
    /** The rectangles a rule, a validation, a filter or a link holds: they move with the rows like anything else. */
    private static final Pattern SQREF = Pattern.compile("sqref=\"([^\"]*)\"");
    private static final Pattern RECT_ATTR = Pattern.compile(
            "(<(?:autoFilter|sortState|hyperlink)\\b[^>]*?\\sref=\")([^\"]*)(\")");
    private static final Pattern PICTURES_XML = Pattern.compile("<(drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls)[\\s>/]");
    private static final Pattern BREAKS_XML = Pattern.compile("<(rowBreaks|colBreaks)[\\s>/]");

    private static boolean rowsMode(int mode) { return mode == ROWS_INSERT || mode == ROWS_DELETE; }
    private static boolean colsMode(int mode) { return mode == COLS_INSERT || mode == COLS_DELETE; }
    private static boolean cellMode(int mode) { return mode <= MOVE_LEFT; }

    /** One attribute holding a rectangle in a part, moved; the table's own ref and its autoFilter are written this way. */
    public static String shiftRectAttr(String xml, String attr, int mode, int r1, int r2, int c1, int c2) {
        Matcher m = Pattern.compile("(" + Pattern.quote(attr) + "=\")([^\"]*)(\")").matcher(xml);
        StringBuilder out = new StringBuilder(xml.length());
        int at = 0;
        while (m.find()) {
            out.append(xml, at, m.start());
            String moved = shiftRect(m.group(2), mode, r1, r2, c1, c2);
            out.append(m.group(1)).append(moved == null ? m.group(2) : moved).append(m.group(3));
            at = m.end();
        }
        out.append(xml.substring(at));
        return out.toString();
    }

    /** The rule, validation and filter rectangles the sheet holds, as the file writes them, for the harness. */
    public static String rulesForTest(Workbook.Sheet sh) {
        StringBuilder sb = new StringBuilder();
        if (sh == null || sh.xml == null) return "none";
        Matcher m = Pattern.compile("<(?:conditionalFormatting|dataValidation|autoFilter|sortState)\\b[^>]*>")
                .matcher(sh.xml);
        while (m.find()) {
            String tag = m.group();
            int a = tag.indexOf("sqref=\"");
            int b = tag.indexOf("ref=\"");
            if (a >= 0) sb.append(tag, a, tag.indexOf('"', a + 7) + 1).append(' ');
            if (b >= 0) sb.append(tag, b, tag.indexOf('"', b + 5) + 1).append(' ');
        }
        return sb.length() == 0 ? "none" : sb.toString().trim();
    }

    /** Every rectangle held by a rule, a validation, a filter or a link, moved with the change. */
    static String shiftRectAttrs(String xml, int mode, int r1, int r2, int c1, int c2) {
        Matcher sq = SQREF.matcher(xml);
        StringBuilder out = new StringBuilder(xml.length());
        int at = 0;
        while (sq.find()) {
            out.append(xml, at, sq.start());
            StringBuilder list = new StringBuilder();
            for (String rect : sq.group(1).trim().split("\\s+")) {
                String moved = shiftRect(rect, mode, r1, r2, c1, c2);
                if (moved == null) continue;
                if (list.length() > 0) list.append(' ');
                list.append(moved);
            }
            out.append("sqref=\"").append(list).append('"');
            at = sq.end();
        }
        out.append(xml.substring(at));
        xml = out.toString();

        Matcher ra = RECT_ATTR.matcher(xml);
        StringBuilder out2 = new StringBuilder(xml.length());
        int at2 = 0;
        while (ra.find()) {
            out2.append(xml, at2, ra.start());
            String moved = shiftRect(ra.group(2), mode, r1, r2, c1, c2);
            out2.append(ra.group(1)).append(moved == null ? ra.group(2) : moved).append(ra.group(3));
            at2 = ra.end();
        }
        out2.append(xml.substring(at2));
        return out2.toString();
    }

    /** The rows and columns a shared or array formula covers: {rlo, rhi, clo, chi}, or null when unreadable. */
    static int[] rectSpan(String rect) {
        if (rect == null || rect.isEmpty()) return null;
        String[] ends = rect.trim().split(":");
        int[] a = parseRef(ends[0]);
        int[] b = ends.length > 1 ? parseRef(ends[1]) : a;
        if (a == null || b == null) return null;
        return new int[]{Math.min(a[0], b[0]), Math.max(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[1], b[1])};
    }

    /** "B7" to {row, col}, both counted from zero, or null when it is not a plain reference. */
    static int[] parseRef(String text) {
        if (text == null) return null;
        String t = text.trim().replace("$", "");
        int i = 0;
        while (i < t.length() && Character.isLetter(t.charAt(i))) i++;
        if (i == 0 || i >= t.length()) return null;
        String letters = t.substring(0, i);
        String digits = t.substring(i);
        for (int k = 0; k < digits.length(); k++) if (!Character.isDigit(digits.charAt(k))) return null;
        int col = Workbook.colIndex(letters);
        int row;
        try {
            row = Integer.parseInt(digits) - 1;
        } catch (NumberFormatException e) {
            return null;
        }
        if (row < 0 || col < 0) return null;
        return new int[]{row, col};
    }

    /** One rectangle, "A1:D10" or "A5", moved; null when the change deletes all of it. */
    static String shiftRect(String rect, int mode, int r1, int r2, int c1, int c2) {
        if (rect == null || rect.isEmpty()) return null;
        String[] ends = rect.split(":");
        int[] a = parseRef(ends[0]);
        int[] b = ends.length > 1 ? parseRef(ends[1]) : a;
        if (a == null || b == null) return rect;
        int rlo = Math.min(a[0], b[0]), rhi = Math.max(a[0], b[0]);
        int clo = Math.min(a[1], b[1]), chi = Math.max(a[1], b[1]);
        if (rowsMode(mode)) {
            int n = r2 - r1 + 1;
            if (mode == ROWS_INSERT) {
                if (rlo >= r1) { rlo += n; rhi += n; }
                else if (rhi >= r1) rhi += n;
            } else {
                if (rlo > r2) { rlo -= n; rhi -= n; }
                else if (rhi < r1) {
                    // wholly above the deleted rows: unchanged
                } else if (rlo >= r1 && rhi <= r2) {
                    return null;
                } else {
                    int cut = Math.min(rhi, r2) - Math.max(rlo, r1) + 1;
                    rhi -= cut;
                    if (rlo >= r1) rlo = r1;
                }
            }
        } else if (colsMode(mode)) {
            int n = c2 - c1 + 1;
            if (mode == COLS_INSERT) {
                if (clo >= c1) { clo += n; chi += n; }
                else if (chi >= c1) chi += n;
            } else {
                if (clo > c2) { clo -= n; chi -= n; }
                else if (chi < c1) {
                    // wholly to the left: unchanged
                } else if (clo >= c1 && chi <= c2) {
                    return null;
                } else {
                    int cut = Math.min(chi, c2) - Math.max(clo, c1) + 1;
                    chi -= cut;
                    if (clo >= c1) clo = c1;
                }
            }
        }
        String first = Workbook.colName(clo) + (rlo + 1);
        String second = Workbook.colName(chi) + (rhi + 1);
        return first.equals(second) ? first : first + ":" + second;
    }

    /** True when any formula on this sheet names the given sheet. */
    static boolean mentionsAny(Workbook.Sheet s, String sheetName) {
        for (Workbook.Cell c : s.cells.values()) {
            if (c.formula != null && mentions(c.formula, sheetName)) return true;
        }
        return false;
    }

    /** True when a formula names the given sheet: Summary!A1, or 'My Sheet'!A1. */
    static boolean mentions(String formula, String sheetName) {
        if (formula == null || sheetName == null) return false;
        String plain = sheetName + "!";
        if (formula.regionMatches(true, 0, plain, 0, plain.length())) return true;
        return formula.toUpperCase(java.util.Locale.ROOT).contains(plain.toUpperCase(java.util.Locale.ROOT))
                || formula.contains("'" + sheetName + "'!");
    }

    /** Every formula in the sheet's XML with its references moved; shared and array formulas never reach here. */
    static String shiftFormulas(String xml, int mode, int r1, int r2, int c1, int c2,
            String movedSheet, boolean bareIsMoved) {
        Matcher m = FORMULA_BODY.matcher(xml);
        StringBuilder out = new StringBuilder(xml.length());
        int at = 0;
        while (m.find()) {
            out.append(xml, at, m.start());
            String body = m.group(2);
            String moved = FormulaShift.shift(body, mode, r1, r2, c1, c2, movedSheet, bareIsMoved);
            String attrs = m.group(1);
            Matcher ra = FORMULA_REF_ATTR.matcher(attrs);
            if (ra.find()) {
                // A shared or array formula carries the rectangle it covers; it moves with the cells it covers.
                String shifted = shiftRect(ra.group(2), mode, r1, r2, c1, c2);
                if (shifted != null) {
                    attrs = attrs.substring(0, ra.start()) + ra.group(1) + shifted + ra.group(3)
                            + attrs.substring(ra.end());
                }
            }
            out.append("<f").append(attrs).append('>').append(moved).append("</f>");
            at = m.end();
        }
        out.append(xml.substring(at));
        return out.toString();
    }

    /** Where the cell (r, c) goes under the change, or null when it is removed. */
    static int[] place(int mode, int r1, int r2, int c1, int c2, int r, int c) {
        int h = r2 - r1 + 1, w = c2 - c1 + 1;
        boolean inRows = r >= r1 && r <= r2, inCols = c >= c1 && c <= c2;
        switch (mode) {
            case MOVE_DOWN: return inCols && r >= r1 ? at(r + h, c) : at(r, c);
            case MOVE_RIGHT: return inRows && c >= c1 ? at(r, c + w) : at(r, c);
            case MOVE_UP:
                if (inRows && inCols) return null;
                return inCols && r > r2 ? at(r - h, c) : at(r, c);
            case MOVE_LEFT:
                if (inRows && inCols) return null;
                return inRows && c > c2 ? at(r, c - w) : at(r, c);
            case ROWS_INSERT: return r >= r1 ? at(r + h, c) : at(r, c);
            case ROWS_DELETE:
                if (inRows) return null;
                return r > r2 ? at(r - h, c) : at(r, c);
            case COLS_INSERT: return c >= c1 ? at(r, c + w) : at(r, c);
            case COLS_DELETE:
                if (inCols) return null;
                return c > c2 ? at(r, c - w) : at(r, c);
            default: throw new IllegalArgumentException("unknown change " + mode);
        }
    }

    private static int[] at(int r, int c) { return new int[]{r, c}; }

    /** The new row of a row index under the change, or -1 when the row is removed. Column changes keep rows. */
    private static int rowNew(int mode, int r1, int r2, int c1, int c2, int r) {
        if (!rowsMode(mode)) return r;
        int[] p = place(mode, r1, r2, c1, c2, r, 0);
        return p == null ? -1 : p[0];
    }

    /** The new column of a column index under the change, or -1 when the column is removed. Row changes keep columns. */
    private static int colNew(int mode, int r1, int r2, int c1, int c2, int c) {
        if (!colsMode(mode)) return c;
        int[] p = place(mode, r1, r2, c1, c2, 0, c);
        return p == null ? -1 : p[1];
    }

    private static boolean intersects(int[] m, int ar1, int ar2, int ac1, int ac2) {
        return m[0] <= ar2 && m[2] >= ar1 && m[1] <= ac2 && m[3] >= ac1;
    }

    /**
     * The reason the change cannot be made on this sheet, or null when it can. Checks the whole workbook for formulas and
     * charts, because a formula on any sheet may point at a cell that would move.
     */
    public static String blocker(Workbook wb, Workbook.Sheet sh, int mode, int r1, int r2, int c1, int c2) {
        if (wb == null || sh == null || sh.xml == null) return NO_SHEET;
        if (SheetRules.isProtected(sh)) return SheetRules.LOCKED_SHEET;
        if (r1 < 0 || c1 < 0 || r2 < r1 || c2 < c1 || r2 >= MAX_ROWS || c2 >= MAX_COLS) return BAD_RANGE;
        if (cellMode(mode)) {
            if ((long) (r2 - r1 + 1) * (c2 - c1 + 1) > Workbook.MAX_RANGE_CELLS) return TOO_BIG;
        } else if (rowsMode(mode)) {
            if (r2 - r1 + 1 > MAX_LINES) return TOO_BIG;
        } else if (c2 - c1 + 1 > MAX_LINES) {
            return TOO_BIG;
        }
        // Formulas no longer stop the move on their own: the references inside this sheet are rewritten with it. What
        // still stops it is a formula this pass cannot rewrite - one that names another sheet, another file or a defined
        // name - and a formula on another sheet, because that one may point at a cell this move shifts.
        for (Workbook.Sheet s : wb.sheets) {
            boolean thisSheet = s == sh;
            // A shared or array formula serves a rectangle of cells with one piece of text. It may move, as long as the
            // change shifts the whole rectangle and never cuts it: a rectangle the change would resize or split would
            // have to be re-split into new groups, and that is not something to guess at.
            if (thisSheet && s.xml != null) {
                Matcher rects = SHARED_RECT.matcher(s.xml);
                while (rects.find()) {
                    int[] span = rectSpan(rects.group(1));
                    if (span == null) return FORMULA_SHARED;
                    // An insertion resizes the rectangle only when it lands strictly inside it; on its first row the
                    // whole rectangle simply moves down. A deletion resizes it whenever it touches it at all.
                    if (rowsMode(mode)) {
                        boolean cuts = mode == ROWS_INSERT
                                ? (r1 > span[0] && r1 <= span[1])
                                : (r1 <= span[1] && r2 >= span[0]);
                        if (cuts) return FORMULA_SHARED;
                    }
                    if (colsMode(mode)) {
                        boolean cuts = mode == COLS_INSERT
                                ? (c1 > span[2] && c1 <= span[3])
                                : (c1 <= span[3] && c2 >= span[2]);
                        if (cuts) return FORMULA_SHARED;
                    }
                }
            }
            for (Workbook.Cell c : s.cells.values()) {
                if (c.formula == null) continue;
                if (thisSheet) {
                    if (FormulaShift.refuses(c.formula)) return FORMULA_WIDE;
                } else if (mentions(c.formula, sh.name) && FormulaShift.refuses(c.formula)) {
                    // Another sheet's formula that names this one and that this pass cannot rewrite.
                    return FORMULA_WIDE;
                }
            }
        }
        if (wb.hasPart("xl/charts/")) return CHARTS;
        // Defined names move with the sheet they point at: shiftNames rewrites both the saved part and the list this
        // app reads. A name scoped to this sheet that points somewhere else cannot be affected by moving rows here.
        if (!sh.notes.isEmpty() || !sh.links.isEmpty()) return NOTES;
        if (!sh.pictures.isEmpty() || !sh.texts.isEmpty() || PICTURES_XML.matcher(sh.xml).find()) return PICTURES;
        if (RULES_XML.matcher(sh.xml).find()) return RULES;
        if (BREAKS_XML.matcher(sh.xml).find()) return BREAKS;

        for (int[] m : sh.merges) {
            if (cellMode(mode)) {
                int ar1 = r1, ar2 = r2, ac1 = c1, ac2 = c2;
                if (mode == MOVE_DOWN || mode == MOVE_UP) ar2 = MAX_ROWS - 1;
                else ac2 = MAX_COLS - 1;
                if (intersects(m, ar1, ar2, ac1, ac2)) return MERGED;
            } else if (rowsMode(mode) && mode == ROWS_DELETE) {
                boolean overlap = m[0] <= r2 && m[2] >= r1;
                boolean inside = m[0] >= r1 && m[2] <= r2;
                if (overlap && !inside) return MERGED_ROWS;
            } else if (mode == COLS_DELETE) {
                boolean overlap = m[1] <= c2 && m[3] >= c1;
                boolean inside = m[1] >= c1 && m[3] <= c2;
                if (overlap && !inside) return MERGED_COLS;
            }
        }
        return null;
    }

    /**
     * Makes the change on one sheet. Returns null when it was made, or the plain reason it was not (nothing is changed then).
     * Cell changes use the block r1..r2 by c1..c2; row changes use r1..r2 and column changes use c1..c2.
     */
    public static String move(Workbook wb, Workbook.Sheet sh, int mode, int r1, int r2, int c1, int c2) {
        String why = blocker(wb, sh, mode, r1, r2, c1, c2);
        if (why != null) return why;
        Matcher sd = SHEET_DATA.matcher(sh.xml);
        if (!sd.find()) return UNREADABLE;
        String inner = sd.group(1) == null ? "" : sd.group(1);

        TreeMap<Integer, String> rowAttrs = new TreeMap<>();
        TreeMap<Integer, TreeMap<Integer, String>> cellXml = new TreeMap<>();
        Matcher rm = ROW.matcher(inner);
        while (rm.find()) {
            Matcher num = ROW_NUM.matcher(rm.group(1));
            if (!num.find()) return UNREADABLE;
            int nr = rowNew(mode, r1, r2, c1, c2, Integer.parseInt(num.group(1)) - 1);
            if (nr < 0) continue;
            if (nr >= MAX_ROWS) return NO_ROOM;
            rowAttrs.put(nr, ROW_EXTRA.matcher(rm.group(1)).replaceAll(""));
            String body = rm.group(2);
            if (body == null) continue;
            Matcher cm = CELL.matcher(body);
            while (cm.find()) {
                String x = cm.group(0);
                Matcher ref = CELL_REF.matcher(x);
                if (!ref.find()) return UNREADABLE;
                int[] p = place(mode, r1, r2, c1, c2, Integer.parseInt(ref.group(2)) - 1, Workbook.colIndex(ref.group(1)));
                if (p == null) continue;
                if (p[0] >= MAX_ROWS || p[1] >= MAX_COLS) return NO_ROOM;
                String moved = "<c r=\"" + Workbook.colName(p[1]) + (p[0] + 1) + "\"" + x.substring(ref.end());
                cellXml.computeIfAbsent(p[0], k -> new TreeMap<>()).put(p[1], moved);
            }
        }

        TreeSet<Integer> rowsOut = new TreeSet<>(rowAttrs.keySet());
        rowsOut.addAll(cellXml.keySet());
        StringBuilder sdb = new StringBuilder("<sheetData>");
        for (int nr : rowsOut) {
            sdb.append("<row r=\"").append(nr + 1).append('"').append(rowAttrs.getOrDefault(nr, ""));
            TreeMap<Integer, String> cs = cellXml.get(nr);
            if (cs == null || cs.isEmpty()) {
                sdb.append("/>");
            } else {
                sdb.append('>');
                for (String x : cs.values()) sdb.append(x);
                sdb.append("</row>");
            }
        }
        sdb.append("</sheetData>");
        String xml = sh.xml.substring(0, sd.start()) + sdb + sh.xml.substring(sd.end());

        if (colsMode(mode)) {
            xml = remapCols(xml, mode, r1, r2, c1, c2);
            if (xml == null) return UNREADABLE;
        }

        // The ranges a conditional format, a validation, a filter or a link watches move with the rows too. A range
        // that the change deletes completely is dropped, which is what Excel does rather than leaving it pointing at
        // #REF!. This runs before the merges are rebuilt, and it never touches a mergeCell or a cell's own r=.
        xml = shiftRectAttrs(xml, mode, r1, r2, c1, c2);

        List<int[]> merges = new ArrayList<>();
        for (int[] m : sh.merges) {
            if (mode == ROWS_DELETE && m[0] >= r1 && m[2] <= r2) continue;
            if (mode == COLS_DELETE && m[1] >= c1 && m[3] <= c2) continue;
            int nr1 = rowNew(mode, r1, r2, c1, c2, m[0]), nr2 = rowNew(mode, r1, r2, c1, c2, m[2]);
            int nc1 = colNew(mode, r1, r2, c1, c2, m[1]), nc2 = colNew(mode, r1, r2, c1, c2, m[3]);
            if (nr1 < 0 || nr2 < 0 || nc1 < 0 || nc2 < 0) return UNREADABLE;
            merges.add(new int[]{nr1, nc1, nr2, nc2});
        }
        Matcher mm = MERGES.matcher(xml);
        if (mm.find()) {
            StringBuilder mb = new StringBuilder();
            if (!merges.isEmpty()) {
                mb.append("<mergeCells count=\"").append(merges.size()).append("\">");
                for (int[] m : merges) mb.append("<mergeCell ref=\"").append(ref(m)).append("\"/>");
                mb.append("</mergeCells>");
            }
            xml = xml.substring(0, mm.start()) + mb + xml.substring(mm.end());
        } else if (!merges.isEmpty()) {
            return UNREADABLE;
        }

        // The formulas in this sheet are rewritten with the move: a reference below the change travels with the cells
        // it names, one above it stays, and a reference into deleted rows becomes #REF!, which is what Excel writes.
        xml = shiftFormulas(xml, mode, r1, r2, c1, c2, sh.name, true);

        Map<Long, Workbook.Cell> cells = new HashMap<>();
        int maxRow = 0, maxCol = 0;
        for (Workbook.Cell c : sh.cells.values()) {
            int[] p = place(mode, r1, r2, c1, c2, c.row, c.col);
            if (p == null) continue;
            Workbook.Cell n = new Workbook.Cell(p[0], p[1]);
            n.styleIdx = c.styleIdx;
            n.type = c.type;
            n.num = c.num;
            n.text = c.text;
            n.formula = FormulaShift.shift(c.formula, mode, r1, r2, c1, c2, sh.name, true);
            cells.put(Workbook.key(p[0], p[1]), n);
            maxRow = Math.max(maxRow, p[0]);
            maxCol = Math.max(maxCol, p[1]);
        }
        xml = DIMENSION.matcher(xml).replaceFirst("<dimension ref=\"A1:" + Workbook.colName(maxCol) + (maxRow + 1) + "\"");

        // Everything is worked out; now the sheet takes the new state in one go.
        sh.xml = xml;
        sh.cells.clear();
        sh.cells.putAll(cells);
        sh.merges.clear();
        sh.merges.addAll(merges);
        if (rowsMode(mode)) {
            IntUnaryOperator f = i -> rowNew(mode, r1, r2, c1, c2, i);
            Map<Integer, Double> heights = movedMap(sh.rowHeights, f);
            Map<Integer, Integer> styles = movedMap(sh.rowStyles, f);
            Set<Integer> hidden = movedSet(sh.hiddenRows, f);
            Set<Integer> defined = movedSet(sh.definedRows, f);
            sh.rowHeights.clear();
            sh.rowHeights.putAll(heights);
            sh.rowStyles.clear();
            sh.rowStyles.putAll(styles);
            sh.hiddenRows.clear();
            sh.hiddenRows.addAll(hidden);
            sh.definedRows.clear();
            sh.definedRows.addAll(defined);
        }
        if (colsMode(mode)) {
            IntUnaryOperator f = i -> colNew(mode, r1, r2, c1, c2, i);
            Map<Integer, Double> widths = movedMap(sh.colWidths, f);
            Set<Integer> hidden = movedSet(sh.hiddenCols, f);
            sh.colWidths.clear();
            sh.colWidths.putAll(widths);
            sh.hiddenCols.clear();
            sh.hiddenCols.addAll(hidden);
        }
        sh.maxRow = maxRow;
        sh.maxCol = maxCol;
        sh.dirty = true;
        wb.shiftNames(sh.name, mode, r1, r2, c1, c2);
        wb.shiftTableParts(sh.path, mode, r1, r2, c1, c2);
        // Another sheet that writes ThisSheet!A5 has to move with it: its references to this sheet are rewritten here,
        // and nothing else on that sheet is touched.
        for (Workbook.Sheet other : wb.sheets) {
            if (other == sh) continue;
            if (other.xml != null && other.xml.indexOf('!') >= 0) {
                other.xml = shiftFormulas(other.xml, mode, r1, r2, c1, c2, sh.name, false);
                other.dirty = true;
            }
            for (Workbook.Cell c : other.cells.values()) {
                if (c.formula != null) c.formula = FormulaShift.shift(c.formula, mode, r1, r2, c1, c2, sh.name, false);
            }
        }
        return null;
    }

    /** Rewrites the column ranges of the cols block for a column change. Returns null when the block cannot be read. */
    private static String remapCols(String xml, int mode, int r1, int r2, int c1, int c2) {
        Matcher cm = COLS.matcher(xml);
        if (!cm.find()) return xml;
        StringBuilder out = new StringBuilder();
        Matcher el = COL.matcher(cm.group(1));
        while (el.find()) {
            String a = el.group(1);
            Matcher lo = COL_MIN.matcher(a), hi = COL_MAX.matcher(a);
            if (!lo.find() || !hi.find()) return null;
            String rest = COL_EXTRA.matcher(a).replaceAll("");
            int runStart = -1, prev = -1;
            for (int i = Integer.parseInt(lo.group(1)) - 1; i <= Integer.parseInt(hi.group(1)) - 1; i++) {
                int n = colNew(mode, r1, r2, c1, c2, i);
                if (n < 0) {
                    if (runStart >= 0) out.append(colXml(runStart, prev, rest));
                    runStart = -1;
                    continue;
                }
                if (runStart < 0) runStart = n;
                else if (n != prev + 1) {
                    out.append(colXml(runStart, prev, rest));
                    runStart = n;
                }
                prev = n;
            }
            if (runStart >= 0) out.append(colXml(runStart, prev, rest));
        }
        String block = out.length() == 0 ? "" : "<cols>" + out + "</cols>";
        return xml.substring(0, cm.start()) + block + xml.substring(cm.end());
    }

    private static String colXml(int from, int to, String rest) {
        return "<col min=\"" + (from + 1) + "\" max=\"" + (to + 1) + "\"" + rest + "/>";
    }

    private static String ref(int[] m) {
        return Workbook.colName(m[1]) + (m[0] + 1) + ":" + Workbook.colName(m[3]) + (m[2] + 1);
    }

    private static <V> Map<Integer, V> movedMap(Map<Integer, V> src, IntUnaryOperator f) {
        Map<Integer, V> out = new HashMap<>();
        for (Map.Entry<Integer, V> e : src.entrySet()) {
            int n = f.applyAsInt(e.getKey());
            if (n >= 0) out.put(n, e.getValue());
        }
        return out;
    }

    private static Set<Integer> movedSet(Set<Integer> src, IntUnaryOperator f) {
        Set<Integer> out = new HashSet<>();
        for (int i : src) {
            int n = f.applyAsInt(i);
            if (n >= 0) out.add(n);
        }
        return out;
    }
}
