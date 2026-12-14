package com.hyv.excelviewer.xlsx;

import com.hyv.excelviewer.Colours;
import com.hyv.excelviewer.FileGuard;
import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.HashMap;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;
import java.util.zip.ZipOutputStream;
import javax.xml.parsers.DocumentBuilderFactory;
import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.NamedNodeMap;
import org.w3c.dom.Node;
import org.w3c.dom.NodeList;

/**
 * Reads an .xlsx file into memory and writes it back. Values, styles, merges, widths and
 * heights are read. Only values are edited: the sheet XML is changed in place, so formulas,
 * other sheets and everything else stay as they were.
 */
public final class Workbook {

    public static final int T_NUM = 0, T_STR = 1, T_BOOL = 2, T_ERR = 3, T_EMPTY = 4;

    public static final class Style {
        public String numFmtCode = "General";
        public boolean bold, italic, underline, strike, wrap;
        public float fontSize = 11f;
        public int fontColor = 0xFF000000;
        public int fillColor = 0; // 0 means no fill
        public String halign = "general";
        public String valign = "bottom";
        public int readingOrder = 0;
        /** Indent level from the file, 0 to 15; it moves left- and right-aligned text in. */
        public int indent = 0;
        /** "sub", "super" or "none". The file never sets it; only a screen look does. */
        public String script = "none";
        /** Screen-only font family (for example "serif"); null shows the device default. Never written to the file. */
        public String fontFace;
        /** The face the file asks for, from the font's name or its theme scheme slot; null when it asks for none. */
        public String themeFace;
        public int borders = 0; // bit 1 left, 2 right, 4 top, 8 bottom

        public boolean isDate() { return CellFormat.isDateCode(numFmtCode); }

        /** A copy with the same values, so a screen-only change never touches the stored style. */
        public Style copy() {
            Style s = new Style();
            s.numFmtCode = numFmtCode;
            s.bold = bold;
            s.italic = italic;
            s.underline = underline;
            s.strike = strike;
            s.wrap = wrap;
            s.fontSize = fontSize;
            s.fontColor = fontColor;
            s.fillColor = fillColor;
            s.halign = halign;
            s.valign = valign;
            s.readingOrder = readingOrder;
            s.indent = indent;
            s.script = script;
            s.fontFace = fontFace;
            s.themeFace = themeFace;
            s.borders = borders;
            return s;
        }
    }

    public static final class Cell {
        public final int row, col; // 0-based
        public int styleIdx;
        public int type = T_EMPTY;
        public double num;
        public String text;
        public String formula; // null when the cell has no formula
        public boolean formulaPlain; // true for an ordinary formula (no shared or array form): the only kind copied or filled

        Cell(int row, int col) { this.row = row; this.col = col; }
    }

    /**
     * The content of one cell (value or formula, not style), kept apart from the sheet so it can be
     * copied, pasted and put back by undo. Values are read with the same fields as Cell.
     */
    public static final class CellValue {
        public static final CellValue EMPTY = new CellValue(T_EMPTY, 0, null, null, false);
        public final int type;
        public final double num;
        public final String text;
        public final String formula; // null when the cell has no formula
        public final boolean formulaPlain;

        public CellValue(int type, double num, String text, String formula, boolean formulaPlain) {
            this.type = type;
            this.num = num;
            this.text = text;
            this.formula = formula;
            this.formulaPlain = formulaPlain;
        }
    }

    /** The content of a cell as it is now; an empty cell gives CellValue.EMPTY. */
    public CellValue snapshot(Sheet sh, int r, int c) {
        Cell cell = sh.cell(r, c);
        if (cell == null) return CellValue.EMPTY;
        return new CellValue(cell.type, cell.num, cell.text, cell.formula, cell.formulaPlain);
    }

    /**
     * Puts a saved content back into a cell, keeping the cell's style. Returns false, and writes nothing,
     * when the content is a formula that is not a plain one (those are never copied or restored).
     */
    public boolean restore(Sheet sh, int r, int c, CellValue v) {
        if (v.formula != null && !v.formulaPlain) return false;
        Cell existing = sh.cell(r, c);
        int style = existing == null ? 0 : existing.styleIdx;
        if (v.formula != null) {
            writeFormula(sh, r, c, style, v.formula);
            return true;
        }
        switch (v.type) {
            case T_NUM: writeCell(sh, r, c, style, T_NUM, v.num, null); break;
            case T_BOOL: writeCell(sh, r, c, style, T_BOOL, v.num, null); break;
            case T_STR: writeCell(sh, r, c, style, T_STR, 0, v.text == null ? "" : v.text); break;
            case T_ERR: writeCell(sh, r, c, style, T_ERR, 0, v.text == null ? "#N/A" : v.text); break;
            default: writeCell(sh, r, c, style, T_EMPTY, 0, null); break;
        }
        return true;
    }

    /**
     * Writes a formula with no saved result, so the file recalculates it when it is opened in a spreadsheet
     * program. This viewer does not calculate formulas, so such a cell shows blank here until then.
     */
    private void writeFormula(Sheet sh, int r, int c, int style, String formula) {
        String ref = colName(c) + (r + 1);
        String attrs = style != 0 ? " s=\"" + style + "\"" : "";
        String cellXml = "<c r=\"" + ref + "\"" + attrs + "><f>" + escape(formula) + "</f></c>";
        Cell cell = new Cell(r, c);
        cell.styleIdx = style;
        cell.type = T_EMPTY;
        cell.formula = formula;
        cell.formulaPlain = true;
        putCell(sh, r, c, cellXml, cell);
        requestFullCalcOnLoad();
    }

    /** Asks the spreadsheet program to recalculate all formulas on open, once a formula has been written. */
    private void requestFullCalcOnLoad() {
        byte[] raw = entries.get("xl/workbook.xml");
        if (raw == null) return;
        String updated = withFullCalcOnLoad(new String(raw, StandardCharsets.UTF_8));
        if (updated != null) entries.put("xl/workbook.xml", updated.getBytes(StandardCharsets.UTF_8));
    }

    /** The workbook part with fullCalcOnLoad set on its calculation settings; null when it cannot be set. */
    static String withFullCalcOnLoad(String xml) {
        if (xml.contains("fullCalcOnLoad=\"1\"")) return xml;
        Matcher m = Pattern.compile("<calcPr\\b[^>]*?/?>").matcher(xml);
        if (m.find()) {
            String tag = m.group();
            String fixed = tag.contains("fullCalcOnLoad=")
                    ? tag.replaceFirst("fullCalcOnLoad=\"[^\"]*\"", "fullCalcOnLoad=\"1\"")
                    : tag.replaceFirst("<calcPr", "<calcPr fullCalcOnLoad=\"1\"");
            return xml.substring(0, m.start()) + fixed + xml.substring(m.end());
        }
        // calcPr comes before these elements in the workbook part; without them it goes at the end.
        Matcher after = Pattern.compile("<(oleSize|customWorkbookViews|pivotCaches|smartTagPr|webPublishing|fileRecoveryPr|webPublishObjects|extLst)\\b").matcher(xml);
        int pos = after.find() ? after.start() : xml.lastIndexOf("</workbook>");
        if (pos < 0) return null;
        return xml.substring(0, pos) + "<calcPr fullCalcOnLoad=\"1\"/>" + xml.substring(pos);
    }

    /** A named range: a workbook name that points at one rectangle of one sheet. Corners are 0-based, top-left first. */
    public static final class Name {
        public final String name;
        public final String scope; // sheet the name belongs to, or null for the whole workbook
        public final String sheet; // sheet the rectangle is on
        public final int r1, c1, r2, c2;

        Name(String name, String scope, String sheet, int r1, int c1, int r2, int c2) {
            this.name = name;
            this.scope = scope;
            this.sheet = sheet;
            this.r1 = r1;
            this.c1 = c1;
            this.r2 = r2;
            this.c2 = c2;
        }

        /** The rectangle as the file writes it: "B2" for one cell, "A1:C5" for a block. */
        public String address() {
            String a = colName(c1) + (r1 + 1);
            return r1 == r2 && c1 == c2 ? a : a + ":" + colName(c2) + (r2 + 1);
        }
    }

    public static final class Sheet {
        public String name;
        public String path;
        public boolean rtl, showGrid = true;
        public final Map<Long, Cell> cells = new HashMap<>();
        public final Map<Integer, Double> colWidths = new HashMap<>(); // in characters
        public final Map<Integer, Double> rowHeights = new HashMap<>(); // in points
        public final List<int[]> merges = new ArrayList<>(); // r1, c1, r2, c2 (0-based)
        // Read-only text of notes (legacy comments) and hyperlinks, keyed by Workbook.key. Nothing here is opened or written.
        public final Map<Long, String> notes = new HashMap<>();
        public final Map<Long, String> links = new HashMap<>();
        // Pictures the file already has on this sheet, read for display only. Nothing is drawn or written back.
        public final List<SheetPictures.Picture> pictures = new ArrayList<>();
        // Text boxes and shapes with text the file already has on this sheet, read for display only. Nothing is drawn or written back.
        public final List<SheetText.Item> texts = new ArrayList<>();
        public List<SheetDrawings.Part> drawingParts = java.util.Collections.emptyList();
        public final Set<Integer> hiddenCols = new HashSet<>(); // marked hidden in the file (0-based)
        public final Set<Integer> hiddenRows = new HashSet<>();
        // Rows the file lists in its row list; with zeroHeight set, every other row is hidden by default.
        public final Set<Integer> definedRows = new HashSet<>();
        public boolean zeroHeight;
        public final Map<Integer, Integer> rowStyles = new HashMap<>(); // row formatting (0-based row -> style index)
        public double defaultColWidth = 8.43;
        public double defaultRowHeight = 15;
        public int maxRow = 0, maxCol = 0; // extent of used cells, 0-based last index
        public boolean dirty;
        String xml;

        public Cell cell(int r, int c) { return cells.get(key(r, c)); }

        /** A column is not shown when it is marked hidden or has zero width. */
        public boolean isColHidden(int c) {
            Double w = colWidths.get(c);
            return hiddenCols.contains(c) || (w != null && w <= 0);
        }

        /** A row is not shown when it is marked hidden or has zero height. */
        public boolean isRowHidden(int r) {
            if (hiddenRows.contains(r)) return true;
            Double h = rowHeights.get(r);
            if (h != null) return h <= 0;
            return zeroHeight && !definedRows.contains(r);
        }

        /** Column indexes below count that are shown, in order. */
        public List<Integer> visibleCols(int count) {
            List<Integer> out = new ArrayList<>();
            for (int c = 0; c < count; c++) if (!isColHidden(c)) out.add(c);
            return out;
        }
    }

    private final Map<String, byte[]> entries = new LinkedHashMap<>();
    // Cells read so far over all sheets, checked against MAX_CELLS.
    private long cellCount;
    private final List<String> sst = new ArrayList<>();
    private final List<Style> styles = new ArrayList<>();
    private int[] theme = DEFAULT_THEME;
    /** The theme's font slots: major latin, major complex script, minor latin, minor complex script. */
    private String[] themeFonts = DEFAULT_THEME_FONTS;
    public final List<Sheet> sheets = new ArrayList<>();
    // Sheets the file hides; they are read but not listed until revealSheet moves one into sheets.
    public final List<Sheet> hiddenSheets = new ArrayList<>();
    // Named ranges the file defines (hidden names and names with formulas are left out).
    public final List<Name> names = new ArrayList<>();
    public boolean date1904;
    // Size in bytes of the file as it was read (the menu shows it).
    public int sourceSize;

    public static long key(int r, int c) { return ((long) r << 14) | c; }

    /** Most bytes one part may hold once unpacked, and most for the whole file. Bigger files are refused. */
    static final int MAX_PART_BYTES = 150 * 1024 * 1024;
    static final long MAX_TOTAL_BYTES = 150L * 1024 * 1024;
    /** Most parts (files inside the zip) a workbook may hold, and most cells over all its sheets. Bigger files are refused. */
    static final int MAX_PARTS = 2000;
    static final long MAX_CELLS = 1_000_000L;
    /** Excel itself allows 64000 cell formats; more than that is not a real workbook. */
    static final int MAX_XFS = 64000;
    /** The last column Excel has is 16384 (XFD); a column past it is not real. */
    static final int MAX_COLUMNS = 16384;

    public static Workbook load(byte[] data) throws IOException {
        return load(data, MAX_PART_BYTES, MAX_TOTAL_BYTES);
    }

    /** Shown for a file Office has encrypted: the app cannot open it and does not offer to remove the password. */
    public static final String LOCKED_MESSAGE = "هذا الملف محمي، ولا يمكن فتحه هنا";

    /** The file is encrypted (an Office container, not a workbook). */
    public static final class LockedFileException extends IOException {
        public LockedFileException() {
            super(LOCKED_MESSAGE);
        }
    }


    static Workbook load(byte[] data, int partLimit, long totalLimit) throws IOException {
        if (FileGuard.isOle(data)) {
            throw new LockedFileException();
        }
        Workbook wb = new Workbook();
        wb.sourceSize = data.length;
        long total = 0;
        try (ZipInputStream zin = new ZipInputStream(new ByteArrayInputStream(data))) {
            ZipEntry e;
            int parts = 0;
            while ((e = zin.getNextEntry()) != null) {
                if (++parts > MAX_PARTS) throw new IOException("too many parts");
                if (e.isDirectory()) continue;
                ByteArrayOutputStream bo = new ByteArrayOutputStream();
                byte[] buf = new byte[8192];
                int n;
                while ((n = zin.read(buf)) > 0) {
                    if (bo.size() + n > partLimit) throw new IOException("part too big");
                    if (total + bo.size() + n > totalLimit) throw new IOException("file too big");
                    bo.write(buf, 0, n);
                }
                total += bo.size();
                if (total > totalLimit) throw new IOException("file too big");
                wb.entries.put(e.getName(), bo.toByteArray());
            }
        }
        try {
            wb.parseAll();
        } catch (Exception ex) {
            throw new IOException("bad workbook", ex);
        }
        return wb;
    }

    private void parseAll() throws Exception {
        byte[] sstBytes = entries.get("xl/sharedStrings.xml");
        if (sstBytes != null) {
            Document d = parseXml(sstBytes);
            NodeList si = d.getElementsByTagName("si");
            if (si.getLength() > MAX_CELLS) throw new IOException("too many strings");
            for (int i = 0; i < si.getLength(); i++) sst.add(textOf((Element) si.item(i)));
        }
        byte[] thBytes = entries.get("xl/theme/theme1.xml");
        if (thBytes != null) {
            theme = parseTheme(thBytes);
            themeFonts = parseThemeFonts(thBytes);
        }
        byte[] stBytes = entries.get("xl/styles.xml");
        if (stBytes != null) parseStyles(parseXml(stBytes));

        Document wbDoc = parseXml(need("xl/workbook.xml"));
        Element wbEl = (Element) wbDoc.getElementsByTagName("workbook").item(0);
        NodeList pr = wbDoc.getElementsByTagName("workbookPr");
        if (pr.getLength() > 0) date1904 = "1".equals(((Element) pr.item(0)).getAttribute("date1904"))
                || "true".equals(((Element) pr.item(0)).getAttribute("date1904"));
        Map<String, String> rels = new HashMap<>();
        Document rd = parseXml(need("xl/_rels/workbook.xml.rels"));
        NodeList rl = rd.getElementsByTagName("Relationship");
        for (int i = 0; i < rl.getLength(); i++) {
            Element r = (Element) rl.item(i);
            rels.put(r.getAttribute("Id"), r.getAttribute("Target"));
        }
        NodeList sl = wbDoc.getElementsByTagName("sheet");
        boolean anyVisible = false;
        for (int i = 0; i < sl.getLength(); i++) if (!hiddenSheet((Element) sl.item(i))) anyVisible = true;
        for (int i = 0; i < sl.getLength(); i++) {
            Element s = (Element) sl.item(i);
            // Hidden sheets are not listed while a visible one exists. When every sheet is hidden, all of them stay.
            boolean hidden = anyVisible && hiddenSheet(s);
            String target = rels.get(relId(s));
            if (target == null) continue;
            String path = partPath(target);
            byte[] sb = entries.get(path);
            if (sb == null) continue;
            Sheet sh = new Sheet();
            sh.name = s.getAttribute("name");
            sh.path = path;
            sh.xml = plainXml(new String(sb, StandardCharsets.UTF_8));
            Document sd = parseXml(sb);
            parseSheet(sh, sd);
            try {
                parseNotesAndLinks(sh, path, sd);
            } catch (Exception ignored) {
                // A damaged notes or links part leaves those lists empty; the sheet still opens.
            }
            sh.pictures.addAll(SheetPictures.read(entries, path)); // a damaged picture is skipped, the sheet opens
            sh.drawingParts = SheetDrawings.read(entries,path);
            sh.texts.addAll(SheetText.read(entries, path)); // damaged text boxes are skipped, the sheet opens
            if (hidden) hiddenSheets.add(sh);
            else sheets.add(sh);
        }
        if (sheets.isEmpty()) throw new IOException("no sheets");
        NodeList dn = wbDoc.getElementsByTagName("definedName");
        for (int i = 0; i < dn.getLength(); i++) {
            Element d = (Element) dn.item(i);
            if (flag(d.getAttribute("hidden")) || d.getAttribute("name").startsWith("_xlnm")) continue;
            String scope = null;
            try {
                int li = Integer.parseInt(d.getAttribute("localSheetId").trim());
                if (li >= 0 && li < sl.getLength()) scope = ((Element) sl.item(li)).getAttribute("name");
            } catch (NumberFormatException e) {
                continue; // a scope we cannot read: the name is left out
            }
            Name n = parseName(d.getAttribute("name"), scope, d.getTextContent());
            if (n != null) names.add(n);
        }
        // A table the file defines (a "tblData" style name) is a name too: a formula may point at it, and the table
        // part carries its own rectangle, which a defined name does not always do.
        try {
            readTableNames();
        } catch (RuntimeException ignored) {
            // A damaged table part leaves the sheets as they are; the name simply does not resolve.
        }
        // Formulas are computed once the whole workbook is read: a cell that carries a saved value keeps it, and only a
        // cell with no value at all is worked out here. A formula this build cannot compute shows the error Excel would.
        try {
            Formula.evaluateMissing(this);
        } catch (RuntimeException ignored) {
            // A formula engine that trips over one workbook leaves the values the file already had, never a blank grid.
        }
    }

    /** Reads every table part and records its name as the rectangle it covers. */
    private void readTableNames() {
        for (Map.Entry<String, byte[]> e : new java.util.ArrayList<>(entries.entrySet())) {
            String part = e.getKey();
            if (!part.startsWith("xl/tables/") || !part.endsWith(".xml")) continue;
            Element table;
            try {
                table = parseXml(e.getValue()).getDocumentElement();
            } catch (Exception bad) {
                continue;
            }
            String name = table.getAttribute("displayName");
            if (name.isEmpty()) name = table.getAttribute("name");
            String ref = table.getAttribute("ref");
            if (name.isEmpty() || ref.isEmpty()) continue;
            String[] ends = ref.split(":");
            int[] a = refToRowCol(ends[0]);
            int[] b = ends.length > 1 ? refToRowCol(ends[1]) : a;
            if (a == null || b == null) continue;
            String sheet = sheetOfTablePart(part);
            if (sheet == null) continue;
            names.add(new Name(name, null, sheet, a[0], a[1], b[0], b[1]));
        }
    }

    /** The sheet a table part belongs to, found through the worksheet's own relationships. */
    private String sheetOfTablePart(String part) {
        String file = part.substring(part.lastIndexOf('/') + 1);
        for (Sheet sh : sheets) {
            if (sh.path == null) continue;
            String rels = "xl/worksheets/_rels/" + sh.path.substring(sh.path.lastIndexOf('/') + 1) + ".rels";
            byte[] bytes = entries.get(rels);
            if (bytes == null) continue;
            String text = new String(bytes, java.nio.charset.StandardCharsets.UTF_8);
            if (text.contains("tables/" + file)) return sh.name;
        }
        for (Sheet sh : hiddenSheets) {
            if (sh.path == null) continue;
            String rels = "xl/worksheets/_rels/" + sh.path.substring(sh.path.lastIndexOf('/') + 1) + ".rels";
            byte[] bytes = entries.get(rels);
            if (bytes == null) continue;
            String text = new String(bytes, java.nio.charset.StandardCharsets.UTF_8);
            if (text.contains("tables/" + file)) return sh.name;
        }
        return null;
    }

    private byte[] need(String name) throws IOException {
        byte[] b = entries.get(name);
        if (b == null) throw new IOException("missing part");
        return b;
    }

    /**
     * Moves a hidden sheet into the visible sheets, after the last one. Returns its new index, or -1 when there is no such
     * hidden sheet. The file itself is not changed: the sheet is only shown in the app.
     */
    public int revealSheet(int hiddenIndex) {
        if (hiddenIndex < 0 || hiddenIndex >= hiddenSheets.size()) return -1;
        sheets.add(hiddenSheets.remove(hiddenIndex));
        return sheets.size() - 1;
    }

    /** A sheet Excel hides (hidden or veryHidden). */
    static boolean hiddenSheet(Element s) {
        String st = s.getAttribute("state");
        return "hidden".equals(st) || "veryHidden".equals(st);
    }

    private static final Pattern NAME_REF = Pattern.compile(
            "(?:'((?:[^']|'')+)'|([^'!,()=+\\-*/&<>\\s]+))!\\$?([A-Za-z]{1,3})\\$?(\\d+)(?::\\$?([A-Za-z]{1,3})\\$?(\\d+))?");

    /**
     * Reads what a defined name points at. Only a plain rectangle on one sheet counts ("Sheet1!$A$1:$C$5", "'My sheet'!$B$2");
     * whole columns, formulas, lists of areas and errors give null.
     */
    static Name parseName(String name, String scope, String refersTo) {
        if (name == null || name.isEmpty() || refersTo == null) return null;
        Matcher m = NAME_REF.matcher(refersTo.trim());
        if (!m.matches()) return null;
        String sheet = m.group(1) != null ? m.group(1).replace("''", "'") : m.group(2);
        int[] a = refToRowCol(m.group(3) + m.group(4));
        int[] b = m.group(5) != null ? refToRowCol(m.group(5) + m.group(6)) : a;
        if (a == null || b == null || a[0] < 0 || a[1] < 0 || b[0] < 0 || b[1] < 0) return null;
        return new Name(name, scope, sheet, Math.min(a[0], b[0]), Math.min(a[1], b[1]),
                Math.max(a[0], b[0]), Math.max(a[1], b[1]));
    }

    /** Longest note or link text kept for display; longer text is cut and marked. */
    static final int TEXT_LIMIT = 2000;
    private static final String REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /**
     * Reads the notes and hyperlinks of one sheet. Targets are resolved from the sheet's relationship part, so a
     * link is kept as text only. A sheet without either simply gets empty lists.
     */
    private void parseNotesAndLinks(Sheet sh, String sheetPath, Document sd) throws Exception {
        int slash = sheetPath.lastIndexOf('/');
        String dir = sheetPath.substring(0, slash + 1);
        byte[] rb = entries.get(dir + "_rels/" + sheetPath.substring(slash + 1) + ".rels");
        Map<String, String> targets = new HashMap<>();
        String commentsPath = null;
        if (rb != null) {
            NodeList rl = parseXml(rb).getElementsByTagName("Relationship");
            for (int i = 0; i < rl.getLength(); i++) {
                Element r = (Element) rl.item(i);
                String target = r.getAttribute("Target");
                if (target.isEmpty()) continue;
                targets.put(r.getAttribute("Id"), target);
                if (!"External".equalsIgnoreCase(r.getAttribute("TargetMode"))
                        && r.getAttribute("Type").endsWith("/comments") && commentsPath == null) {
                    commentsPath = partPath((target.startsWith("/") ? "" : "/" + dir) + target);
                }
            }
        }
        if (commentsPath != null && entries.get(commentsPath) != null) {
            try {
                NodeList cl = parseXml(entries.get(commentsPath)).getElementsByTagName("comment");
                for (int i = 0; i < cl.getLength(); i++) {
                    Element cm = (Element) cl.item(i);
                    int[] rc = refToRowCol(cm.getAttribute("ref"));
                    if (rc == null) continue;
                    NodeList tl = cm.getElementsByTagName("text");
                    if (tl.getLength() == 0) continue;
                    String text = textOf((Element) tl.item(0)).trim();
                    if (!text.isEmpty()) sh.notes.put(key(rc[0], rc[1]), cutText(text));
                }
            } catch (Exception ignored) {
                // A damaged notes part leaves no notes; the links below are still read.
                sh.notes.clear();
            }
        }
        NodeList hl = sd.getElementsByTagName("hyperlink");
        for (int i = 0; i < hl.getLength(); i++) {
            Element h = (Element) hl.item(i);
            int[] rc = refToRowCol(h.getAttribute("ref").split(":")[0]);
            if (rc == null) continue;
            String rid = h.getAttribute("r:id");
            if (rid.isEmpty()) rid = h.getAttributeNS(REL_NS, "id");
            String text = "";
            if (!rid.isEmpty() && targets.containsKey(rid)) text = targets.get(rid);
            else if (h.hasAttribute("location") && !h.getAttribute("location").isEmpty()) text = "داخل الملف: " + h.getAttribute("location");
            if (!text.isEmpty()) sh.links.put(key(rc[0], rc[1]), cutText(text.trim()));
        }
    }

    private static String cutText(String text) {
        return text.length() > TEXT_LIMIT ? text.substring(0, TEXT_LIMIT) + "…" : text;
    }

    /** The part a sheet target names: absolute targets start at the root, the others are read from xl/. */
    static String partPath(String target) {
        String t = target.startsWith("/") ? target.substring(1) : "xl/" + target;
        List<String> out = new ArrayList<>();
        for (String seg : t.split("/")) {
            if (seg.isEmpty() || seg.equals(".")) continue;
            if (seg.equals("..")) {
                if (!out.isEmpty()) out.remove(out.size() - 1);
                continue;
            }
            out.add(seg);
        }
        return String.join("/", out);
    }

    static Document parseXml(byte[] b) throws Exception {
        String text = new String(b, StandardCharsets.UTF_8);
        // No part may declare a DTD: entity tricks are the usual way to blow a small file up, and none are needed.
        // The check runs on the bytes read as UTF-16 too, so a part saved in that encoding cannot slip past.
        if (FileGuard.declaresDtd(text) || FileGuard.declaresDtd(new String(b, StandardCharsets.UTF_16LE))
                || FileGuard.declaresDtd(new String(b, StandardCharsets.UTF_16BE))) throw new IOException("doctype refused");
        DocumentBuilderFactory f = DocumentBuilderFactory.newInstance();
            // No Xerces-only feature is asked for: Android's parser rejects those, and a hardening switch must never
            // be the reason a file will not open. The DTD check above is what refuses the risky files.
        try {
            f.setFeature(javax.xml.XMLConstants.FEATURE_SECURE_PROCESSING, true);
        } catch (Exception ignored) {
            // This parser does not support the switch. The DTD check above already refuses the risky files.
        }
        f.setExpandEntityReferences(false);
        String plain = plainXml(text);
        byte[] src = plain == text ? b : plain.getBytes(StandardCharsets.UTF_8);
        return f.newDocumentBuilder().parse(new ByteArrayInputStream(src));
    }

    private static final String MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static final Pattern PREFIXED_NAME = Pattern.compile("<(/?)[A-Za-z_][\\w.-]*:(?=[A-Za-z_])");
    private static final Pattern MAIN_PREFIX_DECL = Pattern.compile(
            "xmlns:[A-Za-z_][\\w.-]*=\"" + Pattern.quote(MAIN_NS) + "\"");

    /**
     * Some writers put a prefix on every element name (x:row, x:c). The reader looks for plain names, so the
     * prefix is dropped, and the main namespace becomes the default one so the rewritten part stays valid.
     * Text without prefixed names comes back as the same object.
     */
    static String plainXml(String s) {
        if (!PREFIXED_NAME.matcher(s).find()) return s;
        String out = PREFIXED_NAME.matcher(s).replaceAll("<$1");
        if (!out.contains("xmlns=\"")) out = MAIN_PREFIX_DECL.matcher(out).replaceFirst("xmlns=\"" + MAIN_NS + "\"");
        return out;
    }

    /** The r:id of a sheet entry. The prefix of the relationship namespace can differ, so any prefix ending in id counts. */
    static String relId(Element e) {
        if (e.hasAttribute("r:id")) return e.getAttribute("r:id");
        NamedNodeMap at = e.getAttributes();
        for (int i = 0; i < at.getLength(); i++) {
            String n = at.item(i).getNodeName();
            if (n.endsWith(":id")) return at.item(i).getNodeValue();
        }
        return "";
    }

    /**
     * The text of a shared or inline string: its own text and the text of its runs. Phonetic hints (rPh) are
     * left out, as Excel shows them only in the formula bar.
     */
    static String textOf(Element el) {
        StringBuilder sb = new StringBuilder();
        for (Node n = el.getFirstChild(); n != null; n = n.getNextSibling()) {
            if (!(n instanceof Element)) continue;
            String name = n.getNodeName();
            if (name.equals("t")) {
                sb.append(n.getTextContent());
            } else if (name.equals("r")) {
                for (Node c = n.getFirstChild(); c != null; c = c.getNextSibling()) {
                    if (c instanceof Element && c.getNodeName().equals("t")) sb.append(c.getTextContent());
                }
            }
        }
        return sb.toString();
    }

    private void parseStyles(Document d) throws IOException {
        int[] palette = parsePalette(d);
        Map<Integer, String> fmts = new HashMap<>();
        NodeList nf = d.getElementsByTagName("numFmt");
        for (int i = 0; i < nf.getLength(); i++) {
            Element e = (Element) nf.item(i);
            fmts.put(intAttr(e, "numFmtId", -1), e.getAttribute("formatCode"));
        }
        List<Element> fonts = children(d, "fonts", "font");
        List<Element> fills = children(d, "fills", "fill");
        List<Element> borders = children(d, "borders", "border");
        List<Element> xfs = children(d, "cellXfs", "xf");
        if (xfs.size() > MAX_XFS) throw new IOException("too many styles");
        for (Element xf : xfs) {
            Style st = new Style();
            int fmtId = intAttr(xf, "numFmtId", 0);
            st.numFmtCode = fmts.containsKey(fmtId) ? fmts.get(fmtId) : CellFormat.builtinCode(fmtId);
            int fontId = intAttr(xf, "fontId", 0);
            if (fontId < fonts.size()) readFont(st, fonts.get(fontId), theme, palette, themeFonts);
            int fillId = intAttr(xf, "fillId", 0);
            if (fillId < fills.size()) st.fillColor = readFill(fills.get(fillId), theme, palette);
            int borderId = intAttr(xf, "borderId", 0);
            if (borderId < borders.size()) st.borders = readBorder(borders.get(borderId));
            NodeList al = xf.getElementsByTagName("alignment");
            if (al.getLength() > 0) {
                Element a = (Element) al.item(0);
                if (a.hasAttribute("horizontal")) st.halign = a.getAttribute("horizontal");
                if (a.hasAttribute("vertical")) st.valign = a.getAttribute("vertical");
                st.wrap = "1".equals(a.getAttribute("wrapText")) || "true".equals(a.getAttribute("wrapText"));
                st.readingOrder = intAttr(a, "readingOrder", 0);
                st.indent = Math.max(0, Math.min(15, intAttr(a, "indent", 0)));
            }
            styles.add(st);
        }
    }

    private static List<Element> children(Document d, String parentTag, String childTag) {
        List<Element> out = new ArrayList<>();
        NodeList p = d.getElementsByTagName(parentTag);
        if (p.getLength() == 0) return out;
        NodeList c = ((Element) p.item(0)).getElementsByTagName(childTag);
        for (int i = 0; i < c.getLength(); i++) out.add((Element) c.item(i));
        return out;
    }

    /** Parses a number found in the file's own XML; the fallback is used when it is missing, not a number, or too big. */
    private static int parseCount(String s, int def) {
        try {
            long v = Long.parseLong(s);
            return v >= 0 && v <= Integer.MAX_VALUE ? (int) v : def;
        } catch (NumberFormatException ex) {
            return def;
        }
    }

    private static int intAttr(Element e, String name, int def) {
        try {
            return e.hasAttribute(name) ? Integer.parseInt(e.getAttribute(name)) : def;
        } catch (NumberFormatException ex) {
            return def;
        }
    }

    /** A font flag such as bold: present, and not switched off with val="0" or "false". */
    private static boolean onElement(Element f, String tag) {
        NodeList l = f.getElementsByTagName(tag);
        if (l.getLength() == 0) return false;
        String v = ((Element) l.item(0)).getAttribute("val");
        return !("0".equals(v) || "false".equals(v));
    }

    private static void readFont(Style st, Element f, int[] theme, int[] palette, String[] themeFonts) {
        st.bold = onElement(f, "b");
        st.italic = onElement(f, "i");
        st.strike = onElement(f, "strike");
        NodeList ul = f.getElementsByTagName("u");
        st.underline = ul.getLength() > 0 && !"none".equals(((Element) ul.item(0)).getAttribute("val")) && onElement(f, "u");
        NodeList sz = f.getElementsByTagName("sz");
        if (sz.getLength() > 0) {
            try {
                st.fontSize = Float.parseFloat(((Element) sz.item(0)).getAttribute("val"));
            } catch (NumberFormatException ignored) {
                // A font size that is not a number keeps the default size.
            }
        }
        NodeList col = f.getElementsByTagName("color");
        if (col.getLength() > 0) {
            Element c = (Element) col.item(0);
            if (c.hasAttribute("rgb")) st.fontColor = argb(c.getAttribute("rgb"), 0xFF000000);
            else if (c.hasAttribute("indexed")) st.fontColor = indexedColor(intAttr(c, "indexed", 0), palette);
            else if (c.hasAttribute("theme")) st.fontColor = themeColor(theme, intAttr(c, "theme", 1), tintOf(c));
        }
        // The face a cell asks for: a scheme slot that follows the theme, or a name written into the file. A cell that
        // names neither keeps the reader's default, which is what every cell drew in before this was read at all.
        NodeList sc = f.getElementsByTagName("scheme");
        String slot = sc.getLength() > 0 ? ((Element) sc.item(0)).getAttribute("val") : "";
        NodeList nm = f.getElementsByTagName("name");
        String named = nm.getLength() > 0 ? ((Element) nm.item(0)).getAttribute("val") : "";
        if ("major".equals(slot)) st.themeFace = themeFonts[0];
        else if ("minor".equals(slot)) st.themeFace = themeFonts[2];
        else if (named != null && !named.isEmpty()) st.themeFace = themeFont(named, themeFonts);
    }

    /** The face a font name stands for: the theme's own slots when it names one, otherwise the name itself. */
    static String themeFont(String name, String[] themeFonts) {
        if ("+mj-lt".equals(name)) return themeFonts[0];
        if ("+mj-cs".equals(name)) return themeFonts[1];
        if ("+mn-lt".equals(name)) return themeFonts[2];
        if ("+mn-cs".equals(name)) return themeFonts[3];
        return name;
    }

    /**
     * The theme's font slots, in the order major latin, major complex script, minor latin, minor complex script. An
     * empty complex script slot falls back to the latin face of the same set, as a reader without that slot must.
     */
    static String[] parseThemeFonts(byte[] xml) {
        String[] out = DEFAULT_THEME_FONTS.clone();
        try {
            Element scheme = firstNamed(parseXml(xml), "fontScheme");
            if (scheme == null) return out;
            Element major = firstNamed(scheme, "majorFont");
            Element minor = firstNamed(scheme, "minorFont");
            if (major != null) {
                String latin = faceOf(major, "latin"), cs = faceOf(major, "cs");
                if (latin != null) out[0] = latin;
                out[1] = cs != null ? cs : out[0];
            }
            if (minor != null) {
                String latin = faceOf(minor, "latin"), cs = faceOf(minor, "cs");
                if (latin != null) out[2] = latin;
                out[3] = cs != null ? cs : out[2];
            }
        } catch (Exception ignored) {
            return DEFAULT_THEME_FONTS;
        }
        return out;
    }

    private static String faceOf(Element set, String slot) {
        Element face = firstNamed(set, slot);
        if (face == null) return null;
        String name = face.getAttribute("typeface");
        return name == null || name.isEmpty() ? null : name;
    }

    private static int readFill(Element f, int[] theme, int[] palette) {
        NodeList pf = f.getElementsByTagName("patternFill");
        if (pf.getLength() == 0) return 0;
        Element p = (Element) pf.item(0);
        String type = p.getAttribute("patternType");
        if (type.isEmpty() || "none".equals(type) || "gray125".equals(type)) return 0;
        NodeList fg = p.getElementsByTagName("fgColor");
        if (fg.getLength() == 0) return 0xFFFFFFFF;
        Element c = (Element) fg.item(0);
        if (c.hasAttribute("rgb")) return argb(c.getAttribute("rgb"), 0xFFFFFFFF);
        if (c.hasAttribute("indexed")) return indexedColor(intAttr(c, "indexed", 0), palette);
        if (c.hasAttribute("theme")) return themeColor(theme, intAttr(c, "theme", 0), tintOf(c));
        return 0xFFFFFFFF;
    }

    /** Legacy indexed palette, indexes 0 to 63 (SpreadsheetML default). 64 and 65 are system colours. */
    private static final String[] INDEXED_HEX = {
            "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
            "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
            "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080",
            "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF",
            "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF",
            "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99",
            "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696",
            "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333"};

    /** Custom palette from the styles part (colors/indexedColors), or null when the file has none. */
    static int[] parsePalette(Document d) {
        List<Element> cs = children(d, "indexedColors", "rgbColor");
        if (cs.isEmpty()) return null;
        int[] out = new int[cs.size()];
        for (int i = 0; i < out.length; i++) out[i] = argb(cs.get(i).getAttribute("rgb"), 0xFF000000);
        return out;
    }

    /** Test helper: the custom palette of a styles part given as XML bytes, or null. */
    static int[] parsePalette(byte[] styleXml) {
        try {
            return parsePalette(parseXml(styleXml));
        } catch (Exception e) {
            return null;
        }
    }

    /**
     * ARGB of an indexed colour. A custom palette in the file replaces the legacy one for the indexes it holds;
     * 64 is the system foreground (black) and 65 the system background (white).
     */
    static int indexedColor(int idx, int[] custom) {
        if (custom != null && idx >= 0 && idx < custom.length) return custom[idx];
        if (idx == 64) return 0xFF000000;
        if (idx == 65) return 0xFFFFFFFF;
        if (idx >= 0 && idx < INDEXED_HEX.length) return 0xFF000000 | Integer.parseInt(INDEXED_HEX[idx], 16);
        return 0xFF000000;
    }

    private static double tintOf(Element c) {
        try {
            return c.hasAttribute("tint") ? Double.parseDouble(c.getAttribute("tint")) : 0;
        } catch (NumberFormatException ex) {
            return 0;
        }
    }

    private static int readBorder(Element b) {
        int bits = 0;
        if (hasBorder(b, "left")) bits |= 1;
        if (hasBorder(b, "right")) bits |= 2;
        if (hasBorder(b, "top")) bits |= 4;
        if (hasBorder(b, "bottom")) bits |= 8;
        return bits;
    }

    private static boolean hasBorder(Element b, String side) {
        NodeList l = b.getElementsByTagName(side);
        if (l.getLength() == 0) return false;
        Element e = (Element) l.item(0);
        return e.hasAttribute("style") && !e.getAttribute("style").isEmpty();
    }

    /** ARGB from an 8-digit AARRGGBB (or 6-digit RRGGBB) string. */
    static int argb(String s, int def) {
        try {
            // Excel ignores the alpha byte in cell colours (writers often put 00 there), so force opaque.
            if (s.length() == 8) return 0xFF000000 | (int) Long.parseLong(s, 16);
            if (s.length() == 6) return 0xFF000000 | (int) Long.parseLong(s, 16);
        } catch (NumberFormatException ignored) {
            // Not a hex colour: the caller's default applies.
        }
        return def;
    }

    // Office default palette, used when the file has no usable theme part.
    // Index order is SpreadsheetML's: lt1, dk1, lt2, dk2, accent1..accent6.
    private static final int[] DEFAULT_THEME = {
            0xFFFFFFFF, 0xFF000000, 0xFFE7E6E6, 0xFF44546A, 0xFF4472C4,
            0xFFED7D31, 0xFFA5A5A5, 0xFFFFC000, 0xFF5B9BD5, 0xFF70AD47};
    private static final String[] THEME_SLOTS = {
            "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"};

    /** Colours of the file's theme part in index order, or the default palette when it has none. */
    /** The fonts a workbook with no theme part draws in: the Office defaults. */
    static final String[] DEFAULT_THEME_FONTS = { "Calibri", "Arial", "Calibri", "Arial" };

    static int[] parseTheme(byte[] xml) {
        try {
            Element scheme = firstNamed(parseXml(xml), "clrScheme");
            if (scheme == null) return DEFAULT_THEME;
            int[] out = new int[THEME_SLOTS.length];
            for (int i = 0; i < THEME_SLOTS.length; i++) {
                out[i] = DEFAULT_THEME[i];
                Element slot = firstNamed(scheme, THEME_SLOTS[i]);
                if (slot == null) continue;
                Element srgb = firstNamed(slot, "srgbClr");
                Element sys = firstNamed(slot, "sysClr");
                if (srgb != null) out[i] = argb(srgb.getAttribute("val"), out[i]);
                else if (sys != null) out[i] = argb(sys.getAttribute("lastClr"), out[i]);
            }
            return out;
        } catch (Exception ex) {
            return DEFAULT_THEME;
        }
    }

    /** First element below node with this name, ignoring any namespace prefix (theme parts use "a:"). */
    private static Element firstNamed(Node node, String local) {
        Element root = node instanceof Document ? ((Document) node).getDocumentElement() : (Element) node;
        List<Element> all = new ArrayList<>();
        all.add(root);
        NodeList desc = root.getElementsByTagName("*");
        for (int i = 0; i < desc.getLength(); i++) all.add((Element) desc.item(i));
        for (Element e : all) {
            String n = e.getNodeName();
            if (n.substring(n.indexOf(':') + 1).equals(local)) return e;
        }
        return null;
    }

    static int themeColor(int[] theme, int idx, double tint) {
        int base = idx >= 0 && idx < theme.length ? theme[idx] : 0xFF000000;
        return applyTint(base, tint);
    }

    /**
     * Excel's theme tint: the colour's lightness in HLS is scaled down for a negative tint
     * and moved towards white for a positive one. Hue and saturation stay the same.
     */
    static int applyTint(int argb, double tint) {
        if (tint == 0 || Double.isNaN(tint)) return argb;
        double r = ((argb >> 16) & 0xFF) / 255.0, g = ((argb >> 8) & 0xFF) / 255.0, b = (argb & 0xFF) / 255.0;
        double max = Math.max(r, Math.max(g, b)), min = Math.min(r, Math.min(g, b));
        double l = (max + min) / 2, s = 0, h = 0;
        if (max != min) {
            double d = max - min;
            s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
            if (max == r) h = (g - b) / d + (g < b ? 6 : 0);
            else if (max == g) h = (b - r) / d + 2;
            else h = (r - g) / d + 4;
            h /= 6;
        }
        l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
        double nr, ng, nb;
        if (s == 0) {
            nr = ng = nb = l;
        } else {
            double q = l < 0.5 ? l * (1 + s) : l + s - l * s;
            double p = 2 * l - q;
            nr = Colours.hue(p, q, h + 1.0 / 3);
            ng = Colours.hue(p, q, h);
            nb = Colours.hue(p, q, h - 1.0 / 3);
        }
        return 0xFF000000 | (channel(nr) << 16) | (channel(ng) << 8) | channel(nb);
    }

    private static int channel(double v) {
        return (int) Math.max(0, Math.min(255, Math.round(v * 255)));
    }

    /**
     * Width in screen pixels of a column whose width (in characters, padding included, as the file
     * stores it) is given. Uses Excel's rule with a maximum digit width of 7 px (default font).
     */
    /** A number from the file, or def when the text is not a finite number. */
    static double finiteOr(String text, double def) {
        try {
            double d = Double.parseDouble(text.trim());
            return Double.isNaN(d) || Double.isInfinite(d) ? def : d;
        } catch (NumberFormatException | NullPointerException e) {
            return def;
        }
    }

    /** A default size from the file: a finite positive number, else def. Zero would draw every row or column at nothing. */
    static double usableOr(String text, double def) {
        double d = finiteOr(text, def);
        return d > 0 ? d : def;
    }

    public static int columnPixels(double width) {
        return columnPixels(width, 7);
    }

    static int columnPixels(double width, int maxDigitWidth) {
        if (!(width > 0) || Double.isInfinite(width)) return 0;
        return (int) Math.floor(((256 * width + 128 / maxDigitWidth) / 256) * maxDigitWidth);
    }

    private void parseSheet(Sheet sh, Document d) throws IOException {
        NodeList sv = d.getElementsByTagName("sheetView");
        if (sv.getLength() > 0) {
            Element e = (Element) sv.item(0);
            sh.rtl = "1".equals(e.getAttribute("rightToLeft")) || "true".equals(e.getAttribute("rightToLeft"));
            if (e.hasAttribute("showGridLines")) sh.showGrid = !"0".equals(e.getAttribute("showGridLines"))
                    && !"false".equals(e.getAttribute("showGridLines"));
        }
        NodeList fp = d.getElementsByTagName("sheetFormatPr");
        if (fp.getLength() > 0) {
            Element e = (Element) fp.item(0);
            sh.zeroHeight = flag(e.getAttribute("zeroHeight"));
            if (e.hasAttribute("defaultColWidth")) sh.defaultColWidth = usableOr(e.getAttribute("defaultColWidth"), 8.43);
            else if (e.hasAttribute("baseColWidth")) sh.defaultColWidth = intAttr(e, "baseColWidth", 8) + 0.71;
            if (e.hasAttribute("defaultRowHeight")) sh.defaultRowHeight = usableOr(e.getAttribute("defaultRowHeight"), 15);
        }
        NodeList cols = d.getElementsByTagName("col");
        for (int i = 0; i < cols.getLength(); i++) {
            Element e = (Element) cols.item(i);
            int min = intAttr(e, "min", 1), max = Math.min(intAttr(e, "max", min), MAX_COLUMNS);
            if (e.hasAttribute("width")) {
                double w = finiteOr(e.getAttribute("width"), -1);
                if (w >= 0) for (int c = min; c <= max; c++) sh.colWidths.put(c - 1, w);
            }
            if (flag(e.getAttribute("hidden"))) for (int c = min; c <= max; c++) sh.hiddenCols.add(c - 1);
        }
        NodeList rows = d.getElementsByTagName("row");
        int prevRow = -1;
        for (int i = 0; i < rows.getLength(); i++) {
            Element re = (Element) rows.item(i);
            // A row without r comes right after the row before it, and its cells without r follow on from column A.
            int r = re.getAttribute("r").isEmpty() ? prevRow + 1 : intAttr(re, "r", prevRow + 2) - 1;
            prevRow = r;
            // A row past the last row Excel has is not part of the sheet.
            if (r < 0 || r >= SheetMove.MAX_ROWS) continue;
            sh.definedRows.add(r);
            int nextCol = 0;
            if (re.hasAttribute("ht")) {
                double ht = finiteOr(re.getAttribute("ht"), -1);
                if (ht >= 0) sh.rowHeights.put(r, ht);
            }
            if (flag(re.getAttribute("hidden"))) sh.hiddenRows.add(r);
            // A formatted row gives its style to the empty cells of that row, as Excel draws them.
            if (flag(re.getAttribute("customFormat")) && re.hasAttribute("s")) sh.rowStyles.put(r, intAttr(re, "s", 0));
            NodeList cs = re.getElementsByTagName("c");
            for (int j = 0; j < cs.getLength(); j++) {
                Element ce = (Element) cs.item(j);
                int[] rc = ce.getAttribute("r").isEmpty() ? new int[]{r, nextCol} : refToRowCol(ce.getAttribute("r"));
                if (rc == null || rc[1] >= SheetMove.MAX_COLS) continue;
                nextCol = rc[1] + 1;
                if (++cellCount > MAX_CELLS) throw new IOException("too many cells");
                Cell cell = new Cell(rc[0], rc[1]);
                cell.styleIdx = intAttr(ce, "s", 0);
                readCellValue(cell, ce, sh);
                sh.cells.put(key(rc[0], rc[1]), cell);
                sh.maxRow = Math.max(sh.maxRow, rc[0]);
                sh.maxCol = Math.max(sh.maxCol, rc[1]);
            }
        }
        NodeList mc = d.getElementsByTagName("mergeCell");
        for (int i = 0; i < mc.getLength(); i++) {
            String ref = ((Element) mc.item(i)).getAttribute("ref");
            String[] parts = ref.split(":");
            int[] a = refToRowCol(parts[0]);
            int[] b = parts.length > 1 ? refToRowCol(parts[1]) : a;
            if (a != null && b != null) sh.merges.add(new int[]{a[0], a[1], b[0], b[1]});
        }
    }

    /** XML boolean attribute: "1" or "true". */
    private static boolean flag(String v) {
        return "1".equals(v) || "true".equals(v);
    }

    private void readCellValue(Cell cell, Element ce, Sheet sh) {
        String t = ce.getAttribute("t");
        // A writer that leaves the type off a cell still writes its text as an inline string; without the attribute
        // the cell used to fall through to the number branch and come out empty.
        if (t.isEmpty() && ce.getElementsByTagName("is").getLength() > 0) t = "inlineStr";
        NodeList fl = ce.getElementsByTagName("f");
        if (fl.getLength() > 0) {
            cell.formula = fl.item(0).getTextContent();
            cell.formulaPlain = !((Element) fl.item(0)).hasAttribute("t");
        }
        NodeList vl = ce.getElementsByTagName("v");
        String v = vl.getLength() > 0 ? vl.item(0).getTextContent() : null;
        switch (t) {
            case "s":
                cell.type = T_STR;
                int idx = v == null ? -1 : parseCount(v.trim(), -1);
                cell.text = idx >= 0 && idx < sst.size() ? sst.get(idx) : "";
                break;
            case "inlineStr": {
                cell.type = T_STR;
                NodeList is = ce.getElementsByTagName("is");
                cell.text = is.getLength() > 0 ? textOf((Element) is.item(0)) : "";
                break;
            }
            case "str":
                cell.type = T_STR;
                cell.text = v == null ? "" : v;
                break;
            case "b":
                cell.type = T_BOOL;
                cell.num = v != null && v.trim().equals("1") ? 1 : 0;
                break;
            case "d": {
                // ISO 8601 date (written by some tools): stored as the serial number that Excel keeps for it.
                Double serial = v == null ? null : isoSerial(v, date1904);
                if (serial != null) {
                    cell.type = T_NUM;
                    cell.num = serial;
                } else {
                    cell.type = T_STR;
                    cell.text = v == null ? "" : v;
                }
                break;
            }
            case "e":
                cell.type = T_ERR;
                cell.text = v == null ? "#N/A" : v;
                break;
            default:
                if (v == null || v.trim().isEmpty()) {
                    cell.type = T_EMPTY;
                } else {
                    cell.type = T_NUM;
                    try {
                        cell.num = Double.parseDouble(v.trim());
                    } catch (NumberFormatException ex) {
                        cell.type = T_STR;
                        cell.text = v;
                    }
                }
        }
    }

    private static final long MILLIS_PER_DAY = 86400000L;
    private static final Pattern ISO_DATE = Pattern.compile(
            "(\\d{4})-(\\d{2})-(\\d{2})(?:T(\\d{2}):(\\d{2})(?::(\\d{2})(?:\\.\\d+)?)?)?Z?");

    /**
     * The Excel serial number of an ISO 8601 date or date and time, in the 1900 or the 1904 system; null when the
     * text is not such a date. Plain calendar arithmetic in UTC, so it runs on every Android version the app supports.
     */
    static Double isoSerial(String text, boolean is1904) {
        Matcher m = ISO_DATE.matcher(text.trim());
        if (!m.matches()) return null;
        int y = Integer.parseInt(m.group(1)), mo = Integer.parseInt(m.group(2)), d = Integer.parseInt(m.group(3));
        if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
        int h = m.group(4) == null ? 0 : Integer.parseInt(m.group(4));
        int mi = m.group(5) == null ? 0 : Integer.parseInt(m.group(5));
        int sec = m.group(6) == null ? 0 : Integer.parseInt(m.group(6));
        if (h > 23 || mi > 59 || sec > 59) return null;
        java.util.GregorianCalendar cal = new java.util.GregorianCalendar(java.util.TimeZone.getTimeZone("UTC"));
        cal.clear();
        cal.set(y, mo - 1, d);
        java.util.GregorianCalendar base = new java.util.GregorianCalendar(java.util.TimeZone.getTimeZone("UTC"));
        base.clear();
        if (is1904) base.set(1904, 0, 1);
        else base.set(1899, 11, 30);
        long days = (cal.getTimeInMillis() - base.getTimeInMillis()) / MILLIS_PER_DAY;
        return days + (h * 3600 + mi * 60 + sec) / 86400.0;
    }

    public Style styleOf(Cell c) {
        if (c == null || c.styleIdx < 0 || c.styleIdx >= styles.size()) return new Style();
        return styles.get(c.styleIdx);
    }

    /** The style a grid position is drawn with: the cell's own style, else the style of its formatted row. */
    public Style styleAt(Sheet sh, int r, int c) {
        Cell cell = sh.cell(r, c);
        if (cell != null) return styleOf(cell);
        Integer rs = sh.rowStyles.get(r);
        if (rs == null || rs < 0 || rs >= styles.size()) return new Style();
        return styles.get(rs);
    }

    /** Text as it should be shown in the grid. */
    public String displayText(Cell c) {
        if (c == null) return "";
        switch (c.type) {
            case T_NUM: return CellFormat.westernDigits(CellFormat.formatNumber(c.num, styleOf(c).numFmtCode, date1904));
            case T_STR:
            case T_ERR: return c.text == null ? "" : CellFormat.westernDigits(c.text);
            case T_BOOL: return c.num != 0 ? "TRUE" : "FALSE";
            default: return "";
        }
    }

    /**
     * Text to put in the editor: plain numbers, dates in the cell's own format, text as is.
     * Percent and currency cells show the formatted text, as the grid does, when that text reads back as a number.
     */
    public String editText(Cell c) {
        if (c == null) return "";
        if (c.type == T_NUM) {
            String code = styleOf(c).numFmtCode;
            if (styleOf(c).isDate()) return displayText(c);
            if (isPercentOrCurrency(code)) {
                String shown = displayText(c);
                if (CellFormat.parseNumber(shown) != null) return shown;
            }
            return CellFormat.plainNumber(c.num);
        }
        // Text is edited as stored, so an unchanged text is not rewritten with other digits.
        if (c.type == T_STR) return c.text == null ? "" : c.text;
        return displayText(c);
    }

    /**
     * Text for the formula line: a formula cell shows its formula with the equals sign, read-only;
     * every other cell shows what editText gives.
     */
    public String viewText(Cell c) {
        if (c != null && c.formula != null && !c.formula.isEmpty()) return "=" + c.formula;
        return CellFormat.westernDigits(editText(c));
    }

    /** True when a number format shows a percent sign or a currency. */
    static boolean isPercentOrCurrency(String code) {
        return code != null && (code.contains("%") || hasCurrencyFormat(code));
    }

    /** True when the typed text differs from what the cell shows, so it has to be stored. */
    public boolean needsSave(Sheet sh, int r, int c, String typed) {
        return !typed.equals(editText(sh.cell(r, c)));
    }

    /**
     * Sets a value typed by the user. Returns null on success, or a short reason on failure.
     * Formula cells are read-only in this version.
     */
    public String setValue(Sheet sh, int r, int c, String input) {
        String result = setValueRaw(sh, r, c, input);
        // A sheet is recalculated as a whole after an edit: correct, and cheap at sheet sizes. The edited cell's
        // dependents therefore follow it, and a formula cell that was showing a saved value shows the computed one.
        if (result == null) {
            try {
                // The whole workbook, not just this sheet: a formula on another sheet may point at the edited cell.
                Formula.evaluateMissing(this);
            } catch (RuntimeException ignored) {
                // a formula that trips leaves the values the sheet already had
            }
        }
        return result;
    }

    private String setValueRaw(Sheet sh, int r, int c, String input) {
        Cell existing = sh.cell(r, c);
        if (existing != null && existing.formula != null) return "formula";
        String t = input == null ? "" : input.trim();
        int style = existing == null ? 0 : existing.styleIdx;
        if (t.isEmpty()) {
            writeCell(sh, r, c, style, T_EMPTY, 0, null);
            return null;
        }
        // A cell that holds text keeps being text, so digits typed into it (codes, leading zeros) stay as typed.
        // A cell formatted as Text (@) keeps what is typed as text too, as Excel does.
        Cell probe = new Cell(r, c);
        probe.styleIdx = style;
        String code = styleOf(probe).numFmtCode;
        boolean wasText = existing != null && existing.type == T_STR;
        boolean textCell = wasText || "@".equals(code.trim());
        Double num = textCell ? null : CellFormat.parseNumber(t);
        // Accounting form typed as (100) is -100, as Excel reads it.
        if (num == null && !textCell && t.matches("\\(\\s*[^()]+\\s*\\)")) {
            Double inside = CellFormat.parseNumber(t.substring(1, t.length() - 1).trim());
            if (inside != null) num = -inside;
        }
        // A currency sign typed into a cell whose format has no currency keeps the text as typed.
        if (num != null && CellFormat.hasCurrencyMark(t) && !hasCurrencyFormat(code)) num = null;
        // Percent cells: a typed 10 means 10% (as Excel), a typed 0.1 is already 10%; a typed 50% is always 50%.
        if (num != null && code.contains("%") && !t.contains("%") && Math.abs(num) >= 1) num = num / 100.0;
        // A percent typed into a General cell is stored as the fraction and shown as a percent, as Excel does.
        if (num != null && t.contains("%") && "General".equals(code.trim())) {
            double p = num * 100;
            style = percentStyle(style, Math.abs(p - Math.rint(p)) > 1e-9);
        }
        if (num == null && !textCell && styleOf(probe).isDate()) {
            num = CellFormat.parseDate(t, date1904);
        }
        // TRUE or FALSE typed into a cell that is not text becomes a boolean, as Excel does.
        if (num == null && !textCell && (t.equalsIgnoreCase("TRUE") || t.equalsIgnoreCase("FALSE"))) {
            writeCell(sh, r, c, style, T_BOOL, t.equalsIgnoreCase("TRUE") ? 1 : 0, null);
            return null;
        }
        if (num != null) {
            writeCell(sh, r, c, style, T_NUM, num, null);
        } else {
            writeCell(sh, r, c, style, T_STR, 0, input);
        }
        return null;
    }

    private final Map<Integer, Integer> percentStyles = new HashMap<>();

    /**
     * The style index of a copy of the given style that shows a percent: 0% or, with decimals, 0.00%.
     * The copy is added to the styles of the saved file, so the percent survives a save. When the styles
     * part cannot be extended, the style is returned as it was.
     */
    private int percentStyle(int style, boolean decimals) {
        int fmtId = decimals ? 10 : 9;
        Integer known = percentStyles.get(style * 2 + (decimals ? 1 : 0));
        if (known != null) return known;
        byte[] stylesXml = entries.get("xl/styles.xml");
        if (stylesXml == null || style < 0 || style >= styles.size()) return style;
        String xml = new String(stylesXml, StandardCharsets.UTF_8);
        Matcher block = Pattern.compile("<cellXfs count=\"(\\d+)\"[^>]*>(.*?)</cellXfs>", Pattern.DOTALL).matcher(xml);
        if (!block.find()) return style;
        Matcher xfm = Pattern.compile("<xf\\b[^>]*?/>|<xf\\b[^>]*?>.*?</xf>", Pattern.DOTALL).matcher(block.group(2));
        List<String> xfs = new ArrayList<>();
        while (xfm.find()) xfs.add(xfm.group());
        if (xfs.size() != styles.size() || parseCount(block.group(1), -1) != xfs.size()) return style;
        String src = xfs.get(style);
        int gt = src.indexOf('>');
        String head = src.substring(0, gt).replaceAll("\\s+(numFmtId|applyNumberFormat)=\"[^\"]*\"", "");
        String added = head.replaceFirst("<xf", "<xf numFmtId=\"" + fmtId + "\" applyNumberFormat=\"1\"") + src.substring(gt);
        int newIdx = xfs.size();
        String updated = xml.replace(block.group(0), block.group(0)
                .replaceFirst("<cellXfs count=\"\\d+\"", "<cellXfs count=\"" + (newIdx + 1) + "\"")
                .replace("</cellXfs>", added + "</cellXfs>"));
        entries.put("xl/styles.xml", updated.getBytes(StandardCharsets.UTF_8));
        Style copy = styles.get(style).copy();
        copy.numFmtCode = decimals ? "0.00%" : "0%";
        styles.add(copy);
        percentStyles.put(style * 2 + (decimals ? 1 : 0), newIdx);
        return newIdx;
    }

    /** True when a number format shows a currency: a [$...] block or a currency sign in the code. */
    static boolean hasCurrencyFormat(String code) {
        return code.contains("[$") || code.contains("$") || code.contains("€") || code.contains("£")
                || code.contains("¥") || code.contains("₹") || code.contains("₩") || code.contains("₺")
                || code.contains("₽") || code.contains("ر.س") || code.contains("د.") || code.contains("ج.م")
                || code.contains("ل.ل") || code.contains("ريال") || code.contains("دولار") || code.contains("درهم")
                || code.contains("دينار") || code.contains("جنيه") || code.contains("يورو");
    }

    private void writeCell(Sheet sh, int r, int c, int style, int type, double num, String text) {
        String ref = colName(c) + (r + 1);
        String attrs = style != 0 ? " s=\"" + style + "\"" : "";
        String cellXml;
        if (type == T_EMPTY) cellXml = "<c r=\"" + ref + "\"" + attrs + "/>";
        else if (type == T_NUM) cellXml = "<c r=\"" + ref + "\"" + attrs + "><v>" + CellFormat.plainNumber(num) + "</v></c>";
        else if (type == T_BOOL) cellXml = "<c r=\"" + ref + "\"" + attrs + " t=\"b\"><v>" + (num != 0 ? 1 : 0) + "</v></c>";
        else if (type == T_ERR) cellXml = "<c r=\"" + ref + "\"" + attrs + " t=\"e\"><v>" + escape(text) + "</v></c>";
        else cellXml = "<c r=\"" + ref + "\"" + attrs + " t=\"inlineStr\"><is><t xml:space=\"preserve\">" + escape(text) + "</t></is></c>";

        Cell cell = new Cell(r, c);
        cell.styleIdx = style;
        cell.type = type == T_EMPTY ? T_EMPTY : type == T_NUM ? T_NUM : type == T_BOOL ? T_BOOL : type == T_ERR ? T_ERR : T_STR;
        cell.num = num;
        cell.text = text;
        putCell(sh, r, c, cellXml, cell);
    }

    /** Replaces the element of one cell in the sheet (or inserts it) and records the cell in the sheet's map. */
    private void putCell(Sheet sh, int r, int c, String cellXml, Cell cell) {
        String ref = colName(c) + (r + 1);
        Pattern p = Pattern.compile("<c\\s+r=\"" + ref + "\"(?=[\\s/>])[^>]*?(?:/>|>.*?</c>)", Pattern.DOTALL);
        Matcher m = p.matcher(sh.xml);
        if (m.find()) {
            sh.xml = sh.xml.substring(0, m.start()) + cellXml + sh.xml.substring(m.end());
        } else {
            sh.xml = insertCell(sh.xml, r, c, cellXml);
        }
        sh.cells.put(key(r, c), cell);
        sh.maxRow = Math.max(sh.maxRow, r);
        sh.maxCol = Math.max(sh.maxCol, c);
        sh.dirty = true;
    }

    private static String insertCell(String xml, int r, int c, String cellXml) {
        Pattern rowP = Pattern.compile("<row\\s+r=\"" + (r + 1) + "\"(?=[\\s/>])([^>]*?)(?:/>|>(.*?)</row>)", Pattern.DOTALL);
        Matcher rm = rowP.matcher(xml);
        if (rm.find()) {
            String attrs = rm.group(1);
            String inner = rm.group(2) == null ? "" : rm.group(2);
            int pos = inner.length();
            Matcher cm = Pattern.compile("<c\\s+r=\"([A-Z]+)\\d+\"").matcher(inner);
            while (cm.find()) {
                if (colIndex(cm.group(1)) > c) { pos = cm.start(); break; }
            }
            String newInner = inner.substring(0, pos) + cellXml + inner.substring(pos);
            return xml.substring(0, rm.start()) + "<row r=\"" + (r + 1) + "\"" + attrs + ">" + newInner + "</row>" + xml.substring(rm.end());
        }
        String newRow = "<row r=\"" + (r + 1) + "\">" + cellXml + "</row>";
        Matcher allRows = Pattern.compile("<row\\s+r=\"(\\d+)\"").matcher(xml);
        while (allRows.find()) {
            if (parseCount(allRows.group(1), -1) > r + 1) {
                return xml.substring(0, allRows.start()) + newRow + xml.substring(allRows.start());
            }
        }
        if (xml.contains("<sheetData/>")) return xml.replace("<sheetData/>", "<sheetData>" + newRow + "</sheetData>");
        int end = xml.indexOf("</sheetData>");
        if (end < 0) return xml;
        return xml.substring(0, end) + newRow + xml.substring(end);
    }

    /** Border choices for a range. ALL and NONE set every edge of the cells; the others add an edge of the range. */
    public enum BorderMode { NONE, ALL, OUTLINE, TOP, BOTTOM, LEFT, RIGHT }

    /** The most cells one tool change may touch, so a huge range cannot make the file slow. */
    public static final int MAX_RANGE_CELLS = 20000;

    private static final Map<String, Integer> BUILTIN_FORMATS = new HashMap<>();
    static {
        BUILTIN_FORMATS.put("General", 0);
        BUILTIN_FORMATS.put("0", 1);
        BUILTIN_FORMATS.put("0.00", 2);
        BUILTIN_FORMATS.put("#,##0", 3);
        BUILTIN_FORMATS.put("#,##0.00", 4);
        BUILTIN_FORMATS.put("0%", 9);
        BUILTIN_FORMATS.put("0.00%", 10);
    }

    /** Style indexes already made for a (base, format, borders, wrap) choice, so a range reuses them. */
    private final Map<String, Integer> restyled = new HashMap<>();

    /** Border bits (1 left, 2 right, 4 top, 8 bottom) of one cell after a mode is applied to the range. */
    static int borderBits(int current, int r, int c, int r1, int c1, int r2, int c2, BorderMode mode) {
        switch (mode) {
            case NONE: return 0;
            case ALL: return 15;
            case OUTLINE: {
                int b = current;
                if (r == r1) b |= 4;
                if (r == r2) b |= 8;
                if (c == c1) b |= 1;
                if (c == c2) b |= 2;
                return b;
            }
            case TOP: return r == r1 ? current | 4 : current;
            case BOTTOM: return r == r2 ? current | 8 : current;
            case LEFT: return c == c1 ? current | 1 : current;
            case RIGHT: return c == c2 ? current | 2 : current;
            default: return current;
        }
    }

    /**
     * The number format code after one more or one fewer decimal place, or null when the code cannot take the change
     * (dates, text, quoted text, or nothing to take away).
     */
    static String withDecimal(String code, boolean more) {
        if (code == null || CellFormat.isDateCode(code) || code.contains("@") || code.contains("\"")) return null;
        if (code.equals("General")) return more ? "0.0" : null;
        int semi = code.indexOf(';');
        String first = semi < 0 ? code : code.substring(0, semi);
        String rest = semi < 0 ? "" : code.substring(semi);
        int i = first.lastIndexOf(']') + 1;
        while (i < first.length() && first.charAt(i) != '0' && first.charAt(i) != '#') i++;
        if (i >= first.length()) return null;
        int j = i;
        while (j < first.length() && "0#,".indexOf(first.charAt(j)) >= 0) j++;
        String out;
        if (j < first.length() && first.charAt(j) == '.') {
            int k = j + 1;
            while (k < first.length() && "0#".indexOf(first.charAt(k)) >= 0) k++;
            int d = k - (j + 1);
            if (more) {
                out = first.substring(0, k) + "0" + first.substring(k);
            } else {
                if (d == 0) return null;
                out = d == 1 ? first.substring(0, j) + first.substring(k) : first.substring(0, k - 1) + first.substring(k);
            }
        } else {
            if (!more) return null;
            out = first.substring(0, j) + ".0" + first.substring(j);
        }
        return out + rest;
    }

    private static String borderSide(String side, boolean on) {
        return on ? "<" + side + " style=\"thin\"><color auto=\"1\"/></" + side + ">" : "<" + side + "/>";
    }

    /** What one style change sets. The defaults (null, -1) keep the old value of that part. */
    static final class Restyle {
        String fmt;                 // number format code, null keeps it
        int bits = -1;              // border bits, -1 keeps them
        int wrap = -1;              // -1 keeps it, 0 off, 1 on
        int bold = -1, italic = -1, underline = -1, strike = -1; // -1 keeps it, 0 off, 1 on
        double size = -1;           // font size in points, -1 keeps it
        Integer color;              // font colour as ARGB, null keeps it

        boolean font() {
            return bold >= 0 || italic >= 0 || underline >= 0 || strike >= 0 || size >= 0 || color != null;
        }

        String key() {
            return fmt + "|" + bits + "|" + wrap + "|" + bold + "|" + italic + "|" + underline + "|" + strike
                    + "|" + size + "|" + color;
        }
    }

    /**
     * The font element with some parts replaced: a flag set to 0 or 1 is taken out and put back as asked, the size
     * and colour are replaced when given. Everything else in the font (name, family, scheme) stays as it was.
     */
    static String fontWith(String font, Restyle edit) {
        int gt = font.indexOf('>');
        boolean selfClosing = font.charAt(gt - 1) == '/';
        String head = selfClosing ? font.substring(0, gt - 1) : font.substring(0, gt);
        String body = selfClosing ? "" : font.substring(gt + 1, font.lastIndexOf("</font>"));
        StringBuilder add = new StringBuilder();
        if (edit.bold >= 0) { body = withoutTag(body, "b"); if (edit.bold == 1) add.append("<b/>"); }
        if (edit.italic >= 0) { body = withoutTag(body, "i"); if (edit.italic == 1) add.append("<i/>"); }
        if (edit.underline >= 0) { body = withoutTag(body, "u"); if (edit.underline == 1) add.append("<u/>"); }
        if (edit.strike >= 0) { body = withoutTag(body, "strike"); if (edit.strike == 1) add.append("<strike/>"); }
        if (edit.size >= 0) {
            body = withoutTag(body, "sz");
            double s = edit.size;
            add.append("<sz val=\"").append(s == Math.rint(s) ? String.valueOf((long) s) : String.valueOf(s)).append("\"/>");
        }
        if (edit.color != null) {
            body = withoutTag(body, "color");
            add.append("<color rgb=\"").append(String.format("%08X", edit.color)).append("\"/>");
        }
        return head + ">" + body + add + "</font>";
    }

    /** The font parts of one kind (an empty tag or a tag with text) taken out of a font body. */
    private static String withoutTag(String body, String tag) {
        return body.replaceAll("<" + tag + "\\b[^>]*/>|<" + tag + "\\b[^>]*>[^<]*</" + tag + ">", "");
    }

    /** The xf element with a number format, a border, a wrap setting and a font replaced (-1 keeps the old value). */
    private static String rewriteXf(String src, int fmtId, int borderId, int wrap, int fontId) {
        int gt = src.indexOf('>');
        boolean selfClosing = src.charAt(gt - 1) == '/';
        String head = selfClosing ? src.substring(0, gt - 1) : src.substring(0, gt);
        String body = selfClosing ? "" : src.substring(gt + 1, src.lastIndexOf("</xf>"));
        // Only the attributes this change replaces are taken out; the others (number format, border, font) stay.
        String replaced = (fmtId >= 0 ? "numFmtId|applyNumberFormat|" : "") + (borderId >= 0 ? "borderId|applyBorder|" : "")
                + (fontId >= 0 ? "fontId|applyFont|" : "");
        if (!replaced.isEmpty()) {
            head = head.replaceAll("\\s+(" + replaced.substring(0, replaced.length() - 1) + ")=\"[^\"]*\"", "");
        }
        if (fmtId >= 0) head += " numFmtId=\"" + fmtId + "\" applyNumberFormat=\"1\"";
        if (borderId >= 0) head += " borderId=\"" + borderId + "\" applyBorder=\"1\"";
        if (fontId >= 0) head += " fontId=\"" + fontId + "\" applyFont=\"1\"";
        if (wrap >= 0) {
            int a = body.indexOf("<alignment");
            if (a >= 0) {
                int end = body.indexOf('>', a);
                String tag = body.substring(a, end + 1).replaceAll("\\s+wrapText=\"[^\"]*\"", "");
                if (wrap == 1) tag = tag.replaceFirst("(/?>)$", " wrapText=\"1\"$1");
                body = body.substring(0, a) + tag + body.substring(end + 1);
            } else if (wrap == 1) {
                body = "<alignment wrapText=\"1\"/>" + body;
                head += " applyAlignment=\"1\"";
            }
        }
        return head + ">" + body + "</xf>";
    }

    /**
     * Adds a cell style to the styles part: the base style with a number format (null keeps it), border bits
     * (-1 keeps them) and wrap (-1 keeps it, 0 off, 1 on). Returns the new style index, or base when the styles
     * part cannot be extended. The new style is only added; the old one stays for other cells.
     */
    private int restyle(int base, Restyle edit) {
        if (base < 0 || base >= styles.size()) return base;
        String fmt = edit.fmt;
        int bits = edit.bits, wrap = edit.wrap;
        String key = base + "|" + edit.key();
        Integer known = restyled.get(key);
        if (known != null) return known;
        byte[] stylesPart = entries.get("xl/styles.xml");
        if (stylesPart == null) return base;
        String xml = new String(stylesPart, StandardCharsets.UTF_8);
        int fmtId = -1;
        if (fmt != null) {
            Integer builtin = BUILTIN_FORMATS.get(fmt);
            Matcher existing = Pattern.compile("<numFmt numFmtId=\"(\\d+)\" formatCode=\"" + Pattern.quote(escape(fmt)) + "\"").matcher(xml);
            if (builtin != null) {
                fmtId = builtin;
            } else if (existing.find() && (fmtId = parseCount(existing.group(1), -1)) >= 0) {
                // The format is already in the file: reuse its id.
            } else {
                int next = 164;
                Matcher all = Pattern.compile("<numFmt numFmtId=\"(\\d+)\"").matcher(xml);
                while (all.find()) next = (int) Math.min(Integer.MAX_VALUE, Math.max((long) next, (long) parseCount(all.group(1), 0) + 1));
                String entry = "<numFmt numFmtId=\"" + next + "\" formatCode=\"" + escape(fmt) + "\"/>";
                Matcher counted = Pattern.compile("<numFmts count=\"(\\d+)\"\\s*>").matcher(xml);
                if (counted.find()) {
                    int end = xml.indexOf("</numFmts>", counted.end());
                    int cnt = parseCount(counted.group(1), -1);
                    if (end < 0 || cnt < 0) return base;
                    xml = xml.substring(0, counted.start()) + "<numFmts count=\"" + (cnt + 1)
                            + "\">" + xml.substring(counted.end(), end) + entry + xml.substring(end);
                } else if (xml.contains("<numFmts")) {
                    return base;
                } else {
                    int fonts = xml.indexOf("<fonts");
                    if (fonts < 0) return base;
                    xml = xml.substring(0, fonts) + "<numFmts count=\"1\">" + entry + "</numFmts>" + xml.substring(fonts);
                }
                fmtId = next;
            }
        }
        int borderId = -1;
        if (bits >= 0) {
            Matcher bc = Pattern.compile("<borders count=\"(\\d+)\"\\s*>").matcher(xml);
            if (!bc.find()) return base;
            int end = xml.indexOf("</borders>", bc.end());
            if (end < 0) return base;
            borderId = parseCount(bc.group(1), -1);
            if (borderId < 0) return base;
            String border = "<border>" + borderSide("left", (bits & 1) != 0) + borderSide("right", (bits & 2) != 0)
                    + borderSide("top", (bits & 4) != 0) + borderSide("bottom", (bits & 8) != 0) + "<diagonal/></border>";
            xml = xml.substring(0, bc.start()) + "<borders count=\"" + (borderId + 1) + "\">"
                    + xml.substring(bc.end(), end) + border + xml.substring(end);
        }
        Matcher block = Pattern.compile("<cellXfs count=\"(\\d+)\"[^>]*>(.*?)</cellXfs>", Pattern.DOTALL).matcher(xml);
        if (!block.find()) return base;
        Matcher xfm = Pattern.compile("<xf\\b[^>]*?/>|<xf\\b[^>]*?>.*?</xf>", Pattern.DOTALL).matcher(block.group(2));
        List<String> xfs = new ArrayList<>();
        while (xfm.find()) xfs.add(xfm.group());
        if (xfs.size() != styles.size() || parseCount(block.group(1), -1) != xfs.size()) return base;
        int added = xfs.size();
        int fontId = -1;
        if (edit.font()) {
            // A font change adds one font to the fonts part; the old font stays for the other cells.
            Matcher fb = Pattern.compile("(<fonts\\b[^>]*>)(.*?)</fonts>", Pattern.DOTALL).matcher(xml);
            if (!fb.find()) return base;
            Matcher fc = Pattern.compile("count=\"(\\d+)\"").matcher(fb.group(1));
            if (!fc.find()) return base;
            Matcher bf = Pattern.compile("\\bfontId=\"(\\d+)\"").matcher(xfs.get(base));
            int baseFont = bf.find() ? parseCount(bf.group(1), 0) : 0;
            Matcher fm = Pattern.compile("<font\\b[^>]*?/>|<font\\b[^>]*?>.*?</font>", Pattern.DOTALL).matcher(fb.group(2));
            List<String> fonts = new ArrayList<>();
            while (fm.find()) fonts.add(fm.group());
            if (fonts.size() != parseCount(fc.group(1), -1) || baseFont >= fonts.size()) return base;
            fontId = fonts.size();
            String open = fb.group(1).replaceFirst("count=\"\\d+\"", "count=\"" + (fontId + 1) + "\"");
            xml = xml.substring(0, fb.start()) + open + fb.group(2) + fontWith(fonts.get(baseFont), edit)
                    + "</fonts>" + xml.substring(fb.end());
        }
        String newXf = rewriteXf(xfs.get(base), fmtId, borderId, wrap, fontId);
        String updatedBlock = block.group(0)
                .replaceFirst("<cellXfs count=\"\\d+\"", "<cellXfs count=\"" + (added + 1) + "\"")
                .replace("</cellXfs>", newXf + "</cellXfs>");
        xml = xml.replace(block.group(0), updatedBlock);
        entries.put("xl/styles.xml", xml.getBytes(StandardCharsets.UTF_8));
        Style copy = styles.get(base).copy();
        if (fmt != null) copy.numFmtCode = fmt;
        if (bits >= 0) copy.borders = bits;
        if (wrap >= 0) copy.wrap = wrap == 1;
        if (edit.bold >= 0) copy.bold = edit.bold == 1;
        if (edit.italic >= 0) copy.italic = edit.italic == 1;
        if (edit.underline >= 0) copy.underline = edit.underline == 1;
        if (edit.strike >= 0) copy.strike = edit.strike == 1;
        if (edit.size >= 0) copy.fontSize = (float) edit.size;
        if (edit.color != null) copy.fontColor = edit.color;
        styles.add(copy);
        restyled.put(key, added);
        return added;
    }

    /** Points one cell at a style index. The value and type of the cell stay as they are. */
    private void setStyleIdx(Sheet sh, int r, int c, int idx) {
        String ref = colName(c) + (r + 1);
        Cell cell = sh.cell(r, c);
        Matcher m = Pattern.compile("<c\\s+r=\"" + ref + "\"(?=[\\s/>])[^>]*>").matcher(sh.xml);
        if (m.find()) {
            String tag = m.group().replaceAll("\\s+s=\"[^\"]*\"", "").replaceFirst("(/?>)$", " s=\"" + idx + "\"$1");
            sh.xml = sh.xml.substring(0, m.start()) + tag + sh.xml.substring(m.end());
        } else {
            sh.xml = insertCell(sh.xml, r, c, "<c r=\"" + ref + "\" s=\"" + idx + "\"/>");
        }
        if (cell == null) {
            cell = new Cell(r, c);
            sh.cells.put(key(r, c), cell);
        }
        cell.styleIdx = idx;
        sh.maxRow = Math.max(sh.maxRow, r);
        sh.maxCol = Math.max(sh.maxCol, c);
        sh.dirty = true;
    }

    private interface Change { int styleFor(int base, int r, int c); }

    /** Runs a style change on every cell of the rectangle with corners (ra, ca) and (rb, cb). True when a cell changed. */
    private boolean changeRange(Sheet sh, int ra, int ca, int rb, int cb, Change change) {
        int r1 = Math.min(ra, rb), r2 = Math.max(ra, rb), c1 = Math.min(ca, cb), c2 = Math.max(ca, cb);
        if (sh == null || r1 < 0 || c1 < 0 || (long) (r2 - r1 + 1) * (c2 - c1 + 1) > MAX_RANGE_CELLS) return false;
        boolean changed = false;
        for (int r = r1; r <= r2; r++) {
            for (int c = c1; c <= c2; c++) {
                Cell cell = sh.cell(r, c);
                int base = cell == null ? 0 : cell.styleIdx;
                int idx = change.styleFor(base, r, c);
                if (idx != base) {
                    setStyleIdx(sh, r, c, idx);
                    changed = true;
                }
            }
        }
        return changed;
    }

    /** Puts a border mode on a range. Returns true when a cell changed. */
    public boolean setBorders(Sheet sh, int ra, int ca, int rb, int cb, BorderMode mode) {
        final int r1 = Math.min(ra, rb), r2 = Math.max(ra, rb), c1 = Math.min(ca, cb), c2 = Math.max(ca, cb);
        return changeRange(sh, ra, ca, rb, cb, (base, r, c) -> {
            if (base >= styles.size()) return base;
            int cur = styles.get(base).borders;
            int next = borderBits(cur, r, c, r1, c1, r2, c2, mode);
            if (next == cur) return base;
            Restyle e = new Restyle();
            e.bits = next;
            return restyle(base, e);
        });
    }

    /** Puts a number format code on a range, for example "0.00", "#,##0.00", "0%" or "$#,##0.00". */
    public boolean setNumberFormat(Sheet sh, int ra, int ca, int rb, int cb, String code) {
        return changeRange(sh, ra, ca, rb, cb, (base, r, c) -> {
            if (base >= styles.size() || code == null || code.equals(styles.get(base).numFmtCode)) return base;
            Restyle e = new Restyle();
            e.fmt = code;
            return restyle(base, e);
        });
    }

    /** The font parts a tool can switch on a range: bold, italic, underline and strike-through. */
    public enum FontFlag { BOLD, ITALIC, UNDERLINE, STRIKE }

    /** Switches one font flag on or off for a range. Returns true when a cell changed. */
    public boolean setFontFlag(Sheet sh, int ra, int ca, int rb, int cb, FontFlag flag, boolean on) {
        return changeRange(sh, ra, ca, rb, cb, (base, r, c) -> {
            if (base >= styles.size()) return base;
            Style s = styles.get(base);
            boolean cur = flag == FontFlag.BOLD ? s.bold : flag == FontFlag.ITALIC ? s.italic
                    : flag == FontFlag.UNDERLINE ? s.underline : s.strike;
            if (cur == on) return base;
            Restyle e = new Restyle();
            int v = on ? 1 : 0;
            switch (flag) {
                case BOLD: e.bold = v; break;
                case ITALIC: e.italic = v; break;
                case UNDERLINE: e.underline = v; break;
                default: e.strike = v; break;
            }
            return restyle(base, e);
        });
    }

    /** Sets the font size in points for a range. Returns true when a cell changed. */
    public boolean setFontSize(Sheet sh, int ra, int ca, int rb, int cb, double size) {
        return changeRange(sh, ra, ca, rb, cb, (base, r, c) -> {
            if (base >= styles.size() || styles.get(base).fontSize == (float) size) return base;
            Restyle e = new Restyle();
            e.size = size;
            return restyle(base, e);
        });
    }

    /** Sets the font colour (ARGB) for a range. Returns true when a cell changed. */
    public boolean setFontColor(Sheet sh, int ra, int ca, int rb, int cb, int argb) {
        return changeRange(sh, ra, ca, rb, cb, (base, r, c) -> {
            if (base >= styles.size() || styles.get(base).fontColor == argb) return base;
            Restyle e = new Restyle();
            e.color = argb;
            return restyle(base, e);
        });
    }

    /** One more (more true) or one fewer decimal place on every cell of a range that can take it. */
    public boolean changeDecimals(Sheet sh, int ra, int ca, int rb, int cb, boolean more) {
        return changeRange(sh, ra, ca, rb, cb, (base, r, c) -> {
            if (base >= styles.size()) return base;
            String next = withDecimal(styles.get(base).numFmtCode, more);
            if (next == null) return base;
            Restyle e = new Restyle();
            e.fmt = next;
            return restyle(base, e);
        });
    }

    /** Wrap text on or off for a range. */
    public boolean setWrap(Sheet sh, int ra, int ca, int rb, int cb, boolean on) {
        return changeRange(sh, ra, ca, rb, cb, (base, r, c) -> {
            if (base >= styles.size() || styles.get(base).wrap == on) return base;
            Restyle e = new Restyle();
            e.wrap = on ? 1 : 0;
            return restyle(base, e);
        });
    }

    /**
     * Adds up the numbers in a rectangle of the sheet, corners in any order, and returns {sum, count}. Text, blank
     * and error cells are left out; a formula cell counts with the value it shows. Hidden rows count too, as in Excel.
     * Nothing is written to the sheet. Pure Java, so it can be checked on the host JVM.
     */
    public static double[] sumRange(Sheet sh, int r1, int c1, int r2, int c2) {
        double sum = 0;
        int count = 0;
        if (sh == null) return new double[]{0, 0};
        int ra = Math.min(r1, r2), rb = Math.max(r1, r2), ca = Math.min(c1, c2), cb = Math.max(c1, c2);
        for (Cell cell : sh.cells.values()) {
            if (cell.row < ra || cell.row > rb || cell.col < ca || cell.col > cb) continue;
            if (cell.type != T_NUM || Double.isNaN(cell.num) || Double.isInfinite(cell.num)) continue;
            sum += cell.num;
            count++;
        }
        return new double[]{sum, count};
    }

    /**
     * Sorts the rows of a rectangle by the column keyCol (inside the rectangle), ascending or descending. Blank key
     * cells always go last; numbers come before text and text before booleans (as in Excel). The sort is stable.
     * Returns true when the order changed. A block with formulas or error values is left as it is.
     */
    public boolean sortRows(Sheet sh, int ra, int ca, int rb, int cb, int keyCol, boolean ascending) {
        final int r1 = Math.min(ra, rb), r2 = Math.max(ra, rb), c1 = Math.min(ca, cb), c2 = Math.max(ca, cb);
        if (sh == null || r1 < 0 || c1 < 0 || keyCol < c1 || keyCol > c2) return false;
        if ((long) (r2 - r1 + 1) * (c2 - c1 + 1) > MAX_RANGE_CELLS) return false;
        final int rows = r2 - r1 + 1, cols = c2 - c1 + 1;
        final Cell[][] block = new Cell[rows][cols];
        for (int i = 0; i < rows; i++) {
            for (int j = 0; j < cols; j++) {
                Cell cell = sh.cell(r1 + i, c1 + j);
                if (cell != null && (cell.formula != null || cell.type == T_ERR)) return false;
                block[i][j] = cell;
            }
        }
        final int kc = keyCol - c1;
        Integer[] order = new Integer[rows];
        for (int i = 0; i < rows; i++) order[i] = i;
        Arrays.sort(order, (x, y) -> sortKeys(block[x][kc], block[y][kc], ascending));
        boolean same = true;
        for (int i = 0; i < rows; i++) if (order[i] != i) { same = false; break; }
        if (same) return false;
        for (int i = 0; i < rows; i++) {
            int src = order[i];
            for (int j = 0; j < cols; j++) {
                Cell from = block[src][j];
                int r = r1 + i, c = c1 + j;
                if (from == null) writeCell(sh, r, c, 0, T_EMPTY, 0, null);
                else writeCell(sh, r, c, from.styleIdx, from.type, from.num, from.text);
            }
        }
        return true;
    }

    /** Orders two sort keys: blanks last always, otherwise numbers, then text, then booleans. */
    private static int sortKeys(Cell a, Cell b, boolean ascending) {
        int ra = sortRank(a), rb = sortRank(b);
        if (ra == 3 || rb == 3) return Integer.compare(ra, rb);
        int cmp;
        if (ra != rb) cmp = Integer.compare(ra, rb);
        else if (ra == 1) cmp = String.CASE_INSENSITIVE_ORDER.compare(a.text == null ? "" : a.text, b.text == null ? "" : b.text);
        else cmp = Double.compare(a.num, b.num);
        return ascending ? cmp : -cmp;
    }

    private static int sortRank(Cell c) {
        if (c == null || c.type == T_EMPTY) return 3;
        if (c.type == T_NUM) return 0;
        if (c.type == T_STR) return 1;
        return 2; // T_BOOL
    }

    /** The merged area that holds the cell (r, c), as r1, c1, r2, c2, or null. */
    public static int[] mergeAt(Sheet sh, int r, int c) {
        if (sh == null) return null;
        for (int[] m : sh.merges) {
            if (r >= m[0] && r <= m[2] && c >= m[1] && c <= m[3]) return m;
        }
        return null;
    }

    /**
     * Merges a range into one cell. Refused when the range is one cell, overlaps another merge, or has a value in any
     * cell but the top left one. Returns true when the merge was made.
     */
    public boolean mergeRange(Sheet sh, int ra, int ca, int rb, int cb) {
        if (sh == null) return false;
        int r1 = Math.min(ra, rb), r2 = Math.max(ra, rb), c1 = Math.min(ca, cb), c2 = Math.max(ca, cb);
        if (r1 == r2 && c1 == c2) return false;
        if (r1 < 0 || c1 < 0 || (long) (r2 - r1 + 1) * (c2 - c1 + 1) > MAX_RANGE_CELLS) return false;
        for (int[] m : sh.merges) {
            if (m[0] <= r2 && m[2] >= r1 && m[1] <= c2 && m[3] >= c1) return false;
        }
        for (int r = r1; r <= r2; r++) {
            for (int c = c1; c <= c2; c++) {
                if (r == r1 && c == c1) continue;
                Cell cell = sh.cell(r, c);
                if (cell != null && (cell.type != T_EMPTY || cell.formula != null)) return false;
            }
        }
        String ref = colName(c1) + (r1 + 1) + ":" + colName(c2) + (r2 + 1);
        String xml = sh.xml;
        Matcher counted = Pattern.compile("<mergeCells count=\"(\\d+)\"\\s*>").matcher(xml);
        if (counted.find()) {
            int end = xml.indexOf("</mergeCells>", counted.end());
            if (end < 0) return false;
            int cnt = parseCount(counted.group(1), -1);
            if (cnt < 0) return false;
            sh.xml = xml.substring(0, counted.start()) + "<mergeCells count=\"" + (cnt + 1) + "\">"
                    + xml.substring(counted.end(), end) + "<mergeCell ref=\"" + ref + "\"/>" + xml.substring(end);
        } else {
            if (xml.contains("<mergeCells")) return false;
            String block = "<mergeCells count=\"1\"><mergeCell ref=\"" + ref + "\"/></mergeCells>";
            Matcher after = Pattern.compile("<(phoneticPr|conditionalFormatting|dataValidations|hyperlinks|printOptions|pageMargins"
                    + "|pageSetup|headerFooter|rowBreaks|colBreaks|customProperties|cellWatches|ignoredErrors|smartTags"
                    + "|drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)[\\s>/]")
                    .matcher(xml);
            int pos = after.find() ? after.start() : xml.lastIndexOf("</worksheet>");
            if (pos < 0) return false;
            sh.xml = xml.substring(0, pos) + block + xml.substring(pos);
        }
        sh.merges.add(new int[]{r1, c1, r2, c2});
        sh.dirty = true;
        return true;
    }

    /** Takes apart the merged area that holds the cell (r, c). Returns true when there was one. */
    public boolean unmergeAt(Sheet sh, int r, int c) {
        int[] found = mergeAt(sh, r, c);
        if (sh == null || found == null) return false;
        String ref = colName(found[1]) + (found[0] + 1) + ":" + colName(found[3]) + (found[2] + 1);
        String xml = sh.xml;
        Matcher counted = Pattern.compile("<mergeCells count=\"(\\d+)\"\\s*>").matcher(xml);
        if (!counted.find()) return false;
        int end = xml.indexOf("</mergeCells>", counted.end());
        if (end < 0) return false;
        String inner = xml.substring(counted.end(), end);
        Matcher one = Pattern.compile("<mergeCell ref=\"" + Pattern.quote(ref) + "\"\\s*/>").matcher(inner);
        if (!one.find()) return false;
        int count = parseCount(counted.group(1), -1);
        if (count < 0) return false;
        count = count - 1;
        String innerLeft = inner.substring(0, one.start()) + inner.substring(one.end());
        if (count <= 0) {
            sh.xml = xml.substring(0, counted.start()) + xml.substring(end + "</mergeCells>".length());
        } else {
            sh.xml = xml.substring(0, counted.start()) + "<mergeCells count=\"" + count + "\">" + innerLeft
                    + xml.substring(end);
        }
        sh.merges.remove(found);
        sh.dirty = true;
        return true;
    }

    /**
     * Moves the defined names that point at one sheet with a row or column change, both in the saved workbook part and in
     * the list this app reads. A name whose rectangle the change would delete is dropped, which is what Excel does rather
     * than leaving a name pointing at #REF!.
     */
    public void shiftNames(String sheetName, int mode, int r1, int r2, int c1, int c2) {
        if (sheetName == null) return;
        byte[] part = entries.get("xl/workbook.xml");
        if (part != null) {
            String xml = new String(part, StandardCharsets.UTF_8);
            Matcher m = NAME_ELEMENT.matcher(xml);
            StringBuilder out = new StringBuilder(xml.length());
            int at = 0;
            while (m.find()) {
                out.append(xml, at, m.start());
                String moved = FormulaShift.shift(m.group(2), mode, r1, r2, c1, c2, sheetName, false);
                out.append(m.group(1)).append(moved).append(m.group(3));
                at = m.end();
            }
            out.append(xml.substring(at));
            entries.put("xl/workbook.xml", out.toString().getBytes(StandardCharsets.UTF_8));
        }
        List<Name> kept = new ArrayList<>();
        for (Name n : names) {
            if (n.sheet == null || !n.sheet.equalsIgnoreCase(sheetName)) {
                kept.add(n);
                continue;
            }
            String rect = n.name; // placeholder, replaced below
            String moved = SheetMove.shiftRect(
                    Workbook.colName(n.c1) + (n.r1 + 1) + ":" + Workbook.colName(n.c2) + (n.r2 + 1),
                    mode, r1, r2, c1, c2);
            if (moved == null) continue;
            int[] a = SheetMove.parseRef(moved.split(":")[0]);
            int[] b = moved.contains(":") ? SheetMove.parseRef(moved.split(":")[1]) : a;
            if (a == null || b == null) {
                kept.add(n);
                continue;
            }
            kept.add(new Name(n.name, n.scope, n.sheet, Math.min(a[0], b[0]), Math.min(a[1], b[1]),
                    Math.max(a[0], b[0]), Math.max(a[1], b[1])));
        }
        names.clear();
        names.addAll(kept);
    }

    private static final Pattern NAME_ELEMENT =
            Pattern.compile("(<definedName\\b[^>]*>)([^<]*)(</definedName>)");

    /**
     * Moves the tables of one sheet with a row or column change: the rectangle each table covers lives in its own part,
     * reached through the sheet's relationship part, and its autoFilter rectangle lives there too.
     */
    public void shiftTableParts(String sheetPath, int mode, int r1, int r2, int c1, int c2) {
        if (sheetPath == null) return;
        byte[] sheet = entries.get(sheetPath);
        if (sheet == null) return;
        String xml = new String(sheet, StandardCharsets.UTF_8);
        Matcher ids = TABLE_PART_ID.matcher(xml);
        List<String> rids = new ArrayList<>();
        while (ids.find()) rids.add(ids.group(1));
        if (rids.isEmpty()) return;
        byte[] relsPart = entries.get(SheetPictures.relsPath(sheetPath));
        if (relsPart == null) return;
        String rels = new String(relsPart, StandardCharsets.UTF_8);
        for (String rid : rids) {
            Matcher rel = Pattern.compile("<Relationship\\b[^>]*Id=\"" + Pattern.quote(rid)
                    + "\"[^>]*Target=\"([^\"]*)\"").matcher(rels);
            String target = null;
            if (rel.find()) target = rel.group(1);
            else {
                Matcher back = Pattern.compile("<Relationship\\b[^>]*Target=\"([^\"]*)\"[^>]*Id=\""
                        + Pattern.quote(rid) + "\"").matcher(rels);
                if (back.find()) target = back.group(1);
            }
            if (target == null) continue;
            String path = target.startsWith("/") ? target.substring(1)
                    : "xl/" + target.replace("../", "");
            byte[] part = entries.get(path);
            if (part == null) continue;
            String t = new String(part, StandardCharsets.UTF_8);
            t = SheetMove.shiftRectAttr(t, "ref", mode, r1, r2, c1, c2);
            entries.put(path, t.getBytes(StandardCharsets.UTF_8));
        }
    }

    private static final Pattern TABLE_PART_ID =
            Pattern.compile("<tablePart\\b[^>]*r:id=\"([^\"]*)\"");

    /** Writes the workbook back to .xlsx bytes. Untouched parts are copied as they were. */
    public byte[] toBytes() throws IOException {
        Map<String, byte[]> out = new LinkedHashMap<>(entries);
        for (Sheet sh : sheets) {
            if (sh.dirty) out.put(sh.path, sh.xml.getBytes(StandardCharsets.UTF_8));
        }
        ByteArrayOutputStream bo = new ByteArrayOutputStream();
        try (ZipOutputStream zos = new ZipOutputStream(bo)) {
            for (Map.Entry<String, byte[]> e : out.entrySet()) {
                zos.putNextEntry(new ZipEntry(e.getKey()));
                zos.write(e.getValue());
                zos.closeEntry();
            }
        }
        return bo.toByteArray();
    }

    public boolean isDirty() {
        for (Sheet s : sheets) if (s.dirty) return true;
        return false;
    }

    /** True when the file has a part whose name starts with prefix, such as "xl/charts/". */
    boolean hasPart(String prefix) {
        for (String k : entries.keySet()) if (k.startsWith(prefix)) return true;
        return false;
    }

    static String escape(String s) {
        StringBuilder sb = new StringBuilder(s.length());
        for (int i = 0; i < s.length(); i++) {
            char ch = s.charAt(i);
            switch (ch) {
                case '&': sb.append("&amp;"); break;
                case '<': sb.append("&lt;"); break;
                case '>': sb.append("&gt;"); break;
                case '"': sb.append("&quot;"); break;
                default:
                    if (ch < 0x20 && ch != '\t' && ch != '\n' && ch != '\r') sb.append(' ');
                    else sb.append(ch);
            }
        }
        return sb.toString();
    }

    public static String colName(int c) {
        StringBuilder sb = new StringBuilder();
        int n = c + 1;
        while (n > 0) {
            int m = (n - 1) % 26;
            sb.insert(0, (char) ('A' + m));
            n = (n - m - 1) / 26;
        }
        return sb.toString();
    }

    static int colIndex(String letters) {
        int n = 0;
        // Capped so a long run of letters cannot overflow; anything this big is past the last column anyway.
        for (int i = 0; i < letters.length(); i++) n = Math.min(n * 26 + (letters.charAt(i) - 'A' + 1), 1 << 20);
        return n - 1;
    }

    /** "B3" to {row 2, col 1} (0-based), or null. Refs outside Excel's grid give null. */
    public static int[] refToRowCol(String ref) {
        Matcher m = Pattern.compile("\\$?([A-Za-z]+)\\$?(\\d+)").matcher(ref);
        if (!m.matches()) return null;
        int row;
        try {
            row = Integer.parseInt(m.group(2)) - 1;
        } catch (NumberFormatException e) {
            return null;
        }
        int col = colIndex(m.group(1).toUpperCase());
        if (row < 0 || row >= SheetMove.MAX_ROWS || col < 0 || col >= SheetMove.MAX_COLS) return null;
        return new int[]{row, col};
    }
}
