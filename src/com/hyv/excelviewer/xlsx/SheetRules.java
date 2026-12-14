package com.hyv.excelviewer.xlsx;

import java.util.ArrayList;
import java.util.List;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * Text to columns, data validation and sheet protection, written on the working copy only. Each change is written
 * into the sheet XML in the order the file format needs, and returns null on success or a short plain reason.
 * Host-tested by SheetRulesTest; run with test.sh.
 */
public final class SheetRules {
    /** The separators offered for text to columns, in the order of NAMES. */
    public static final int SEP_COMMA = 0, SEP_SEMI = 1, SEP_SPACE = 2, SEP_TAB = 3, SEP_OTHER = 4;
    public static final String[] NAMES = {"فاصلة ( , )", "فاصلة منقوطة ( ; )", "مسافة", "علامة تبويب", "حرف آخر"};
    public static final String[] SEPARATORS = {",", ";", " ", "\t", null};

    static final int MAX_SPLIT_COLUMNS = 64;
    static final int MAX_LIST_CHARS = 255;

    /** Elements that come after sheetProtection in the file. */
    private static final Pattern AFTER_PROTECT = Pattern.compile("<(protectedRanges|scenarios|autoFilter|sortState"
            + "|dataConsolidate|customSheetViews|mergeCells|phoneticPr|conditionalFormatting|dataValidations|hyperlinks"
            + "|printOptions|pageMargins|pageSetup|headerFooter|rowBreaks|colBreaks|customProperties|cellWatches"
            + "|ignoredErrors|smartTags|drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls"
            + "|webPublishItems|tableParts|extLst)[\\s>/]");

    /** Elements that come after dataValidations in the file. */
    private static final Pattern AFTER_VALIDATION = Pattern.compile("<(hyperlinks|printOptions|pageMargins|pageSetup"
            + "|headerFooter|rowBreaks|colBreaks|customProperties|cellWatches|ignoredErrors|smartTags|drawing"
            + "|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)[\\s>/]");

    private static final Pattern PROTECTION = Pattern.compile(
            "<sheetProtection\\b[^>]*?(?:/>|>\\s*</sheetProtection>)");
    private static final Pattern VALIDATION_BLOCK_EMPTY = Pattern.compile("<dataValidations\\b[^>]*?/>");
    private static final Pattern VALIDATION_BLOCK = Pattern.compile("<dataValidations\\b[^>]*>");

    private SheetRules() {}

    /** True when the sheet is protected in the file or on the copy, without looking at a password. */
    /** Shown when a change is asked for on a protected sheet. The sheet and its locked cells stay as they are. */
    public static final String LOCKED_SHEET = "هذه الصفحة محمية، ولا يمكن تغييرها هنا";

    static boolean locked(Workbook.Sheet sh) {
        return sh != null && sh.xml != null && isProtected(sh);
    }

    public static boolean isProtected(Workbook.Sheet sh) {
        Matcher m = PROTECTION.matcher(sh.xml);
        return m.find() && m.group().matches("(?s).*\\bsheet=\"(1|true)\".*");
    }

    /**
     * True when the protection in this sheet XML stops changes to column widths (rows false) or row heights (rows
     * true). The file format locks these by default, so a missing attribute locks; only "0" or "false" frees them.
     */
    public static boolean locksSize(String xml, boolean rows) {
        Matcher m = PROTECTION.matcher(xml == null ? "" : xml);
        if (!m.find() || !m.group().matches("(?s).*\\bsheet=\"(1|true)\".*")) return false;
        Matcher v = Pattern.compile("\\b" + (rows ? "formatRows" : "formatColumns") + "=\"([^\"]*)\"").matcher(m.group());
        if (!v.find()) return true;
        return !(v.group(1).equals("0") || v.group(1).equals("false"));
    }

    /** True when the sheet's protection stops column widths (rows false) or row heights (rows true) from changing. */
    public static boolean sizeLocked(Workbook.Sheet sh, boolean rows) {
        return sh != null && locksSize(sh.xml, rows);
    }

    /**
     * Protects the sheet (no password) or takes the protection off. A sheet protected with a password is left as it
     * is, as the member cannot prove the password here.
     */
    public static String protect(Workbook.Sheet sh, boolean on) {
        Matcher m = PROTECTION.matcher(sh.xml);
        boolean found = m.find();
        if (found && m.group().contains("password=")) return "الصفحة محمية بكلمة سر، ولا يمكن تغيير حمايتها هنا";
        if (found && !on && isProtected(sh)) return LOCKED_SHEET;
        if (found && !on && !isProtected(sh)) return null;
        if (on && found && isProtected(sh)) return null;
        if (found) {
            String body = on ? "<sheetProtection sheet=\"1\" objects=\"1\" scenarios=\"1\"/>" : "";
            sh.xml = sh.xml.substring(0, m.start()) + body + sh.xml.substring(m.end());
        } else if (on) {
            String element = "<sheetProtection sheet=\"1\" objects=\"1\" scenarios=\"1\"/>";
            int start = sheetDataEnd(sh.xml);
            if (start < 0) return "هذه الصفحة لا يمكن حمايتها هنا";
            Matcher after = AFTER_PROTECT.matcher(sh.xml);
            int pos = after.find(start) ? after.start() : sh.xml.lastIndexOf("</worksheet>");
            if (pos < 0) return "هذه الصفحة لا يمكن حمايتها هنا";
            sh.xml = sh.xml.substring(0, pos) + element + sh.xml.substring(pos);
        } else {
            return null;
        }
        sh.dirty = true;
        return null;
    }

    private static int sheetDataEnd(String xml) {
        int end = xml.indexOf("</sheetData>");
        if (end >= 0) return end + "</sheetData>".length();
        int empty = xml.indexOf("<sheetData/>");
        return empty >= 0 ? empty + "<sheetData/>".length() : -1;
    }

    /**
     * Adds a list rule: the cells can only hold one of the values, typed with commas between them. Returns null on
     * success or a reason.
     */
    public static String addList(Workbook.Sheet sh, int r1, int c1, int r2, int c2, String values) {
        if (locked(sh)) return LOCKED_SHEET;
        if (!rangeOk(r1, c1, r2, c2)) return "المنطقة غير صالحة";
        List<String> items = new ArrayList<>();
        for (String part : values.replace('،', ',').split(",")) {
            String t = part.trim();
            if (!t.isEmpty()) items.add(t);
        }
        if (items.isEmpty()) return "اكتب قيمة واحدة على الأقل، مفصولة بفاصلة";
        StringBuilder joined = new StringBuilder();
        for (int i = 0; i < items.size(); i++) {
            if (i > 0) joined.append(',');
            joined.append(items.get(i));
        }
        if (joined.length() > MAX_LIST_CHARS) return "القائمة طويلة جدا، اكتب قيما أقل";
        String formula = "\"" + joined.toString().replace("\"", "\"\"") + "\"";
        String attrs = "type=\"list\" allowBlank=\"1\" showErrorMessage=\"1\" errorTitle=\"خطأ\""
                + " error=\"اختر قيمة من القائمة\" sqref=\"" + ref(r1, c1, r2, c2) + "\"";
        return insertRule(sh, "<dataValidation " + attrs + "><formula1>" + xml(formula) + "</formula1></dataValidation>");
    }

    /** Adds a whole-number rule: the cells can only hold a whole number between the two limits. */
    public static String addWhole(Workbook.Sheet sh, int r1, int c1, int r2, int c2, String low, String high) {
        if (locked(sh)) return LOCKED_SHEET;
        if (!rangeOk(r1, c1, r2, c2)) return "المنطقة غير صالحة";
        long min, max;
        try {
            min = Long.parseLong(low.trim());
            max = Long.parseLong(high.trim());
        } catch (NumberFormatException e) {
            return "اكتب رقمين صحيحين، مثل 1 و 10";
        }
        if (min > max) return "الحد الأدنى أكبر من الحد الأعلى";
        String attrs = "type=\"whole\" operator=\"between\" allowBlank=\"1\" showErrorMessage=\"1\" errorTitle=\"خطأ\""
                + " error=\"اكتب رقما صحيحا ضمن الحدين\" sqref=\"" + ref(r1, c1, r2, c2) + "\"";
        return insertRule(sh, "<dataValidation " + attrs + "><formula1>" + min + "</formula1><formula2>" + max
                + "</formula2></dataValidation>");
    }

    private static String insertRule(Workbook.Sheet sh, String rule) {
        String xml = sh.xml;
        Matcher empty = VALIDATION_BLOCK_EMPTY.matcher(xml);
        if (empty.find()) {
            sh.xml = xml.substring(0, empty.start()) + "<dataValidations count=\"1\">" + rule + "</dataValidations>"
                    + xml.substring(empty.end());
        } else {
            Matcher block = VALIDATION_BLOCK.matcher(xml);
            if (block.find()) {
                int end = xml.indexOf("</dataValidations>", block.end());
                if (end < 0) return "هذه الصفحة لا يمكن تعديلها هنا";
                String inside = xml.substring(block.end(), end) + rule;
                int count = countRules(inside);
                String open = "<dataValidations count=\"" + count + "\">";
                sh.xml = xml.substring(0, block.start()) + open + inside + xml.substring(end);
            } else {
                int start = sheetDataEnd(xml);
                if (start < 0) return "هذه الصفحة لا يمكن تعديلها هنا";
                Matcher after = AFTER_VALIDATION.matcher(xml);
                int pos = after.find(start) ? after.start() : xml.lastIndexOf("</worksheet>");
                if (pos < 0) return "هذه الصفحة لا يمكن تعديلها هنا";
                sh.xml = xml.substring(0, pos) + "<dataValidations count=\"1\">" + rule + "</dataValidations>"
                        + xml.substring(pos);
            }
        }
        sh.dirty = true;
        return null;
    }

    private static int countRules(String inside) {
        Matcher m = Pattern.compile("<dataValidation\\s").matcher(inside);
        int n = 0;
        while (m.find()) n++;
        return n;
    }

    /**
     * Text to columns on one column of the marked range. Each cell with the separator is split: the first part stays
     * in the cell and the other parts go to the columns on its right. Refuses when those columns hold anything.
     */
    public static String splitText(Workbook wb, Workbook.Sheet sh, int r1, int r2, int c1, int c2, String sep) {
        if (locked(sh)) return LOCKED_SHEET;
        if (sep == null || sep.isEmpty()) return "اكتب الفاصل أولا";
        if (c1 != c2) return "اختر عموداً واحداً فقط للتقسيم";
        if (!rangeOk(r1, c1, r2, c2)) return "المنطقة غير صالحة";
        if (c1 + MAX_SPLIT_COLUMNS >= SheetMove.MAX_COLS) return "لا توجد أعمدة كافية على يمين المنطقة";

        List<Integer> rows = new ArrayList<>();
        List<String[]> pieces = new ArrayList<>();
        int widest = 1;
        for (int r = r1; r <= r2; r++) {
            Workbook.Cell cell = sh.cell(r, c1);
            if (cell == null || cell.type == Workbook.T_EMPTY) continue;
            if (cell.formula != null) return "بعض الخلايا فيها معادلات، ولا يُقسم هذا العمود";
            String[] parts = split(wb.editText(cell), sep);
            if (parts.length < 2) continue;
            rows.add(r);
            pieces.add(parts);
            widest = Math.max(widest, parts.length);
        }
        if (rows.isEmpty()) return "لم يجد التطبيق الفاصل في الخلايا المحددة";
        if (widest > MAX_SPLIT_COLUMNS) return "الأجزاء كثيرة جدا، اختر فاصلا آخر";

        int last = c1 + widest - 1;
        for (int r = r1; r <= r2; r++) {
            for (int c = c1 + 1; c <= last; c++) {
                Workbook.Cell cell = sh.cell(r, c);
                if (cell != null && (cell.type != Workbook.T_EMPTY || cell.formula != null)) {
                    return "الأعمدة على يمين الخلايا فيها بيانات، لن نكتب فوقها";
                }
            }
        }
        for (int[] m : sh.merges) {
            if (m[0] <= r2 && m[2] >= r1 && m[1] <= last && m[3] >= c1) {
                return "توجد خلايا مدموجة في المنطقة، لا يمكن التقسيم هنا";
            }
        }

        for (int i = 0; i < rows.size(); i++) {
            String[] parts = pieces.get(i);
            // The source cell is cleared first, so a number part is read as a number, not kept as the old text.
            wb.setValue(sh, rows.get(i), c1, "");
            for (int k = 0; k < parts.length; k++) {
                String why = wb.setValue(sh, rows.get(i), c1 + k, parts[k]);
                if (why != null) return "لم يكتمل التقسيم";
            }
        }
        return null;
    }

    static String[] split(String text, String sep) {
        if (text == null) return new String[]{""};
        if (sep.equals(" ")) {
            String t = text.trim();
            return t.isEmpty() ? new String[]{""} : t.split(" +");
        }
        return text.split(Pattern.quote(sep), -1);
    }

    private static boolean rangeOk(int r1, int c1, int r2, int c2) {
        return r1 >= 0 && c1 >= 0 && r2 >= r1 && c2 >= c1 && r2 < SheetMove.MAX_ROWS && c2 < SheetMove.MAX_COLS;
    }

    private static String ref(int r1, int c1, int r2, int c2) {
        String a = Workbook.colName(c1) + (r1 + 1);
        if (r1 == r2 && c1 == c2) return a;
        return a + ":" + Workbook.colName(c2) + (r2 + 1);
    }

    private static String xml(String s) {
        return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;");
    }
}
