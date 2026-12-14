package com.hyv.excelviewer.xlsx;

import java.math.BigDecimal;
import java.math.MathContext;
import java.math.RoundingMode;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.GregorianCalendar;
import java.util.List;
import java.util.Locale;
import java.util.TimeZone;
import java.util.function.ToDoubleFunction;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * Number, date and text formatting for Excel cells, and parsing of typed input.
 * Pure Java: no Android classes, so it can be unit-tested on a normal JVM.
 */
public final class CellFormat {
    private CellFormat() {}

    private static final String[] MON = {"Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"};
    private static final String[] MON_FULL = {"January", "February", "March", "April", "May", "June", "July",
            "August", "September", "October", "November", "December"};
    private static final String[] DAY = {"Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"};
    private static final String[] DAY_FULL = {"Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"};
    private static final long DAY_MS = 86400000L;

    private static final Pattern NUM_RE = Pattern.compile("[+-]?(\\d+\\.?\\d*|\\.\\d+)([eE][+-]?\\d+)?");
    private static final Pattern GROUPED_RE = Pattern.compile("[+-]?\\d{1,3}(,\\d{3})+(\\.\\d+)?");
    private static final Pattern COMMA_DEC_RE = Pattern.compile("[+-]?\\d+,\\d{1,2}");
    private static final Pattern ISO_DATE = Pattern.compile("(\\d{4})[-/.](\\d{1,2})[-/.](\\d{1,2})");
    private static final Pattern DMY_DATE = Pattern.compile("(\\d{1,2})[-/.](\\d{1,2})[-/.](\\d{4}|\\d{2})");
    // 7-Dec-26, 7 December 2026, 07/Dec/2026
    private static final Pattern DMY_TEXT_DATE = Pattern.compile("(\\d{1,2})(?:st|nd|rd|th)?[-/. ]+([A-Za-z]{3,9})\\.?[-/., ]+(\\d{4}|\\d{2})");
    // Dec 7, 2026 / December 7th 2026 / Dec-7-2026
    private static final Pattern MDY_TEXT_DATE = Pattern.compile("([A-Za-z]{3,9})\\.?[-/. ]+(\\d{1,2})(?:st|nd|rd|th)?[-/., ]+(\\d{4})");

    /** Format code for the built-in number formats (ids below 164). */
    public static String builtinCode(int id) {
        switch (id) {
            case 1: return "0";
            case 2: return "0.00";
            case 3: return "#,##0";
            case 4: return "#,##0.00";
            case 9: return "0%";
            case 10: return "0.00%";
            case 11: return "0.00E+00";
            case 12: return "# ?/?";
            case 13: return "# ??/??";
            case 14: return "dd/mm/yyyy";
            case 15: return "d-mmm-yy";
            case 16: return "d-mmm";
            case 17: return "mmm-yy";
            case 18: return "h:mm AM/PM";
            case 19: return "h:mm:ss AM/PM";
            case 20: return "h:mm";
            case 21: return "h:mm:ss";
            case 22: return "dd/mm/yyyy h:mm";
            case 37: return "#,##0 ;(#,##0)";
            case 38: return "#,##0 ;[Red](#,##0)";
            case 39: return "#,##0.00;(#,##0.00)";
            case 40: return "#,##0.00;[Red](#,##0.00)";
            case 45: return "mm:ss";
            case 46: return "[h]:mm:ss";
            case 47: return "mmss.0";
            case 48: return "##0.0E+0";
            case 49: return "@";
            default: return "General";
        }
    }

    /** True when the format code shows a date or time (year, month, day, hour, second tokens). */
    public static boolean isDateCode(String code) {
        if (code == null) return false;
        boolean quoted = false;
        for (int i = 0; i < code.length(); i++) {
            char c = code.charAt(i);
            if (quoted) {
                if (c == '"') quoted = false;
                continue;
            }
            if (c == '"') { quoted = true; continue; }
            if (c == '\\') { i++; continue; }
            if (c == '[') {
                int end = code.indexOf(']', i);
                if (end > i) {
                    String inner = code.substring(i + 1, end).toLowerCase(Locale.ROOT);
                    if (inner.matches("[hms]+")) return true;
                    i = end;
                    continue;
                }
            }
            char l = Character.toLowerCase(c);
            if (l == 'y' || l == 'd' || l == 'h' || l == 's' || l == 'm') return true;
        }
        return false;
    }

    /**
     * General format: whole numbers as they are, others with up to 15 significant digits. Fifteen is what a
     * spreadsheet shows: a double carries about 17, and printing them all read as a longer number than Excel's.
     */
    public static String general(double v) {
        if (Double.isNaN(v) || Double.isInfinite(v)) return "#NUM!";
        if (v == Math.rint(v) && Math.abs(v) < 1e15) return Long.toString((long) v);
        BigDecimal bd = new BigDecimal(Double.toString(v)).round(new MathContext(15, RoundingMode.HALF_UP)).stripTrailingZeros();
        double a = Math.abs(v);
        if (a >= 1e11 || a < 1e-6) return bd.toString();
        return bd.toPlainString();
    }

    /** Full-precision plain text of a number, used in the value bar for editing. */
    public static String plainNumber(double v) {
        return new BigDecimal(Double.toString(v)).stripTrailingZeros().toPlainString();
    }

    /** Display text of a number under a format code. */
    public static String formatNumber(double v, String code, boolean date1904) {
        if (code == null) return general(v);
        String c = code.trim();
        if (c.isEmpty() || c.equalsIgnoreCase("General") || c.equals("@")) return general(v);
        if (isDateCode(c)) {
            if (v < 0 || Double.isNaN(v)) return general(v);
            return formatDate(v, splitSections(c).get(0), date1904);
        }
        return formatNumberPattern(v, c);
    }

    static long utc(int y, int m0, int d) {
        GregorianCalendar c = new GregorianCalendar(TimeZone.getTimeZone("UTC"), Locale.ENGLISH);
        c.clear();
        c.set(y, m0, d, 0, 0, 0);
        return c.getTimeInMillis();
    }

    static String formatDate(double serial, String code, boolean d1904) {
        double days = Math.floor(serial);
        long ms = Math.round((serial - days) * DAY_MS);
        if (ms >= DAY_MS) { days += 1; ms -= DAY_MS; }
        long base;
        if (d1904) base = utc(1904, 0, 1);
        else if (days >= 61) base = utc(1899, 11, 30);
        else base = utc(1899, 11, 31);
        GregorianCalendar cal = new GregorianCalendar(TimeZone.getTimeZone("UTC"), Locale.ENGLISH);
        cal.setTimeInMillis(base + (long) days * DAY_MS + ms);
        int y = cal.get(GregorianCalendar.YEAR);
        int mo = cal.get(GregorianCalendar.MONTH);
        int d = cal.get(GregorianCalendar.DAY_OF_MONTH);
        int wd = cal.get(GregorianCalendar.DAY_OF_WEEK) - 1;
        if (!d1904 && days >= 1 && days <= 60) {
            // Excel counts a day 29 Feb 1900 (serial 60) that did not exist, so before 1 March 1900 its
            // weekdays are one day behind the real calendar, and serial 60 shows that fake day.
            wd = (int) (((long) days - 1) % 7 + 7) % 7;
            if (days == 60) { y = 1900; mo = 1; d = 29; }
        }
        int h = cal.get(GregorianCalendar.HOUR_OF_DAY);
        int mi = cal.get(GregorianCalendar.MINUTE);
        int se = cal.get(GregorianCalendar.SECOND);

        // Whole seconds since the start of the serial, for elapsed codes like [h]:mm.
        long totalSec = Math.round(serial * 86400.0);

        // Tokenize the date pattern.
        List<Object> toks = new ArrayList<>();
        boolean ampm = false;
        for (int i = 0; i < code.length(); ) {
            char ch = code.charAt(i);
            if (ch == '"') {
                int e = code.indexOf('"', i + 1);
                if (e < 0) e = code.length();
                toks.add(code.substring(i + 1, e));
                i = e + 1;
                continue;
            }
            if (ch == '\\') {
                if (i + 1 < code.length()) toks.add(String.valueOf(code.charAt(i + 1)));
                i += 2;
                continue;
            }
            if (ch == '_') { toks.add(" "); i += 2; continue; }
            if (ch == '*') { i += 2; continue; }
            if (ch == '[') {
                int e = code.indexOf(']', i);
                if (e < 0) e = code.length() - 1;
                String raw = code.substring(i + 1, e);
                String inner = raw.toLowerCase(Locale.ROOT);
                if (inner.matches("[hms]+")) {
                    // [h], [m], [s] are elapsed totals (H, N, S); plain h, m, s are clock parts.
                    char kind = inner.charAt(0);
                    toks.add(new int[]{kind == 'h' ? 'H' : kind == 'm' ? 'N' : 'S', inner.length()});
                }
                else if (raw.startsWith("$")) {
                    // [$symbol-locale] keeps its currency symbol in date output too.
                    int dash = raw.indexOf('-');
                    toks.add(dash < 0 ? raw.substring(1) : raw.substring(1, dash));
                }
                i = e + 1;
                continue;
            }
            char l = Character.toLowerCase(ch);
            if (l == 'y' || l == 'm' || l == 'd' || l == 'h' || l == 's') {
                int n = 0;
                while (i < code.length() && Character.toLowerCase(code.charAt(i)) == l) { n++; i++; }
                toks.add(new int[]{l, n});
                continue;
            }
            if ((ch == 'A' || ch == 'a') && code.regionMatches(true, i, "AM/PM", 0, 5)) {
                toks.add(new int[]{'a', 5});
                ampm = true;
                i += 5;
                continue;
            }
            if ((ch == 'A' || ch == 'a') && code.regionMatches(true, i, "A/P", 0, 3)) {
                toks.add(new int[]{'a', 3});
                ampm = true;
                i += 3;
                continue;
            }
            if (ch == '.' && !toks.isEmpty() && toks.get(toks.size() - 1) instanceof int[]
                    && ((int[]) toks.get(toks.size() - 1))[0] == 's' && i + 1 < code.length() && code.charAt(i + 1) == '0') {
                i++;
                while (i < code.length() && code.charAt(i) == '0') i++;
                continue;
            }
            toks.add(String.valueOf(ch));
            i++;
        }
        // An m is minutes when it follows an h or comes before an s; otherwise it is a month.
        List<Object> fin = new ArrayList<>(toks);
        for (int k = 0; k < fin.size(); k++) {
            if (!(fin.get(k) instanceof int[]) || ((int[]) fin.get(k))[0] != 'm') continue;
            int[] prev = null, next = null;
            for (int p = k - 1; p >= 0; p--) if (fin.get(p) instanceof int[]) { prev = (int[]) fin.get(p); break; }
            for (int p = k + 1; p < fin.size(); p++) if (fin.get(p) instanceof int[]) { next = (int[]) fin.get(p); break; }
            boolean minute = (prev != null && (prev[0] == 'h' || prev[0] == 'H'))
                    || (next != null && (next[0] == 's' || next[0] == 'S'));
            if (minute) fin.set(k, new int[]{'M', ((int[]) fin.get(k))[1]});
        }
        StringBuilder sb = new StringBuilder();
        for (Object o : fin) {
            if (o instanceof String) { sb.append((String) o); continue; }
            int[] t = (int[]) o;
            int n = t[1];
            switch (t[0]) {
                case 'y':
                    if (n <= 2) sb.append(pad(y % 100, 2)); else sb.append(pad(y, 4));
                    break;
                case 'm':
                    if (n == 1) sb.append(mo + 1);
                    else if (n == 2) sb.append(pad(mo + 1, 2));
                    else if (n == 3) sb.append(MON[mo]);
                    else if (n == 4) sb.append(MON_FULL[mo]);
                    else sb.append(MON_FULL[mo].charAt(0));
                    break;
                case 'M':
                    if (n == 1) sb.append(mi); else sb.append(pad(mi, 2));
                    break;
                case 'd':
                    if (n == 1) sb.append(d);
                    else if (n == 2) sb.append(pad(d, 2));
                    else if (n == 3) sb.append(DAY[wd]);
                    else sb.append(DAY_FULL[wd]);
                    break;
                case 'h': {
                    int hh = h;
                    if (ampm) { hh = h % 12; if (hh == 0) hh = 12; }
                    if (n == 1) sb.append(hh); else sb.append(pad(hh, 2));
                    break;
                }
                case 's':
                    if (n == 1) sb.append(se); else sb.append(pad(se, 2));
                    break;
                case 'H':
                    sb.append(pad((int) (totalSec / 3600), n));
                    break;
                case 'N':
                    sb.append(pad((int) (totalSec / 60), n));
                    break;
                case 'S':
                    sb.append(pad((int) totalSec, n));
                    break;
                case 'a':
                    if (n == 5) sb.append(h < 12 ? "AM" : "PM"); else sb.append(h < 12 ? "A" : "P");
                    break;
                default:
                    break;
            }
        }
        return sb.toString();
    }

    private static String pad(int v, int width) {
        String s = Integer.toString(v);
        while (s.length() < width) s = "0" + s;
        return s;
    }

    static List<String> splitSections(String code) {
        List<String> out = new ArrayList<>();
        boolean q = false;
        int start = 0;
        for (int i = 0; i < code.length(); i++) {
            char c = code.charAt(i);
            if (c == '"') q = !q;
            else if (c == '\\') i++;
            else if (c == ';' && !q) { out.add(code.substring(start, i)); start = i + 1; }
        }
        out.add(code.substring(start));
        return out;
    }

    static String formatNumberPattern(double v, String code) {
        List<String> secs = splitSections(code);
        String sec;
        boolean addMinus = false;
        if (v < 0 && secs.size() >= 2) { sec = secs.get(1); v = -v; }
        else if (v == 0 && secs.size() >= 3) { sec = secs.get(2); }
        else { sec = secs.get(0); if (v < 0) { addMinus = true; v = -v; } }

        boolean percent = false;
        List<Object> parts = new ArrayList<>();
        for (int i = 0; i < sec.length(); ) {
            char ch = sec.charAt(i);
            if (ch == '"') {
                int e = sec.indexOf('"', i + 1);
                if (e < 0) e = sec.length();
                parts.add(sec.substring(i + 1, e));
                i = e + 1;
            } else if (ch == '\\') {
                if (i + 1 < sec.length()) parts.add(String.valueOf(sec.charAt(i + 1)));
                i += 2;
            } else if (ch == '_') {
                parts.add(" ");
                i += 2;
            } else if (ch == '*') {
                i += 2;
            } else if (ch == '[') {
                // [$symbol-locale] shows the currency symbol; other brackets (colours, conditions) show nothing.
                int e = sec.indexOf(']', i);
                String inner = e < 0 ? sec.substring(i + 1) : sec.substring(i + 1, e);
                if (inner.startsWith("$")) {
                    int dash = inner.indexOf('-');
                    parts.add(dash < 0 ? inner.substring(1) : inner.substring(1, dash));
                }
                i = e < 0 ? sec.length() : e + 1;
            } else if (ch == '%') {
                percent = true;
                parts.add("%");
                i++;
            } else if (ch == '0' || ch == '#' || ch == '?' || ch == '.' || ch == ',') {
                parts.add(ch);
                i++;
            } else if (ch == '@') {
                i++;
            } else {
                parts.add(String.valueOf(ch));
                i++;
            }
        }
        String expText = null;
        for (int k = 0; k + 2 < parts.size() && expText == null; k++) {
            Object ep = parts.get(k), sg = parts.get(k + 1);
            if (!("E".equals(ep) || "e".equals(ep)) || !("+".equals(sg) || "-".equals(sg))) continue;
            int n = 0;
            while (k + 2 + n < parts.size() && parts.get(k + 2 + n) instanceof Character && (Character) parts.get(k + 2 + n) == '0') n++;
            if (n == 0) continue;
            // Scientific: the mantissa shows its integer digits, the exponent is stored as E+nn or E-nn.
            int intPl = 0, dec = 0;
            boolean dot = false;
            for (int j = 0; j < k; j++) {
                if (!(parts.get(j) instanceof Character)) continue;
                char p = (Character) parts.get(j);
                if (p == '.') dot = true;
                else if (p == '0' || p == '#' || p == '?') { if (dot) dec++; else intPl++; }
            }
            intPl = Math.max(1, intPl);
            int exp = sciExponent(v, intPl);
            BigDecimal limit = BigDecimal.TEN.pow(intPl);
            if (scaled(v, exp).setScale(dec, RoundingMode.HALF_UP).abs().compareTo(limit) >= 0) exp += intPl;
            v = scaled(v, exp).doubleValue();
            String sign = exp < 0 ? "-" : ("+".equals(sg) ? "+" : "");
            expText = String.valueOf(ep) + sign + pad(Math.abs(exp), n);
            for (int j = 0; j < 2 + n; j++) parts.remove(k);
            parts.add(k, expText);
        }
        int first = -1, last = -1;
        for (int k = 0; k < parts.size(); k++) {
            if (parts.get(k) instanceof Character) { if (first < 0) first = k; last = k; }
        }
        StringBuilder literal = new StringBuilder();
        if (first < 0) {
            for (Object o : parts) literal.append(o);
            return (addMinus ? "-" : "") + literal;
        }
        if (percent) v = v * 100.0;
        int intZeros = 0, decimals = 0;
        boolean seenDot = false, group = false;
        for (int k = first; k <= last; k++) {
            Object o = parts.get(k);
            if (!(o instanceof Character)) continue;
            char p = (Character) o;
            if (p == '.') seenDot = true;
            else if (p == ',') { if (!seenDot) group = true; }
            else if (p == '0' || p == '#' || p == '?') {
                if (seenDot) decimals++;
                else if (p == '0') intZeros++;
            }
        }
        BigDecimal bd = new BigDecimal(Double.toString(v)).setScale(decimals, RoundingMode.HALF_UP);
        String plain = bd.toPlainString();
        int dot = plain.indexOf('.');
        String ip = dot < 0 ? plain : plain.substring(0, dot);
        String fp = dot < 0 ? "" : plain.substring(dot + 1);
        while (ip.length() > 1 && ip.startsWith("0")) ip = ip.substring(1);
        if (ip.equals("0") && intZeros == 0) ip = "";
        while (ip.length() < intZeros) ip = "0" + ip;
        if (group && ip.length() > 3) {
            StringBuilder g = new StringBuilder();
            int cnt = 0;
            for (int k = ip.length() - 1; k >= 0; k--) {
                g.insert(0, ip.charAt(k));
                if (++cnt % 3 == 0 && k > 0) g.insert(0, ',');
            }
            ip = g.toString();
        }
        String number = ip + (decimals > 0 ? "." + fp : "");
        StringBuilder out = new StringBuilder();
        if (addMinus) out.append('-');
        for (int k = 0; k < first; k++) out.append(parts.get(k));
        out.append(number);
        for (int k = last + 1; k < parts.size(); k++) out.append(parts.get(k));
        return out.toString();
    }

    /** Power of ten of the leading digits of v, in steps of step (1 for 0.00E+00, 3 for ##0.0E+0). */
    static int sciExponent(double v, int step) {
        if (v == 0) return 0;
        BigDecimal bd = new BigDecimal(Double.toString(v));
        int e = bd.precision() - bd.scale() - 1;
        return Math.floorDiv(e, step) * step;
    }

    /** v divided by 10^exp, exact for the decimal text of v. */
    static BigDecimal scaled(double v, int exp) {
        return new BigDecimal(Double.toString(v)).movePointLeft(exp);
    }

    /**
     * The screen edge a cell's content sits on: 0 left, 1 centre, 2 right.
     * "left" and "right" are physical edges, whatever the sheet direction. "start" and "end" follow
     * the reading direction. General alignment puts numbers at the end of the line and text at the start;
     * the start is the right edge for Arabic text and on right-to-left sheets.
     */
    public static int alignSide(String halign, boolean rtlSheet, boolean numeric, boolean rtlText) {
        switch (halign) {
            case "left": return 0;
            case "right": return 2;
            case "center":
            case "centerContinuous": return 1;
            case "start": return rtlSheet || rtlText ? 2 : 0;
            case "end": return rtlSheet || rtlText ? 0 : 2;
            default:
                if (numeric) return rtlSheet ? 0 : 2;
                return rtlSheet || rtlText ? 2 : 0;
        }
    }

    /**
     * Side of a cell's text as Excel draws it: the general alignment centres a boolean, while a number
     * sits at the right and text at the start. Other alignments are the same as alignSide.
     */
    public static int alignSideFor(String halign, boolean rtlSheet, int cellType, boolean rtlText) {
        if (cellType == Workbook.T_BOOL && (halign == null || "general".equals(halign))) return 1;
        return alignSide(halign, rtlSheet, cellType == Workbook.T_NUM || cellType == Workbook.T_BOOL, rtlText);
    }

    /**
     * Text for a "fill" cell: the content repeated as many times as fits in avail (at least once).
     * width measures a piece of text in the cell's font.
     */
    public static String fillText(String s, ToDoubleFunction<String> width, double avail) {
        if (s == null || s.isEmpty()) return s;
        double w = width.applyAsDouble(s);
        if (w <= 0) return s;
        int n = (int) Math.max(1, Math.min(1000, Math.floor(avail / w)));
        StringBuilder sb = new StringBuilder(s.length() * n);
        for (int i = 0; i < n; i++) sb.append(s);
        return sb.toString();
    }

    /**
     * Text for a number cell, as Excel shows it: the number as is when it fits in avail, otherwise number
     * signs (#) filling the cell width, never a clipped part of the number.
     * width measures a piece of text in the cell's font.
     */
    public static String fitOrHashes(String s, ToDoubleFunction<String> width, double avail) {
        if (s == null || s.isEmpty()) return s;
        if (width.applyAsDouble(s) <= avail) return s;
        double h = width.applyAsDouble("#");
        int n = h <= 0 ? 1 : (int) Math.max(1, Math.min(1000, Math.floor(avail / h)));
        StringBuilder sb = new StringBuilder(n);
        for (int i = 0; i < n; i++) sb.append('#');
        return sb.toString();
    }

    /**
     * Key of a cell's laid-out text in the grid's cache. It holds the cell position, the width, the wrap
     * setting and the whole text, so two different texts never share a cached drawing.
     */
    public static String layoutKey(int row, int col, String text, int width, boolean wrap) {
        return row + ":" + col + ":" + width + ":" + (wrap ? 1 : 0) + ":" + text;
    }

    /**
     * Pieces spread across a "distributed" cell: the words when there are several, otherwise the single
     * characters. A single word with Arabic letters stays whole so its letters keep their joined shapes.
     */
    public static List<String> distributedUnits(String s) {
        List<String> out = new ArrayList<>();
        if (s == null) return out;
        String t = s.trim();
        if (t.isEmpty()) return out;
        String[] words = t.split("\\s+");
        if (words.length > 1) {
            out.addAll(Arrays.asList(words));
            return out;
        }
        if (hasArabicLetter(t)) {
            out.add(t);
            return out;
        }
        for (int i = 0; i < t.length(); ) {
            int cp = t.codePointAt(i);
            int type = Character.getType(cp);
            boolean mark = type == Character.NON_SPACING_MARK || type == Character.ENCLOSING_MARK
                    || type == Character.COMBINING_SPACING_MARK;
            // An accent or other combining mark stays with the letter before it, so it is not spread apart.
            if (mark && !out.isEmpty()) {
                int last = out.size() - 1;
                out.set(last, out.get(last) + new String(Character.toChars(cp)));
            } else {
                out.add(new String(Character.toChars(cp)));
            }
            i += Character.charCount(cp);
        }
        return out;
    }

    /**
     * Left edge of each piece when the pieces are spread over avail: the first starts at 0 and the last ends
     * at avail, with equal gaps between. A single piece is centred.
     */
    public static double[] distributedStarts(double[] widths, double avail) {
        int n = widths.length;
        double[] out = new double[n];
        if (n == 0) return out;
        double total = 0;
        for (double w : widths) total += w;
        if (n == 1) {
            out[0] = Math.max(0, (avail - total) / 2);
            return out;
        }
        double gap = avail > total ? (avail - total) / (n - 1) : 0;
        double x = 0;
        for (int i = 0; i < n; i++) {
            out[i] = x;
            x += widths[i] + gap;
        }
        return out;
    }

    /**
     * Left edge of each word on one justified line: the words are spread so that the line fills avail.
     * A line with a single word keeps it at the start edge.
     */
    public static double[] justifyStarts(double[] widths, double avail) {
        if (widths.length <= 1) return new double[widths.length];
        return distributedStarts(widths, avail);
    }

    /** One piece of a wrapped line to draw: its text and its offset from the start edge, in the same units as avail. */
    public static final class Piece {
        public final String text;
        public final double start;

        public Piece(String text, double start) {
            this.text = text;
            this.start = start;
        }

        @Override
        public String toString() {
            return text + "@" + start;
        }
    }

    /**
     * Pieces to draw for one wrapped line in a justified or distributed cell.
     * Justify: each line but the last spreads its words over avail; the last line, a line that ends a
     * paragraph and a line with one word stay as one piece at the start edge.
     * Distributed: every line spreads its words (or, for a single word, its characters) over avail,
     * as Excel does for distributed wrapped text.
     * A piece wider than avail is never dropped; it keeps its width and the caller clips it to the cell.
     * measure gives the width of a piece of text in the cell's font.
     */
    public static List<Piece> wrappedLinePieces(String line, boolean lastLine, boolean paraEnd, boolean distributed,
                                                double avail, ToDoubleFunction<String> measure) {
        List<Piece> out = new ArrayList<>();
        String plain = line == null ? "" : line.replaceAll("\\s+$", "");
        List<String> words = lineWords(plain);
        if (words.isEmpty()) return out;
        List<String> units;
        if (distributed) {
            units = distributedUnits(plain);
        } else if (lastLine || paraEnd || words.size() == 1) {
            out.add(new Piece(plain, 0));
            return out;
        } else {
            units = words;
        }
        double[] w = new double[units.size()];
        for (int i = 0; i < w.length; i++) w[i] = measure.applyAsDouble(units.get(i));
        double[] starts = distributedStarts(w, avail);
        for (int i = 0; i < w.length; i++) out.add(new Piece(units.get(i), starts[i]));
        return out;
    }

    /** The words of one line of text, without the spaces between them. Empty for a blank line. */
    public static List<String> lineWords(String line) {
        List<String> out = new ArrayList<>();
        if (line == null) return out;
        String t = line.trim();
        if (t.isEmpty()) return out;
        out.addAll(Arrays.asList(t.split("\\s+")));
        return out;
    }

    /** True when the text has an Arabic-script letter (U+0600 to U+06FF, U+0750 to U+077F, U+FB50 to U+FDFF, U+FE70 to U+FEFF). */
    static boolean hasArabicLetter(String s) {
        for (int i = 0; i < s.length(); i++) {
            char c = s.charAt(i);
            if ((c >= 0x0600 && c <= 0x06FF) || (c >= 0x0750 && c <= 0x077F)
                    || (c >= 0xFB50 && c <= 0xFDFF) || (c >= 0xFE70 && c <= 0xFEFF)) return true;
        }
        return false;
    }

    /**
     * Shows Arabic-Indic (U+0660 to U+0669) and Persian (U+06F0 to U+06F9) digits as the normal 0 to 9.
     * Display only: the stored text is not changed, and other characters stay as they are.
     */
    public static String westernDigits(String s) {
        if (s == null) return null;
        char[] out = s.toCharArray();
        for (int i = 0; i < out.length; i++) {
            char c = out[i];
            if (c >= '٠' && c <= '٩') out[i] = (char) ('0' + (c - '٠'));
            else if (c >= '۰' && c <= '۹') out[i] = (char) ('0' + (c - '۰'));
        }
        return new String(out);
    }

    /** The number shown in a row header, with normal digits 0 to 9. */
    public static String headerNumber(int n) {
        return westernDigits(Integer.toString(n));
    }

    /** Replaces Arabic-Indic and Persian digits and the Arabic separators (٫ decimal, ٬ and ، comma) by ASCII ones. */
    public static String normalizeDigits(String s) {
        StringBuilder sb = new StringBuilder(s.length());
        for (int i = 0; i < s.length(); i++) {
            char c = s.charAt(i);
            if (c >= '٠' && c <= '٩') sb.append((char) ('0' + (c - '٠')));
            else if (c >= '۰' && c <= '۹') sb.append((char) ('0' + (c - '۰')));
            else if (c == '٫') sb.append('.');
            else if (c == '٬' || c == '،') sb.append(',');
            else if (c == '٪') sb.append('%');
            else if (c == ' ') sb.append(' ');
            else if (c == '‎' || c == '‏' || c == '؜') continue;
            else sb.append(c);
        }
        return sb.toString();
    }

    /** Currency signs and codes that may sit before or after a typed number. Longer ones first. */
    private static final String[] CURRENCY_MARKS = {
            "ر.س.", "ر.س", "د.إ", "د.م.", "د.ج", "د.ت", "د.ك", "د.ب", "ر.ق", "ر.ع.", "ر.ي", "ل.ل.", "ل.ل", "ج.م",
            "درهم", "دينار", "دولار", "ريال", "جنيه", "يورو",
            "USD", "EUR", "GBP", "SAR", "AED", "MAD", "DZD", "TND", "EGP", "LBP", "QAR", "KWD", "JOD", "OMR", "BHR", "YER", "IQD",
            "€", "$", "£", "¥", "₹", "₩", "₺", "₽", "CHF"};
    private static final Pattern CURRENCY_LEAD = Pattern.compile("^([+-]?)\\s*(?:" + currencyAlternation() + ")\\s*", Pattern.CASE_INSENSITIVE);
    private static final Pattern CURRENCY_TRAIL = Pattern.compile("\\s*(?:" + currencyAlternation() + ")$", Pattern.CASE_INSENSITIVE);

    private static String currencyAlternation() {
        StringBuilder sb = new StringBuilder();
        for (String m : CURRENCY_MARKS) {
            if (sb.length() > 0) sb.append('|');
            sb.append(Pattern.quote(m));
        }
        return sb.toString();
    }

    /** The text without one currency sign or code before or after the number, and a flag telling whether one was there. */
    private static String stripCurrency(String t) {
        String u = CURRENCY_LEAD.matcher(t).replaceFirst("$1");
        if (u.equals(t)) u = CURRENCY_TRAIL.matcher(t).replaceFirst("");
        return u.trim();
    }

    /** True when the typed text has a currency sign or code next to the number, such as "€12.50" or "12 ر.س.". */
    public static boolean hasCurrencyMark(String s) {
        if (s == null) return false;
        String t = normalizeDigits(s).trim();
        return !stripCurrency(t).equals(t);
    }

    /** Parses typed text as a number, or returns null if it is not one. A currency sign next to the number is allowed. */
    public static Double parseNumber(String s) {
        if (s == null) return null;
        String t = stripCurrency(normalizeDigits(s).trim());
        if (t.isEmpty()) return null;
        boolean pct = t.endsWith("%");
        if (pct) t = t.substring(0, t.length() - 1).trim();
        if (GROUPED_RE.matcher(t).matches()) t = t.replace(",", "");
        else if (COMMA_DEC_RE.matcher(t).matches()) t = t.replace(',', '.');
        if (!NUM_RE.matcher(t).matches()) return null;
        try {
            double d = Double.parseDouble(t);
            // Out-of-range input such as 1e400 is not a number the sheet can store; it stays text.
            if (Double.isNaN(d) || Double.isInfinite(d)) return null;
            return pct ? d / 100.0 : d;
        } catch (NumberFormatException e) {
            return null;
        }
    }

    /** Parses typed dates in the 1900 date system. See parseDate(String, boolean). */
    public static Double parseDate(String s) {
        return parseDate(s, false);
    }

    /**
     * Parses typed dates into an Excel date serial of the given date system, or null.
     * Accepts numeric forms (2026-12-07, 07/12/2026, 7-12-26) and month-name forms
     * (7-Dec-26, Dec 7, 2026, 7 December 2026).
     */
    public static Double parseDate(String s, boolean date1904) {
        if (s == null) return null;
        String t = normalizeDigits(s).trim();
        int y, mo, d;
        Matcher m = ISO_DATE.matcher(t);
        if (m.matches()) {
            y = Integer.parseInt(m.group(1));
            mo = Integer.parseInt(m.group(2));
            d = Integer.parseInt(m.group(3));
        } else {
            m = DMY_DATE.matcher(t);
            if (m.matches()) {
                d = Integer.parseInt(m.group(1));
                mo = Integer.parseInt(m.group(2));
                y = Integer.parseInt(m.group(3));
                if (m.group(3).length() == 2) y += 2000;
            } else if ((m = DMY_TEXT_DATE.matcher(t)).matches()) {
                d = Integer.parseInt(m.group(1));
                mo = monthNumber(m.group(2));
                y = Integer.parseInt(m.group(3));
                if (m.group(3).length() == 2) y += 2000;
            } else if ((m = MDY_TEXT_DATE.matcher(t)).matches()) {
                mo = monthNumber(m.group(1));
                d = Integer.parseInt(m.group(2));
                y = Integer.parseInt(m.group(3));
            } else {
                return null;
            }
        }
        if (mo < 1 || mo > 12 || d < 1 || d > 31 || y < 1900 || y > 9999) return null;
        GregorianCalendar cal = new GregorianCalendar(TimeZone.getTimeZone("UTC"), Locale.ENGLISH);
        cal.setLenient(false);
        cal.clear();
        cal.set(y, mo - 1, d, 0, 0, 0);
        long ms;
        try {
            ms = cal.getTimeInMillis();
        } catch (IllegalArgumentException e) {
            return null;
        }
        if (date1904) return (double) ((ms - utc(1904, 0, 1)) / DAY_MS);
        long base = ms < utc(1900, 2, 1) ? utc(1899, 11, 31) : utc(1899, 11, 30);
        return (double) ((ms - base) / DAY_MS);
    }

    /** Month number 1-12 from an English month name or its 3-letter form, or -1. */
    static int monthNumber(String word) {
        String w = word.toLowerCase(Locale.ROOT);
        for (int i = 0; i < 12; i++) {
            if (w.equals(MON[i].toLowerCase(Locale.ROOT)) || w.equals(MON_FULL[i].toLowerCase(Locale.ROOT))) return i + 1;
        }
        if (w.equals("sept")) return 9;
        return -1;
    }
}
