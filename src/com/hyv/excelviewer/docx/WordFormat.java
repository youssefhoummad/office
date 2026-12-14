package com.hyv.excelviewer.docx;

import java.util.Locale;
import java.util.Map;

/**
 * The keys and value rules of the formatting that the Word page view shows. The reader writes the formatting of each
 * paragraph and run as text values under these keys, after styles are resolved (see WordStyles). The view turns the
 * values into spans and spacing. Values are text so that a formatting set can be merged and tested without Android.
 *
 * Paragraph keys: JC, BEFORE, AFTER, LINE, LINE_RULE, IND_LEFT, IND_RIGHT, IND_FIRST, BIDI, SHADE, NUM_ID, NUM_LVL
 * (the list number id and level, set directly or through a style; "0" as the id means no list). Run keys: BOLD,
 * ITALIC, UNDERLINE, STRIKE, COLOR, HIGHLIGHT, RUN_SHADE, SIZE, FONT. Lengths are in twips (1/20 of a point). Flags
 * are ON or absent. Colours are six hex digits without the sign.
 */
public final class WordFormat {
    private WordFormat() {
    }

    public static final String JC = "jc";
    public static final String BEFORE = "before";
    public static final String AFTER = "after";
    public static final String LINE = "line";
    public static final String LINE_RULE = "lineRule";
    public static final String IND_LEFT = "indLeft";
    public static final String IND_RIGHT = "indRight";
    /** The first line indent: positive for a first line indent, negative for a hanging indent. */
    public static final String IND_FIRST = "indFirst";
    public static final String BIDI = "bidi";
    /** The tab stops of the paragraph: "pos:val,pos:val" with pos in twips and val the alignment of the stop. */
    public static final String TABS = "tabs";
    public static final String SHADE = "shade";
    /** Set when the paragraph has a border on any side: Word draws a box around it. */
    public static final String BOX = "box";
    /** The colour of the paragraph border, as a six digit hex. Missing means the default ink. */
    public static final String BOX_COLOUR = "boxColour";
    /** The kind of a drawn shape in the paragraph (rect or oval), when it holds one. */
    public static final String SHAPE = "shape";
    /** The fill colour of the shape, as a six digit hex. */
    public static final String SHAPE_FILL = "shapeFill";
    /** The stroke colour of the shape, as a six digit hex. */
    public static final String SHAPE_STROKE = "shapeStroke";
    /** The width and height of the shape, in points. */
    public static final String SHAPE_W = "shapeW";
    public static final String SHAPE_H = "shapeH";
    /** The list number id of the paragraph, as the file writes it. "0" means the paragraph is in no list. */
    public static final String NUM_ID = "numId";
    /** The list level of the paragraph, as the file writes it. Missing means level 0. */
    public static final String NUM_LVL = "numLvl";

    public static final String BOLD = "b";
    public static final String ITALIC = "i";
    public static final String UNDERLINE = "u";
    public static final String STRIKE = "strike";
    /** The colour the file gives the underline itself, when it gives one: six hex digits. */
    public static final String U_COLOR = "uColor";
    /** All capitals, and small capitals: w:caps and w:smallCaps. */
    public static final String CAPS = "caps";
    public static final String SMALL_CAPS = "smallCaps";
    /** Letter spacing in twips (negative tightens), and the raise or drop off the line in half points. */
    public static final String SPACING = "spacing";
    public static final String POSITION = "position";
    /** Character scale in percent: w:w, 66 for two thirds, 150 for one and a half. */
    public static final String CHAR_SCALE = "charScale";

    /** Raised or lowered text: "superscript" or "subscript"; absent for the normal line. */
    public static final String VERT = "vert";
    public static final String COLOR = "color";
    public static final String HIGHLIGHT = "hl";
    public static final String RUN_SHADE = "rshade";
    /** The target of the link holding the run, when there is one. */
    public static final String LINK_URL = "link";
    /** The text size in half points. */
    public static final String SIZE = "sz";
    /** The font family group: "serif", "mono" or "sans". */
    public static final String FONT = "font";
    /** The face the file asks for, as it writes it, for the complex script when it names one (Arabic files do). */
    public static final String FACE = "face";

    /** The bold, italic and size of a complex script run (Arabic, Hebrew), as the file writes them: bCs, iCs, szCs. */
    public static final String CS_BOLD = "bCs";
    public static final String CS_ITALIC = "iCs";
    public static final String CS_SIZE = "szCs";

    /** The value of a flag that is on. */
    public static final String ON = "1";

    /** Alignment codes used by the view: 0 left, 1 centred, 2 right, 3 justified. */
    public static final int LEFT = 0;
    public static final int CENTER = 1;
    public static final int RIGHT = 2;
    public static final int JUSTIFY = 3;

    /**
     * The alignment code of a paragraph. In a left-to-right paragraph left and right are taken as written. In a
     * right-to-left paragraph, left and right are the start and end edges as Word writes them, so left is on the
     * right. Start and end follow the reading direction. A paragraph with no alignment starts on its start side.
     */
    public static int align(Map<String, String> para) {
        boolean bidi = para != null && ON.equals(para.get(BIDI));
        String jc = para == null ? null : para.get(JC);
        if (jc == null) return bidi ? RIGHT : LEFT;
        switch (jc) {
            // In a right-to-left paragraph Word writes left for the start edge and right for the end edge.
            case "left":
                return bidi ? RIGHT : LEFT;
            case "right":
                return bidi ? LEFT : RIGHT;
            case "center":
                return CENTER;
            case "both":
            case "distribute":
            case "thaiDistribute":
            case "justify":
            // Arabic justifies with kashida: the line still fills both edges, as both does.
            case "kashida":
            case "lowKashida":
            case "mediumKashida":
            case "highKashida":
                return JUSTIFY;
            case "start":
                return bidi ? RIGHT : LEFT;
            case "end":
                return bidi ? LEFT : RIGHT;
            default:
                return bidi ? RIGHT : LEFT;
        }
    }

    /** True when the value is one of the flag values that mean on. Absent means off. */
    public static boolean flag(Map<String, String> m, String key) {
        return m != null && ON.equals(m.get(key));
    }

    /** A length in twips from the map, kept between the bounds. The default when the key is absent or wrong. */
    public static int twips(Map<String, String> m, String key, int min, int max, int dflt) {
        if (m == null) return dflt;
        String v = m.get(key);
        if (v == null) return dflt;
        try {
            int n = Integer.parseInt(v.trim());
            return Math.max(min, Math.min(max, n));
        } catch (NumberFormatException ex) {
            return dflt;
        }
    }

    /**
     * The line spacing as a multiple of one line of text. Auto spacing is the file's multiple (240 is one line). Exact
     * and at-least spacing are a rough multiple of the text size, since the view works in multiples. Kept between a
     * half line and four lines.
     */
    public static float lineMultiple(int line, String rule, int sizeHalfPt) {
        if (line <= 0) return 1f;
        float m;
        if (rule == null || "auto".equals(rule)) {
            m = line / 240f;
        } else {
            int fontTw = sizeHalfPt > 0 ? sizeHalfPt * 10 : 220;
            m = line / (fontTw * 1.2f);
        }
        // Never below one line: compressed lines make tall scripts such as Arabic overlap, and then a touch or a
        // selection lands on the wrong line. Word clips instead; the view keeps every line readable and hittable.
        return Math.max(1f, Math.min(4f, m));
    }

    /**
     * The extra space a line takes, in dp, when the file gives exact or at-least spacing: the file's pitch in points
     * times the view's zoom, less the height the line would take on its own. Auto spacing needs no extra: its multiple
     * already follows the file. Zero when the file gives no spacing.
     */
    public static float lineExtraDp(int line, String rule, int sizeHalfPt, float zoom) {
        if (line <= 0 || rule == null || "auto".equals(rule)) return 0f;
        float pitchDp = (line / 20f) * zoom;
        float sizeDp = (sizeHalfPt > 0 ? sizeHalfPt / 2f : 12f) * zoom;
        return Math.max(0f, pitchDp - sizeDp * 1.15f);
    }

    /** A six digit hex colour in upper case, or null for "auto", an empty value or anything else. */
    public static String hex(String v) {
        if (v == null) return null;
        String s = v.trim();
        if (s.length() != 6) return null;
        for (int i = 0; i < 6; i++) {
            if (Character.digit(s.charAt(i), 16) < 0) return null;
        }
        return s.toUpperCase(Locale.ROOT);
    }

    /** The colour of a Word highlight name, or null for none and for names it does not know. */
    public static String highlight(String name) {
        if (name == null) return null;
        switch (name) {
            case "yellow": return "FFFF00";
            case "green": return "00FF00";
            case "cyan": return "00FFFF";
            case "magenta": return "FF00FF";
            case "blue": return "0000FF";
            case "red": return "FF0000";
            case "darkBlue": return "000080";
            case "darkCyan": return "008080";
            case "darkGreen": return "008000";
            case "darkMagenta": return "800080";
            case "darkRed": return "800000";
            case "darkYellow": return "808000";
            case "darkGray": return "808080";
            case "lightGray": return "C0C0C0";
            case "black": return "000000";
            case "white": return "FFFFFF";
            default: return null;
        }
    }

    /**
     * The font group of a font name: "mono" for fixed width fonts, "serif" for the common serif faces, and "sans" for
     * the rest. Null when the name is empty. The phone may not have the named font, so only the group is kept.
     */
    public static String family(String name) {
        if (name == null || name.trim().isEmpty()) return null;
        String n = name.trim().toLowerCase(Locale.ROOT);
        if (n.contains("courier") || n.contains("consolas") || n.contains("mono")) return "mono";
        if (n.contains("sans")) return "sans";
        String[] serif = {"times", "georgia", "cambria", "garamond", "palatino", "antiqua", "century", "constantia",
            "bookman", "serif"};
        for (String s : serif) {
            if (n.contains(s)) return "serif";
        }
        return "sans";
    }
}
