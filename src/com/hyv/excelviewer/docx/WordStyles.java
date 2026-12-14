package com.hyv.excelviewer.docx;

import java.util.ArrayList;
import java.util.HashMap;
import java.util.HashSet;
import java.util.List;
import java.util.Map;
import java.util.Set;

/**
 * Resolves the formatting of paragraphs and runs the way Word does. The order, from the weakest to the strongest:
 * the document defaults, the default paragraph style (for a paragraph with no style), the style the paragraph or run
 * names with the styles it is based on, and the formatting written on the paragraph or run itself.
 *
 * Each formatting set is a map from the keys of WordFormat to text values. A paragraph style carries paragraph keys
 * and run keys, and a run in it takes the run keys. A character style carries run keys only. Pure, so the host tests
 * check the rules without an Android device.
 */
public final class WordStyles {
    /** The longest chain of "based on" styles followed. A longer or looping chain stops there. */
    static final int MAX_DEPTH = 32;

    /**
     * One style from the styles part. Type is "paragraph", "character" or "table"; a paragraph style carries paragraph
     * and run keys, a character style run keys, and a table style the look of a table and of its parts.
     */
    public static final class Style {
        final String id;
        final String type;
        final String basedOn;
        final boolean isDefault;
        final Map<String, String> para;
        final Map<String, String> run;
        /** The look of the table a table style draws, or null for any other kind of style. */
        final WordTableStyle table;

        public Style(String id, String type, String basedOn, boolean isDefault, Map<String, String> para,
                Map<String, String> run) {
            this(id, type, basedOn, isDefault, para, run, null);
        }

        public Style(String id, String type, String basedOn, boolean isDefault, Map<String, String> para,
                Map<String, String> run, WordTableStyle table) {
            this.id = id;
            this.type = type;
            this.basedOn = basedOn;
            this.isDefault = isDefault;
            this.para = copy(para);
            this.run = copy(run);
            this.table = table;
        }
    }

    private final Map<String, String> docPara;
    private final Map<String, String> docRun;
    private final Map<String, Style> paragraphStyles = new HashMap<>();
    private final Map<String, Style> characterStyles = new HashMap<>();
    private final Map<String, Style> tableStyleDefs = new HashMap<>();
    private final Map<String, WordTableStyle> tableStyles = new HashMap<>();
    private String defaultParagraph;

    /** The document defaults (paragraph and run) and the styles in the order the file gives them. */
    public WordStyles(Map<String, String> docPara, Map<String, String> docRun, List<Style> styles) {
        this.docPara = copy(docPara);
        this.docRun = copy(docRun);
        if (styles != null) {
            for (Style s : styles) {
                if (s == null || s.id == null) continue;
                if ("character".equals(s.type)) {
                    if (!characterStyles.containsKey(s.id)) characterStyles.put(s.id, s);
                } else if ("paragraph".equals(s.type)) {
                    if (!paragraphStyles.containsKey(s.id)) paragraphStyles.put(s.id, s);
                    if (s.isDefault && defaultParagraph == null) defaultParagraph = s.id;
                } else if ("table".equals(s.type)) {
                    if (!tableStyleDefs.containsKey(s.id)) tableStyleDefs.put(s.id, s);
                }
            }
        }
    }

    /** The paragraph formatting for a paragraph with this style id. Null means the paragraph names no style. */
    public Map<String, String> paragraph(String styleId) {
        Map<String, String> out = new HashMap<>(docPara);
        out.putAll(chain(paragraphStyles, paragraphId(styleId), true));
        return out;
    }

    /** The paragraph style to use: the named one when the file has it, otherwise the default paragraph style. */
    private String paragraphId(String styleId) {
        return styleId != null && paragraphStyles.containsKey(styleId) ? styleId : defaultParagraph;
    }

    /**
     * The run formatting for a run in a paragraph with this style id, with an optional character style id. The
     * direct formatting of the run is the strongest. Null for any id means none is named.
     */
    public Map<String, String> run(String paragraphStyleId, String characterStyleId, Map<String, String> direct) {
        Map<String, String> out = new HashMap<>(docRun);
        out.putAll(chain(paragraphStyles, paragraphId(paragraphStyleId), false));
        out.putAll(chain(characterStyles, characterStyleId, false));
        if (direct != null) out.putAll(direct);
        return out;
    }

    /**
     * The look the table style with this id gives a table, with the styles it is based on underneath. Null when the
     * file has no such table style, which leaves the table to whatever the file writes on it.
     */
    public WordTableStyle tableStyle(String styleId) {
        if (styleId == null || !tableStyleDefs.containsKey(styleId)) return null;
        WordTableStyle known = tableStyles.get(styleId);
        if (known != null) return known;
        List<Style> line = new ArrayList<>();
        Set<String> seen = new HashSet<>();
        String cur = styleId;
        while (cur != null && line.size() < MAX_DEPTH && seen.add(cur)) {
            Style s = tableStyleDefs.get(cur);
            if (s == null) break;
            line.add(0, s);
            cur = s.basedOn;
        }
        WordTableStyle out = WordTableStyle.EMPTY;
        for (Style s : line) out = (s.table == null ? WordTableStyle.EMPTY : s.table).over(out);
        tableStyles.put(styleId, out);
        return out;
    }

    /** The merged formatting of a style and the styles it is based on, the base first. Unknown ids give nothing. */
    private static Map<String, String> chain(Map<String, Style> styles, String id, boolean para) {
        List<Style> line = new ArrayList<>();
        Set<String> seen = new HashSet<>();
        String cur = id;
        while (cur != null && line.size() < MAX_DEPTH && seen.add(cur)) {
            Style s = styles.get(cur);
            if (s == null) break;
            line.add(0, s);
            cur = s.basedOn;
        }
        Map<String, String> out = new HashMap<>();
        for (Style s : line) out.putAll(para ? s.para : s.run);
        return out;
    }

    private static Map<String, String> copy(Map<String, String> m) {
        Map<String, String> out = new HashMap<>();
        if (m != null) out.putAll(m);
        return out;
    }
}
