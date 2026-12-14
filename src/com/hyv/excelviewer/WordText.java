package com.hyv.excelviewer;

import java.util.List;

/**
 * Word boundaries in the text of a paragraph, for a long press that selects a word. A word is a run of letters,
 * digits, marks and underscores. Offsets are in UTF-16 units, as in the text view. Pure logic.
 */
public final class WordText {
    private WordText() {
    }

    /** True when the code point belongs to a word. Arabic vowel marks count as part of the word. */
    public static boolean isWordChar(int cp) {
        if (Character.isLetterOrDigit(cp) || cp == '_') return true;
        // Invisible marks that sit inside words with no width of their own: joiners, the soft hyphen, the
        // zero-width space and the bidi marks that Word and OCR tools hide inside words. Word keeps the word
        // whole when it selects one, and so does the view.
        if (cp == 0x200B || cp == 0x200C || cp == 0x200D || cp == 0x00AD) return true;
        if (cp == 0x200E || cp == 0x200F || cp == 0x061C || cp == 0x2060 || cp == 0xFEFF) return true;
        if (cp >= 0x202A && cp <= 0x202E) return true;
        if (cp >= 0x2061 && cp <= 0x2064) return true;
        if (cp >= 0x2066 && cp <= 0x2069) return true;
        int t = Character.getType(cp);
        return t == Character.NON_SPACING_MARK || t == Character.ENCLOSING_MARK || t == Character.COMBINING_SPACING_MARK;
    }

    /** The start of the word at the offset. An offset that is not on a word gives itself. */
    public static int wordStart(String s, int offset) {
        int i = clamp(offset, s.length());
        if (!isWordAt(s, i) && isWordAt(s, i - 1)) i = i - 1;
        if (!isWordAt(s, i)) return i;
        while (i > 0) {
            int prev = s.codePointBefore(i);
            if (!isWordChar(prev)) break;
            i -= Character.charCount(prev);
        }
        return i;
    }

    /** The end of the word at the offset, exclusive. An offset that is not on a word gives itself. */
    public static int wordEnd(String s, int offset) {
        int i = clamp(offset, s.length());
        if (!isWordAt(s, i)) return i;
        while (i < s.length()) {
            int cp = s.codePointAt(i);
            if (!isWordChar(cp)) break;
            i += Character.charCount(cp);
        }
        return i;
    }

    private static boolean isWordAt(String s, int i) {
        return i >= 0 && i < s.length() && isWordChar(s.codePointAt(i));
    }

    /** The offset limited to the text: from 0 to the length. */
    public static int clamp(int offset, int length) {
        return Math.max(0, Math.min(offset, length));
    }

    /** The text with the part from one offset to the other replaced by insert. The offsets are kept in the text, in either order. */
    public static String replaceRange(String s, int from, int to, String insert) {
        int a = clamp(Math.min(from, to), s.length());
        int b = clamp(Math.max(from, to), s.length());
        return s.substring(0, a) + insert + s.substring(b);
    }

    /** The parts joined with a line break, one per paragraph or cell. Empty parts are left out. */
    public static String joinParts(List<String> parts) {
        StringBuilder sb = new StringBuilder();
        for (String p : parts) {
            if (p == null || p.isEmpty()) continue;
            if (sb.length() > 0) sb.append('\n');
            sb.append(p);
        }
        return sb.toString();
    }
}
