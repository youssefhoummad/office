package com.hyv.excelviewer.docx;

/**
 * How wide a face the file names is against the face the phone draws in its place.
 *
 * The phone carries none of the faces these Word files name, so every one of them is drawn in the phone's own Arabic
 * face, and the two are not the same width. Traditional Arabic is about a quarter narrower than the phone's face, so
 * a line that holds fourteen words on the desktop holds eleven here and the paragraph breaks earlier.
 *
 * The ratio is measured, not guessed. The named face is taken out of the PDF Word printed, where it is embedded; the
 * phone's face is the real font file, not a stub; and the two are measured on the document's own paragraphs with the
 * same shaping engine. A face with no measured entry is left at its natural width, which is what the app draws today.
 */
public final class WordFaceWidth {
    /** No face is narrowed past this, and no face is widened: a wider substitute stays as it is. */
    public static final float MIN = 0.60f;
    public static final float MAX = 1.00f;

    /** One measured face: the name the file writes, the ratio, and what it was measured on. */
    public static final class Entry {
        public final String face;
        public final float ratio;
        public final int paragraphs;
        public final String source;

        Entry(String face, float ratio, int paragraphs, String source) {
            this.face = face;
            this.ratio = ratio;
            this.paragraphs = paragraphs;
            this.source = source;
        }
    }

    /**
     * The measured faces. Each ratio is the advance of the named face over the advance of the phone's face for the
     * same text at the same size, median over the paragraphs the face covers in full.
     *
     * Where each number came from, all measured the same way: the named face is the one embedded in the PDF Word
     * printed of that file, the phone's face is the Noto Naskh Arabic font file Android substitutes, both measured on
     * that file's own body paragraphs with the same shaping engine, and only paragraphs the embedded copy covers in
     * full are counted (a subset copy gives false widths).
     *
     *   traditional arabic  the 283-block audit file (the poem commentary), Word 22 pages, body 18 pt, 32 paragraphs.
     *   jf flat             the 75-block audit file (the tract on the sword), Word 13 pages, body 17 pt, 16 paragraphs.
     *   lotus light         the same 75-block file, the body face of its inner pages at 17 pt, 4 paragraphs.
     *
     * A face named in these files but not listed here (Arabic Typesetting, Diwani Letter, AMoshref-Thulth, Urdu
     * Typesetting, KFGQPC Uthman Taha Naskh, Andalus, SC_DUBAI, Sakkal Majalla) has only a subset copy in the PDF,
     * which cannot be measured honestly, so it stays at its natural width.
     */
    private static final Entry[] TABLE = {
        new Entry("traditional arabic", 0.772f, 32, "283-block audit file, Word 22 pages, body 18 pt"),
        new Entry("jf flat", 1.058f, 16, "75-block audit file, Word 13 pages, body 17 pt"),
        new Entry("lotus light", 0.837f, 4, "75-block audit file, Word 13 pages, inner pages 17 pt"),
    };

    private WordFaceWidth() {
    }

    /** The measured entry for a face, or null when the corpus holds no measurement of it. */
    public static Entry entry(String face) {
        String key = key(face);
        if (key == null) return null;
        for (Entry e : TABLE) {
            if (e.face.equals(key)) return e;
        }
        return null;
    }

    /** The width a run of this face is drawn at: its measured ratio, and 1.0 for a face with no measurement. */
    public static float ratio(String face) {
        Entry e = entry(face);
        if (e == null) return 1f;
        if (e.ratio < MIN) return MIN;
        if (e.ratio > MAX) return MAX;
        return e.ratio;
    }

    /** A face name as the table writes it: lower case, one space between words, no space at either end. */
    static String key(String face) {
        if (face == null) return null;
        String t = face.trim().toLowerCase(java.util.Locale.ROOT);
        StringBuilder b = new StringBuilder(t.length());
        boolean gap = false;
        for (int i = 0; i < t.length(); i++) {
            char c = t.charAt(i);
            if (c == ' ' || c == '\t' || c == '\u00a0') {
                gap = true;
                continue;
            }
            if (gap && b.length() > 0) b.append(' ');
            gap = false;
            b.append(c);
        }
        return b.length() == 0 ? null : b.toString();
    }
}
