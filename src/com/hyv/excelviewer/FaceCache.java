package com.hyv.excelviewer;

import android.graphics.Typeface;
import java.util.HashMap;
import java.util.Map;

/**
 * Every face a file names by family, resolved once for the whole process.
 *
 * Typeface.create(String, int) goes into the system font manager, and on this phone that reloads MIUI's font settings on
 * the thread that asks: 253 ms in a measured sample, which is a visible freeze when it happens while a page is being
 * built. A file repeats the same family on hundreds of cells and paragraphs, so the family is resolved here once and
 * every later ask is a map lookup and a setTypeface.
 */
public final class FaceCache {
    private static final Map<String, Typeface> BY_KEY = new HashMap<String, Typeface>();

    private FaceCache() {
    }

    /** The face for a family name and a style, made on the first ask only. A null or empty name means the default. */
    public static synchronized Typeface of(String family, int style) {
        String key = (family == null ? "" : family) + "|" + style;
        Typeface made = BY_KEY.get(key);
        if (made == null) {
            Typeface base = family == null || family.isEmpty() ? Typeface.DEFAULT
                    : Typeface.create(family, Typeface.NORMAL);
            made = Typeface.create(base, style);
            BY_KEY.put(key, made);
        }
        return made;
    }
}
