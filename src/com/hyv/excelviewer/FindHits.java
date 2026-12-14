package com.hyv.excelviewer;

import java.util.ArrayList;
import java.util.List;
import java.util.Locale;

/**
 * Where the hits of a search are in a piece of text, which one is current, and what a replace does to it. The same
 * rules for all three views: a page of a Word file, a cell of a sheet, the text of a slide. Pure logic, so the host
 * tests check the matching, the stepping and the replacement without a screen.
 */
public final class FindHits {

    private FindHits() {}

    /** One hit: where it starts and where it ends in the text it was found in. */
    public static final class Hit {
        public final int start, end;

        public Hit(int start, int end) {
            this.start = start;
            this.end = end;
        }

        @Override public String toString() {
            return start + ".." + end;
        }
    }

    /**
     * Every place the query appears, left to right. An empty query has no hits. With matchCase the letters must match
     * exactly; with wholeWords the hit must not touch a letter or a digit on either side, in any script.
     */
    public static List<Hit> in(String text, String query, boolean matchCase, boolean wholeWords) {
        List<Hit> out = new ArrayList<>();
        if (text == null || query == null || query.isEmpty()) return out;
        String hay = matchCase ? text : text.toLowerCase(Locale.ROOT);
        String needle = matchCase ? query : query.toLowerCase(Locale.ROOT);
        int from = 0;
        while (from <= hay.length() - needle.length()) {
            int at = hay.indexOf(needle, from);
            if (at < 0) break;
            int end = at + needle.length();
            if (!wholeWords || (freeBefore(hay, at) && freeAfter(hay, end))) out.add(new Hit(at, end));
            from = at + Math.max(1, needle.length());
        }
        return out;
    }

    private static boolean freeBefore(String s, int at) {
        return at == 0 || !Character.isLetterOrDigit(s.codePointBefore(at));
    }

    private static boolean freeAfter(String s, int at) {
        return at >= s.length() || !Character.isLetterOrDigit(s.codePointAt(at));
    }

    /** The index to move to when he steps: wraps at either end, and stays at 0 when there is nothing to step through. */
    public static int step(int current, int count, boolean forward) {
        if (count <= 0) return 0;
        int next = current + (forward ? 1 : -1);
        if (next >= count) return 0;
        if (next < 0) return count - 1;
        return next;
    }

    /** The text with one hit replaced by the new words; everything else stays exactly as it was. */
    public static String replaceOne(String text, Hit hit, String with) {
        if (text == null || hit == null || hit.start < 0 || hit.end > text.length() || hit.start > hit.end) return text;
        return text.substring(0, hit.start) + (with == null ? "" : with) + text.substring(hit.end);
    }

    /** The text with every hit replaced, done in one pass so a replacement is never searched again. */
    public static String replaceAll(String text, String query, String with, boolean matchCase, boolean wholeWords) {
        List<Hit> hits = in(text, query, matchCase, wholeWords);
        if (hits.isEmpty()) return text;
        StringBuilder sb = new StringBuilder();
        int at = 0;
        for (Hit h : hits) {
            sb.append(text, at, h.start).append(with == null ? "" : with);
            at = h.end;
        }
        sb.append(text.substring(at));
        return sb.toString();
    }
}
