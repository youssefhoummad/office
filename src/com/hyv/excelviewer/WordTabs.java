package com.hyv.excelviewer;

import java.util.ArrayList;
import java.util.Collections;
import java.util.Comparator;
import java.util.List;

/**
 * The tab stops of a Word paragraph, as Word lays them out: the stops the file writes, then its default grid of stops
 * beyond the last of them, and the room each tab character of a line takes so the text after it starts, ends or lines
 * up on its stop. Pure, so the host tests check the arithmetic without an Android device.
 */
public final class WordTabs {
    /** The stop Word uses when the file names none, in twips: half an inch. */
    public static final int DEFAULT_TWIPS = 720;

    /** One tab stop of a file: where it sits, how the text after it lines up, and the leader drawn before the text. */
    public static final class Stop {
        /** The position of the stop in twips, measured from the paragraph's leading margin. */
        public final int pos;
        /** "left", "right", "center" or "num" (the text lines up on its decimal point). */
        public final String align;
        /** The leader drawn across the gap: "dot", "hyphen", "underscore", or null for none. */
        public final String leader;

        public Stop(int pos, String align, String leader) {
            this.pos = pos;
            this.align = align == null || align.isEmpty() ? "left" : align;
            this.leader = leader;
        }
    }

    /** The room one tab takes: its width in pixels, and the leader Word draws across it, if any. */
    public static final class Gap {
        public final int width;
        public final String leader;

        public Gap(int width, String leader) {
            this.width = width;
            this.leader = leader;
        }
    }

    /** The width of a piece of the line in pixels, as the text view measures it. */
    public interface Widths {
        float of(int start, int end);
    }

    private WordTabs() {
    }

    /**
     * The stops a paragraph writes, from the reader's spec "pos:val,pos:val" or "pos:val:leader". A stop of kind "bar"
     * draws a vertical line and is not a place text lands, so it is left out, and so is a broken entry.
     */
    public static List<Stop> parse(String spec) {
        if (spec == null) return Collections.emptyList();
        List<Stop> out = new ArrayList<>();
        for (String part : spec.split(",")) {
            String[] bits = part.split(":");
            int pos;
            try {
                pos = Integer.parseInt(bits[0].trim());
            } catch (NumberFormatException e) {
                continue;
            }
            if (pos <= 0) continue;
            String align = bits.length > 1 ? bits[1].trim() : "left";
            if ("bar".equals(align) || "clear".equals(align)) continue;
            String leader = bits.length > 2 && !bits[2].trim().isEmpty() ? bits[2].trim() : null;
            out.add(new Stop(pos, align, leader));
        }
        Collections.sort(out, new Comparator<Stop>() {
            @Override
            public int compare(Stop a, Stop b) {
                return a.pos < b.pos ? -1 : a.pos > b.pos ? 1 : 0;
            }
        });
        return out;
    }

    /**
     * The stops that apply to a paragraph: its own, shifted by the paragraph's leading indent so they stay measured
     * from the page margin, then a stop every defaultTwips beyond the last of them, as Word fills the rest of the line
     * with its default grid. A stop never lands before the start of the text.
     */
    public static List<Stop> resolved(List<Stop> own, int defaultTwips, int shiftTwips, int limitTwips) {
        int step = defaultTwips > 0 ? defaultTwips : DEFAULT_TWIPS;
        int limit = limitTwips > 0 ? limitTwips : 20000;
        List<Stop> out = new ArrayList<>();
        int last = 0;
        if (own != null) {
            for (Stop s : own) {
                int pos = s.pos - shiftTwips;
                if (pos <= 0) continue;
                out.add(new Stop(pos, s.align, s.leader));
                if (pos > last) last = pos;
            }
        }
        for (int pos = last + step; pos <= limit; pos += step) {
            out.add(new Stop(pos, "left", null));
        }
        return out;
    }

    /**
     * The room each tab character of the text takes, in pixels, in the order the tabs appear. A line break starts a new
     * line, so the tabs after it count from the start again. A tab with no stop beyond it takes one default step.
     */
    public static Gap[] gaps(CharSequence text, List<Stop> stops, int defaultTwips, float twipsToPx, Widths widths) {
        int step = defaultTwips > 0 ? defaultTwips : DEFAULT_TWIPS;
        List<Gap> out = new ArrayList<>();
        if (text == null || widths == null || twipsToPx <= 0f) return new Gap[0];
        int n = text.length();
        float pen = 0f;
        int segStart = 0;
        for (int i = 0; i < n; i++) {
            char ch = text.charAt(i);
            if (ch == '\n') {
                pen = 0f;
                segStart = i + 1;
                continue;
            }
            if (ch != '\t') continue;
            pen += widths.of(segStart, i);
            int next = i + 1;
            while (next < n && text.charAt(next) != '\t' && text.charAt(next) != '\n') next++;
            float after = widths.of(i + 1, next);
            Stop stop = next(stops, pen, twipsToPx);
            float gap;
            if (stop == null) {
                gap = step * twipsToPx;
            } else {
                float stopPx = stop.pos * twipsToPx;
                if ("right".equals(stop.align)) {
                    gap = stopPx - pen - after;
                } else if ("center".equals(stop.align)) {
                    gap = stopPx - pen - after / 2f;
                } else if ("num".equals(stop.align) || "decimal".equals(stop.align)) {
                    gap = stopPx - pen - beforeDecimal(text, i + 1, next, widths);
                } else {
                    gap = stopPx - pen;
                }
            }
            if (gap < 0f) gap = 0f;
            out.add(new Gap(Math.round(gap), stop == null ? null : stop.leader));
            pen += gap + after;
            segStart = next;
            i = next - 1;
        }
        return out.toArray(new Gap[0]);
    }

    /** The first stop past the pen, or null when the line has run past them all. */
    private static Stop next(List<Stop> stops, float pen, float twipsToPx) {
        if (stops == null) return null;
        float penTw = pen / twipsToPx;
        for (Stop s : stops) {
            if (s.pos > penTw) return s;
        }
        return null;
    }

    /** The width of the text before the decimal point of a number, for a stop that lines the numbers up on it. */
    private static float beforeDecimal(CharSequence text, int start, int end, Widths widths) {
        for (int i = start; i < end; i++) {
            char c = text.charAt(i);
            if (c == '.' || c == ',' || c == '\u066B' || c == '\u060C') return widths.of(start, i);
        }
        return widths.of(start, end);
    }
}
