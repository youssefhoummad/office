package com.hyv.excelviewer;

import android.text.Spannable;
import android.text.SpannableStringBuilder;
import android.text.style.BackgroundColorSpan;
import java.util.List;

/**
 * Puts the search's marks on the text itself, so a match shows where it is in the page rather than only being jumped
 * to. The same mark is used in Word, in a sheet and on a slide, so the three views agree.
 */
public final class FindMarks {

    /** One mark of the search. Its own type, so clearing the search never removes a mark the file itself carries. */
    public static final class Mark extends BackgroundColorSpan {
        public Mark(int colour) {
            super(colour);
        }
    }

    private FindMarks() {
    }

    /**
     * The text with every hit marked, the hit at currentIndex in its own colour. The file's own spans are kept: the
     * marks are added on top of the text as it already is, never in place of it.
     */
    public static CharSequence mark(CharSequence text, List<FindHits.Hit> hits, int currentIndex,
                                    int colour, int currentColour) {
        if (text == null) return null;
        SpannableStringBuilder marked = new SpannableStringBuilder(text);
        clear(marked);
        if (hits == null || hits.isEmpty()) return marked;
        for (int i = 0; i < hits.size(); i++) {
            FindHits.Hit h = hits.get(i);
            if (h == null || h.start < 0 || h.end > marked.length() || h.start >= h.end) continue;
            marked.setSpan(new Mark(i == currentIndex ? currentColour : colour),
                    h.start, h.end, Spannable.SPAN_EXCLUSIVE_EXCLUSIVE);
        }
        return marked;
    }

    /** The same text with no search marks left on it. */
    public static CharSequence clear(CharSequence text) {
        if (!(text instanceof Spannable)) return text;
        Spannable sp = (Spannable) text;
        Mark[] old = sp.getSpans(0, sp.length(), Mark.class);
        for (Mark m : old) sp.removeSpan(m);
        return sp;
    }

    /** True when there is at least one hit, so a view can skip the work when there is none. */
    public static boolean any(List<FindHits.Hit> hits) {
        return hits != null && !hits.isEmpty();
    }
}
