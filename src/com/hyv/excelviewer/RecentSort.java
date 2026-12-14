package com.hyv.excelviewer;

import java.text.Collator;
import java.util.ArrayList;
import java.util.List;
import java.util.Locale;

/**
 * The orders the recent list can be shown in, and the words of each on the sort sheet. The words are kept here, in one
 * place, so a change of wording is one edit. Pure logic, so the orders can be checked on the host JVM.
 */
public final class RecentSort {

    private RecentSort() {}

    /** What the member picked. NAME is the order the list has always had. */
    public enum Mode { NAME, MODIFIED, SIZE }

    /** The rows of the sort sheet, top to bottom, in the order he listed them. */
    public static Mode[] modes() {
        return new Mode[]{Mode.NAME, Mode.MODIFIED, Mode.SIZE};
    }

    /** The word on the row for this order. His words, not mine to paraphrase. */
    public static String label(Mode mode) {
        switch (mode) {
            case MODIFIED: return "تاريخ التعديل";
            case SIZE: return "حسب الحجم";
            default: return "حسب الاسم";
        }
    }

    /** The title of the sort sheet. */
    public static final String SHEET_TITLE = "الفرز";

    /** The order stored in the settings, by its name, or NAME when nothing usable was stored. */
    public static Mode fromName(String name) {
        if (name != null) {
            // A list saved by the build that sorted by last opened keeps that order as "last modified".
            if ("NEWEST".equals(name)) return Mode.MODIFIED;
            for (Mode mode : Mode.values()) {
                if (mode.name().equals(name)) return mode;
            }
        }
        return Mode.NAME;
    }

    /**
     * The same entries in the chosen order. Arabic names are compared with an Arabic collator so that letters sit in
     * their alphabet's order rather than in code order; two entries that tie fall back to the name, so the list never
     * shuffles between looks. A file the phone gives no modification time for is ordered by the last time it was
     * opened, and a file with neither goes last rather than to the top.
     */
    public static List<RecentList.Entry> order(List<RecentList.Entry> entries, Mode mode) {
        List<RecentList.Entry> out = new ArrayList<>(entries);
        final Collator collator = Collator.getInstance(new Locale("ar"));
        collator.setStrength(Collator.PRIMARY);
        out.sort((a, b) -> {
            if (mode == Mode.MODIFIED) {
                int byDate = Long.compare(stampOf(b), stampOf(a));
                if (byDate != 0) return byDate;
            } else if (mode == Mode.SIZE) {
                int bySize = Long.compare(b.sizeBytes, a.sizeBytes);
                if (bySize != 0) return bySize;
            }
            int byName = collator.compare(a.title(), b.title());
            if (byName != 0) return byName;
            return a.uri.compareTo(b.uri);
        });
        return out;
    }

    /** The date a file is ordered by: the file's own modification time, or when it was last opened when the phone gives none. */
    static long stampOf(RecentList.Entry e) {
        return e.modifiedAt > 0 ? e.modifiedAt : e.addedAt;
    }
}
