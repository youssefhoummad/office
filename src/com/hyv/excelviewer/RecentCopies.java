package com.hyv.excelviewer;

import java.util.ArrayList;
import java.util.List;
import java.util.Locale;
import java.util.Map;

/**
 * The private copies of the recent files. When a file is opened from the + button, from share or from open-with, the
 * app keeps its own copy in its private files folder, so the recent entry still opens after the original moved, was
 * renamed or lost access. This class holds only the rules: the size limit, which copies make room for a new one, which
 * copies are no longer listed, and which names are safe. MainActivity writes and deletes the files. Pure Java, so it
 * is checked on the host JVM.
 */
public final class RecentCopies {

    /** The folder, inside the app's private files folder, that holds the copies. Only this app can read it. */
    public static final String FOLDER = "recent-copies";

    /** The most bytes all kept copies may take together: 300 MB. */
    public static final long LIMIT_BYTES = 300L * 1024 * 1024;

    /** The short note when a file is too large to keep a copy of. It is then opened from its original place, as before. */
    public static final String TOO_BIG_NOTE =
            "هذا الملف أكبر من المساحة المخصصة لنسخ الملفات في التطبيق، فلن تُحفظ له نسخة، وسيُفتح من مكانه الأصلي كما كان.";

    /** The short note when a copy could not be written. The entry stays in the list and opens from its original place. */
    public static final String WRITE_FAILED_NOTE =
            "تعذر حفظ نسخة من هذا الملف في التطبيق، وسيُفتح من مكانه الأصلي.";

    private static final String DEFAULT_EXT = "bin";
    private static final String SAFE_NAME = "[a-z0-9-]{1,48}\\.[a-z0-9]{1,8}";

    /**
     * What a new copy needs: whether it fits, and the listed addresses whose copies must go first, oldest first.
     * When it does not fit, nothing is removed and clearUris is empty.
     */
    public static final class Plan {
        public final boolean keep;
        public final List<String> clearUris;

        Plan(boolean keep, List<String> clearUris) {
            this.keep = keep;
            this.clearUris = clearUris;
        }
    }

    private RecentCopies() {}

    /** True for a plain name of the kind the app makes: lower-case letters, digits and dashes, a dot, and a short ending. */
    public static boolean isSafeName(String name) {
        return name != null && name.matches(SAFE_NAME);
    }

    /**
     * The name of a new copy: the random id (only lower-case letters, digits and dashes are kept) and the original
     * file's ending, e.g. "3f2a9c1e-0b7d-4c55-9a1e-6d2f8b7c1a20.xlsx". A file with no usable ending gets ".bin".
     */
    public static String newName(String id, String originalName) {
        String base = id == null ? "" : id.toLowerCase(Locale.ROOT).replaceAll("[^a-z0-9-]", "");
        if (base.isEmpty()) base = "copy";
        if (base.length() > 48) base = base.substring(0, 48);
        return base + "." + extOf(originalName);
    }

    /** The ending of a file name in lower case, or "bin" when the name has no usable ending. */
    static String extOf(String name) {
        if (name == null) return DEFAULT_EXT;
        int dot = name.lastIndexOf('.');
        if (dot < 0) return DEFAULT_EXT;
        String e = name.substring(dot + 1).toLowerCase(Locale.ROOT);
        return e.matches("[a-z0-9]{1,8}") ? e : DEFAULT_EXT;
    }

    /**
     * The copies held by the list before a change that the list no longer holds after it: an entry removed, an entry
     * pushed off a full list, an entry picked again, or an entry whose copy was cleared. Each is deleted.
     */
    public static List<String> obsolete(List<RecentList.Entry> before, List<RecentList.Entry> after) {
        List<String> out = new ArrayList<>();
        for (RecentList.Entry b : before) {
            if (b.copy.isEmpty() || out.contains(b.copy)) continue;
            if (!referenced(b.copy, after)) out.add(b.copy);
        }
        return out;
    }

    /** The file names in the copies folder that no listed entry refers to. They are left over and are deleted. */
    public static List<String> unreferenced(List<String> names, List<RecentList.Entry> list) {
        List<String> out = new ArrayList<>();
        for (String n : names) {
            if (!referenced(n, list)) out.add(n);
        }
        return out;
    }

    private static boolean referenced(String copy, List<RecentList.Entry> list) {
        for (RecentList.Entry e : list) {
            if (copy.equals(e.copy)) return true;
        }
        return false;
    }

    /**
     * Whether a new copy of newBytes fits under limit, given the copies the list already holds. The entry for targetUri
     * (the file being opened, whose old copy is replaced) is not counted. When it does not fit, the copies of the other
     * entries are cleared from the oldest one upwards, until it fits. A file bigger than the limit never fits.
     * The sizes map gives the bytes of each copy by its name; a copy missing from it counts as 0.
     */
    public static Plan plan(List<RecentList.Entry> list, String targetUri, Map<String, Long> sizes, long newBytes, long limit) {
        List<String> none = new ArrayList<>();
        if (newBytes < 0 || newBytes > limit) return new Plan(false, none);
        long total = 0;
        for (RecentList.Entry e : list) {
            if (!e.uri.equals(targetUri) && !e.copy.isEmpty()) total += size(sizes, e.copy);
        }
        if (total + newBytes <= limit) return new Plan(true, none);
        List<String> clear = new ArrayList<>();
        for (int i = list.size() - 1; i >= 0; i--) {
            RecentList.Entry e = list.get(i);
            if (e.uri.equals(targetUri) || e.copy.isEmpty()) continue;
            total -= size(sizes, e.copy);
            clear.add(e.uri);
            if (total + newBytes <= limit) return new Plan(true, clear);
        }
        return new Plan(false, none);
    }

    private static long size(Map<String, Long> sizes, String copy) {
        Long s = sizes.get(copy);
        return s == null ? 0 : s;
    }
}
