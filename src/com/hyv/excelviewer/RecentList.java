package com.hyv.excelviewer;

import java.util.ArrayList;
import java.util.List;
import java.util.Locale;

/**
 * The recent files shown on the start screen: newest first, at most MAX, each with a favourite flag that is
 * only a screen mark (it is never written into the file). A file can also get a label of its own for the list;
 * the label changes only the list, never the file on disk. Each file may also have a private copy kept by the app
 * (see RecentCopies). Kept as plain text in the app's own storage.
 * Pure Java, so it is checked on the host JVM.
 */
public final class RecentList {

    public static final int MAX = 20;
    // The longest label the list keeps.
    static final int MAX_LABEL = 120;
    // The storage roots of the phone's main storage, which are left out of the path shown on screen.
    private static final String[] STORAGE_ROOTS = {"storage/emulated/0", "sdcard"};

    /**
     * One recent file: where it is, its name, its folder, whether it is starred, its label for the list, and the name
     * of its private copy. The label is empty when the file has not been renamed in the list; the copy is empty when
     * the app keeps no copy of the file.
     */
    public static final class Entry {
        public final String uri, name, folder, label, copy;
        public final boolean favourite;

        /** When the file was added to the list, and how big it was then: what the newest and largest orders read. */
        public long addedAt;
        public long sizeBytes;
        /** The file's own last modification time on the phone, which is what "تاريخ التعديل" orders by. */
        public long modifiedAt;

        public Entry(String uri, String name, String folder, boolean favourite, String label) {
            this(uri, name, folder, favourite, label, "");
        }

        Entry(String uri, String name, String folder, boolean favourite, String label, String copy) {
            this(uri, name, folder, favourite, label, copy, 0L, 0L);
        }

        Entry(String uri, String name, String folder, boolean favourite, String label, String copy,
              long addedAt, long sizeBytes) {
            this(uri, name, folder, favourite, label, copy, addedAt, sizeBytes, 0L);
        }

        Entry(String uri, String name, String folder, boolean favourite, String label, String copy,
              long addedAt, long sizeBytes, long modifiedAt) {
            this.addedAt = addedAt;
            this.sizeBytes = sizeBytes;
            this.modifiedAt = modifiedAt;
            this.uri = uri;
            this.name = name;
            this.folder = folder;
            this.favourite = favourite;
            this.label = label;
            this.copy = copy == null ? "" : copy;
        }

        /** The text shown on the row: the label when the file was renamed in the list, else its name. */
        public String title() {
            return label.isEmpty() ? name : label;
        }

        /** The path shown under the title: the folder and the file's own name, shortened. */
        public String path() {
            return pathOf(folder, name);
        }
    }

    private final List<Entry> items = new ArrayList<>();

    /** A copy of the list, newest first. */
    public List<Entry> all() {
        return new ArrayList<>(items);
    }

    /** A file was opened: it moves to the top and keeps its favourite flag, its label and its private copy. */
    public void opened(String uri, String name, String folder) {
        opened(uri, name, folder, copyOf(uri));
    }

    /**
     * A file was opened and its private copy is now the given one (empty for none). It moves to the top and keeps its
     * favourite flag and its label.
     */
    public void opened(String uri, String name, String folder, String copy) {
        boolean fav = false;
        String label = "";
        long addedAt = 0L, sizeBytes = 0L, modifiedAt = 0L;
        for (int i = items.size() - 1; i >= 0; i--) {
            if (items.get(i).uri.equals(uri)) {
                fav = items.get(i).favourite;
                label = items.get(i).label;
                addedAt = items.get(i).addedAt;
                sizeBytes = items.get(i).sizeBytes;
                modifiedAt = items.get(i).modifiedAt;
                items.remove(i);
            }
        }
        items.add(0, new Entry(uri, name, folder, fav, label, copy, addedAt, sizeBytes, modifiedAt));
        while (items.size() > MAX) items.remove(items.size() - 1);
    }

    /** The private copy name of one listed file; empty when the file is not listed or has no copy. */
    public String copyOf(String uri) {
        for (Entry e : items) {
            if (e.uri.equals(uri)) return e.copy;
        }
        return "";
    }

    /**
     * Sets the private copy of one listed file (empty for none). A name that is not one the app makes is treated as none.
     * Returns false when the file is not listed.
     */
    public boolean setCopy(String uri, String copy) {
        String c = RecentCopies.isSafeName(copy) ? copy : "";
        for (int i = 0; i < items.size(); i++) {
            Entry e = items.get(i);
            if (e.uri.equals(uri)) {
                items.set(i, new Entry(e.uri, e.name, e.folder, e.favourite, e.label, c, e.addedAt, e.sizeBytes, e.modifiedAt));
                return true;
            }
        }
        return false;
    }

    /** Flips the favourite star of one file. Nothing else changes. */
    public void toggleFavourite(String uri) {
        for (int i = 0; i < items.size(); i++) {
            Entry e = items.get(i);
            if (e.uri.equals(uri)) {
                items.set(i, new Entry(e.uri, e.name, e.folder, !e.favourite, e.label, e.copy, e.addedAt, e.sizeBytes, e.modifiedAt));
                return;
            }
        }
    }

    /**
     * Gives one file a new label in the list only. The file on disk and its own name do not change. A label
     * equal to the file's name clears the label. Returns false when the label is empty or the file is not listed.
     */
    public boolean rename(String uri, String typed) {
        String label = cleanLabel(typed);
        if (label == null) return false;
        for (int i = 0; i < items.size(); i++) {
            Entry e = items.get(i);
            if (e.uri.equals(uri)) {
                items.set(i, new Entry(e.uri, e.name, e.folder, e.favourite, label.equals(e.name) ? "" : label, e.copy, e.addedAt, e.sizeBytes, e.modifiedAt));
                return true;
            }
        }
        return false;
    }

    /**
     * Replaces the stored address of one listed file with the address of the same file picked again. The entry keeps
     * its place, its star, its label and its copy name; the name and folder come from the new pick. If the new address
     * is already listed elsewhere, that other row is dropped so the address appears once. Returns false when the old
     * address is not listed. The caller sets the copy of the new pick afterwards with setCopy.
     */
    public boolean relink(String oldUri, String newUri, String name, String folder) {
        int at = -1;
        for (int i = 0; i < items.size(); i++) {
            if (items.get(i).uri.equals(oldUri)) {
                at = i;
                break;
            }
        }
        if (at < 0 || newUri == null || newUri.isEmpty()) return false;
        Entry old = items.get(at);
        List<Entry> out = new ArrayList<>();
        for (int i = 0; i < items.size(); i++) {
            if (i == at) out.add(new Entry(newUri, name == null ? "" : name, folder == null ? "" : folder, old.favourite, old.label, old.copy, old.addedAt, old.sizeBytes, old.modifiedAt));
            else if (!items.get(i).uri.equals(newUri)) out.add(items.get(i));
        }
        items.clear();
        items.addAll(out);
        return true;
    }

    /**
     * Sets when one file was last opened and how big it is: the two numbers the newest and largest orders read.
     * A negative size leaves the size as it was; a size of zero is stored as "not known yet".
     * Returns false when the file is not listed.
     */
    public boolean setStamps(String uri, long addedAt, long sizeBytes) {
        for (int i = 0; i < items.size(); i++) {
            Entry e = items.get(i);
            if (!e.uri.equals(uri)) continue;
            long size = sizeBytes < 0 ? e.sizeBytes : sizeBytes;
            items.set(i, new Entry(e.uri, e.name, e.folder, e.favourite, e.label, e.copy, addedAt, size, e.modifiedAt));
            return true;
        }
        return false;
    }

    /** Sets the file's own modification time, which "تاريخ التعديل" orders by. Returns false when it is not listed. */
    public boolean setModified(String uri, long modifiedAt) {
        for (int i = 0; i < items.size(); i++) {
            Entry e = items.get(i);
            if (!e.uri.equals(uri)) continue;
            if (modifiedAt <= 0 || modifiedAt == e.modifiedAt) return true;
            items.set(i, new Entry(e.uri, e.name, e.folder, e.favourite, e.label, e.copy, e.addedAt, e.sizeBytes, modifiedAt));
            return true;
        }
        return false;
    }

    /** The listed file with this address, or null when it is not listed. */
    public Entry find(String uri) {
        for (Entry e : items) if (e.uri.equals(uri)) return e;
        return null;
    }

    /** Takes one file off the list, for example when it can no longer be opened. */
    public void remove(String uri) {
        for (int i = items.size() - 1; i >= 0; i--) {
            if (items.get(i).uri.equals(uri)) items.remove(i);
        }
    }

    /**
     * The files whose shown title or file name contains the query, ignoring case and spaces around it, in the
     * same order. An empty query gives the whole list.
     */
    public List<Entry> filter(String query) {
        String q = query == null ? "" : query.trim().toLowerCase(Locale.ROOT);
        List<Entry> out = new ArrayList<>();
        for (Entry e : items) {
            if (q.isEmpty() || e.title().toLowerCase(Locale.ROOT).contains(q)
                    || e.name.toLowerCase(Locale.ROOT).contains(q)) out.add(e);
        }
        return out;
    }

    /**
     * One line per file: uri, name, folder, a 1 or 0 for the star, the label (empty when none), the private copy
     * name (empty when none), the time it was last opened, its size and the file's own modification time, separated by
     * tabs. The line grew to eight fields and then to nine; every earlier shape is still read.
     */
    public String toStored() {
        StringBuilder sb = new StringBuilder();
        for (Entry e : items) {
            sb.append(esc(e.uri)).append('\t').append(esc(e.name)).append('\t')
                    .append(esc(e.folder)).append('\t').append(e.favourite ? '1' : '0').append('\t')
                    .append(esc(e.label)).append('\t').append(esc(e.copy)).append('\t')
                    .append(e.addedAt).append('\t').append(e.sizeBytes).append('\t')
                    .append(e.modifiedAt).append('\n');
        }
        return sb.toString();
    }

    /**
     * Reads the stored text. Lines saved before labels existed have four parts and are read with no label; lines
     * saved before private copies existed have five parts and are read with no copy; lines saved before the sort
     * orders existed have six and are read with no date and no size. A copy name that is not one the app makes is
     * dropped, and a date or size that is not a number reads as not known. Broken lines are skipped; a longer list
     * than MAX is cut to MAX.
     */
    public static RecentList fromStored(String text) {
        RecentList r = new RecentList();
        if (text == null || text.isEmpty()) return r;
        for (String line : text.split("\n")) {
            String[] f = line.split("\t", -1);
            if ((f.length < 4 || f.length > 9) || f[0].isEmpty()) continue;
            if (r.items.size() >= MAX) break;
            String label = f.length >= 5 ? unesc(f[4]) : "";
            String copy = f.length >= 6 ? unesc(f[5]) : "";
            if (!RecentCopies.isSafeName(copy)) copy = "";
            long addedAt = f.length >= 8 ? number(f[6]) : 0L;
            long sizeBytes = f.length >= 8 ? number(f[7]) : 0L;
            long modifiedAt = f.length >= 9 ? number(f[8]) : 0L;
            r.items.add(new Entry(unesc(f[0]), unesc(f[1]), unesc(f[2]), "1".equals(f[3]), label, copy,
                    addedAt, sizeBytes, modifiedAt));
        }
        return r;
    }

    /**
     * The folder shown for a file, from its document id such as "primary:Download/sub/report.xlsx": the
     * folders in the path without the device prefix and the file name, e.g. "Download/sub". Empty when none.
     */
    public static String folderOf(String docId) {
        if (docId == null) return "";
        String path = docId;
        int colon = path.indexOf(':');
        if (colon >= 0) path = path.substring(colon + 1);
        String[] parts = path.split("/");
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < parts.length - 1; i++) {
            if (parts[i].isEmpty()) continue;
            if (sb.length() > 0) sb.append('/');
            sb.append(parts[i]);
        }
        return sb.toString();
    }

    /**
     * The path shown under a file's title: its folder, then its own name, e.g. "Download/تقارير/نقاط.xlsx".
     * Empty parts and leading slashes are dropped, and the phone's main storage root is left out, so
     * "/storage/emulated/0/Download" shows as "Download". With no folder, only the name is shown.
     */
    public static String pathOf(String folder, String name) {
        String dir = shortFolder(folder == null ? "" : folder);
        String file = name == null ? "" : name;
        return dir.isEmpty() ? file : dir + "/" + file;
    }

    /** A folder with empty parts dropped and the main storage root removed; empty when only the root is left. */
    static String shortFolder(String folder) {
        StringBuilder sb = new StringBuilder();
        for (String part : folder.split("/")) {
            if (part.isEmpty()) continue;
            if (sb.length() > 0) sb.append('/');
            sb.append(part);
        }
        String joined = sb.toString();
        for (String root : STORAGE_ROOTS) {
            if (joined.equals(root)) return "";
            if (joined.startsWith(root + "/")) return joined.substring(root.length() + 1);
        }
        return joined;
    }

    /** A typed label without control characters, trimmed and cut to MAX_LABEL; null when nothing is left. */
    static String cleanLabel(String typed) {
        if (typed == null) return null;
        StringBuilder sb = new StringBuilder();
        for (char c : typed.trim().toCharArray()) sb.append(c < 0x20 ? ' ' : c);
        String s = sb.toString().trim();
        if (s.isEmpty()) return null;
        if (s.length() <= MAX_LABEL) return s;
        int cut = MAX_LABEL;
        if (Character.isHighSurrogate(s.charAt(cut - 1))) cut--;
        return s.substring(0, cut).trim();
    }

    /** A stored number, or 0 when it is not one. */
    static long number(String s) {
        try {
            long v = Long.parseLong(s.trim());
            return v < 0 ? 0L : v;
        } catch (NumberFormatException ex) {
            return 0L;
        }
    }

    static String esc(String s) {
        return s.replace("\\", "\\\\").replace("\t", "\\t").replace("\n", "\\n");
    }

    static String unesc(String s) {
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < s.length(); i++) {
            char c = s.charAt(i);
            if (c == '\\' && i + 1 < s.length()) {
                char n = s.charAt(++i);
                sb.append(n == 't' ? '\t' : n == 'n' ? '\n' : n);
            } else {
                sb.append(c);
            }
        }
        return sb.toString();
    }
}
