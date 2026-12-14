package com.hyv.excelviewer;

/**
 * The decision after a member picks a file again from a recent entry that could not be opened: whether the picked
 * file is the same file (then its new address replaces the old one and it opens at once), or another file (then it
 * just opens as a new file and the old entry stays as it is). Pure Java, so it is checked on the host JVM.
 */
public final class RecentRelink {

    /** The text on the button under the note, which opens the system file picker. */
    public static final String BUTTON = "اختيار الملف من جديد";

    /** The note shown when the picked file is not the listed one. The old entry stays unchanged. */
    public static final String OTHER_FILE_NOTE = "هذا ليس الملف نفسه، فبقي الملف القديم في القائمة كما هو.";

    /** What happens to the listed entry after a pick. */
    public enum Choice { REPLACE_ENTRY, OPEN_ONLY }

    private RecentRelink() {}

    /**
     * REPLACE_ENTRY when the picked file has the listed file's name, and the same folder when both show one;
     * OPEN_ONLY otherwise. Names are compared as they are, without case changes.
     */
    public static Choice onPick(String listedName, String listedFolder, String pickedName, String pickedFolder) {
        String ln = listedName == null ? "" : listedName;
        String pn = pickedName == null ? "" : pickedName;
        if (ln.isEmpty() || !ln.equals(pn)) return Choice.OPEN_ONLY;
        String lf = listedFolder == null ? "" : listedFolder;
        String pf = pickedFolder == null ? "" : pickedFolder;
        if (!lf.isEmpty() && !pf.isEmpty() && !lf.equals(pf)) return Choice.OPEN_ONLY;
        return Choice.REPLACE_ENTRY;
    }
}
