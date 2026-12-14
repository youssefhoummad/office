package com.hyv.excelviewer;

/**
 * What happens when a new file is opened while the open one has unsaved edits. Pure logic, so the
 * three choices can be checked on the host JVM. The screen asks once and then follows the answer.
 */
public final class OpenChoice {

    /** The member's answer in the dialog. Dismissing the dialog counts as CANCEL. */
    public enum Choice { SAVE_COPY, DISCARD, CANCEL }

    /** The step the screen takes next. */
    public enum Next { OPEN, SAVE_THEN_OPEN, STAY }

    private OpenChoice() {}

    /** True when the member must be asked before the new file replaces the current one. */
    public static boolean mustAsk(boolean unsavedEdits) {
        return unsavedEdits;
    }

    /** The next step for an answer. Cancel keeps the current file and its edits. */
    public static Next after(Choice choice) {
        if (choice == Choice.SAVE_COPY) return Next.SAVE_THEN_OPEN;
        if (choice == Choice.DISCARD) return Next.OPEN;
        return Next.STAY;
    }
}
