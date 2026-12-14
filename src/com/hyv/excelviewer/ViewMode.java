package com.hyv.excelviewer;

/**
 * View mode or edit mode for the whole screen. A file always opens in view mode. Only the edit button
 * starts editing; the back or done button leaves it. Touching the sheet, a cell, or the formula line
 * only selects and never changes the mode. Pure Java, so the rules can be checked on the host JVM.
 */
public final class ViewMode {

    public enum Mode { VIEW, EDIT }

    /** Things that can happen on the screen that might change the mode. */
    public enum Event {
        /** A tap on a cell of the grid. */
        TAP_CELL,
        /** A tap on the formula line (value bar). */
        TAP_VALUE_BAR,
        /** A selection change made by the grid, a search, a replace or an undo. */
        SELECTION_CHANGED,
        /** The edit button in the bottom bar. */
        EDIT_BUTTON,
        /** The back button while editing. */
        BACK,
        /** The done button in the bottom bar. */
        DONE,
        /** A new file was opened. */
        NEW_FILE
    }

    /**
     * The mode after an event. Only the edit button starts editing; back, done and a new file go to view mode;
     * taps and selection changes keep the mode as it is.
     */
    public static Mode next(Mode current, Event event) {
        switch (event) {
            case EDIT_BUTTON:
                return Mode.EDIT;
            case BACK:
            case DONE:
            case NEW_FILE:
                return Mode.VIEW;
            case TAP_CELL:
            case TAP_VALUE_BAR:
            case SELECTION_CHANGED:
            default:
                return current;
        }
    }

    /** What the system back button does: leave edit mode, close the open file, or leave the app. */
    public enum BackAction { EDIT_TO_VIEW, VIEW_TO_START, EXIT }

    /**
     * The back button. Editing goes back to view mode, the same as the done button. In view mode with a sheet open,
     * the file is closed and the start screen shows (the file stays in the recent list). On the start screen the
     * app is left to the system.
     */
    public static BackAction backAction(Mode mode, boolean sheetOpen) {
        if (mode == Mode.EDIT) return BackAction.EDIT_TO_VIEW;
        if (sheetOpen) return BackAction.VIEW_TO_START;
        return BackAction.EXIT;
    }

    private Mode mode = Mode.VIEW;

    public Mode get() { return mode; }

    public boolean isEditing() { return mode == Mode.EDIT; }

    /** Applies an event from the screen. */
    public void on(Event event) { mode = next(mode, event); }

    /** The edit button. */
    public void startEdit() { on(Event.EDIT_BUTTON); }

    /** The back or done button while editing. */
    public void stopEdit() { on(Event.DONE); }

    /** A new file was opened: it always starts in view mode. */
    public void reset() { on(Event.NEW_FILE); }

    /** Typed text is written to cells only in edit mode. */
    public boolean typingChangesCells() { return isEditing(); }

    /** Undo and redo change cells, so they are offered only in edit mode. */
    public boolean undoAllowed() { return isEditing(); }

    /** Tapping a cell opens the keyboard only in edit mode; in view mode it just selects the cell. */
    public boolean cellTapOpensKeyboard() { return isEditing(); }
}
