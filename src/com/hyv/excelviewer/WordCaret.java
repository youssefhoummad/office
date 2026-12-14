package com.hyv.excelviewer;

/**
 * The caret and the selection inside one paragraph of the Word preview: offsets in its text. A tap places the caret,
 * a long press selects a word, and dragging moves the end of the selection. The file is never changed. Pure logic,
 * so the host tests check it without an Android device.
 */
public final class WordCaret {
    private int caret = -1;
    private int anchor = -1;
    private int focus = -1;

    /** A tap places the caret at the offset and clears any selection. */
    public void tap(int offset, int length) {
        caret = WordText.clamp(offset, length);
        anchor = -1;
        focus = -1;
    }

    /** A selection from one offset to another, in either order. The caret goes to the end of it. */
    public void select(int from, int to, int length) {
        anchor = WordText.clamp(from, length);
        focus = WordText.clamp(to, length);
        caret = focus;
    }

    /** A drag moves the moving end of the selection. Does nothing without a selection. */
    public void extend(int offset, int length) {
        if (!hasSelection()) return;
        focus = WordText.clamp(offset, length);
        caret = focus;
    }

    /** A drag of one of the two handles: the start handle or the end handle, whichever is moved. */
    public void moveHandle(boolean startHandle, int offset, int length) {
        if (!hasSelection()) return;
        int o = WordText.clamp(offset, length);
        if (startHandle) {
            if (anchor <= focus) anchor = o; else focus = o;
        } else {
            if (focus >= anchor) focus = o; else anchor = o;
        }
        caret = focus;
    }

    /** True when a caret is placed. */
    public boolean hasCaret() {
        return caret >= 0;
    }

    /** The offset of the caret, or -1. */
    public int caret() {
        return caret;
    }

    /** True when the selection covers at least one character. */
    public boolean hasSelection() {
        return anchor >= 0 && focus >= 0 && anchor != focus;
    }

    /** The first selected offset, or -1 without a selection. */
    public int selectionFrom() {
        return hasSelection() ? Math.min(anchor, focus) : -1;
    }

    /** The end of the selection, exclusive, or -1 without a selection. */
    public int selectionTo() {
        return hasSelection() ? Math.max(anchor, focus) : -1;
    }

    /** Removes the caret and the selection. */
    public void clear() {
        caret = -1;
        anchor = -1;
        focus = -1;
    }

    /** After the text changed: the caret and selection are kept only while they fit the new length. */
    public void keepWithin(int length) {
        if (caret > length) caret = -1;
        if (anchor > length || focus > length) {
            anchor = -1;
            focus = -1;
        }
    }
}
