package com.hyv.excelviewer;

/**
 * Where the reader is in a Word file: the cursor (a block, and a cell for a table) and the selection, a range of
 * blocks from an anchor to the block under the finger. The file is never changed by moving them. Pure logic, so the
 * host tests check it without an Android device.
 */
public final class WordCursor {
    private int block = -1;
    private int row = -1;
    private int col = -1;
    private int anchor = -1;
    private int extent = -1;

    /** A tap moves the cursor and clears any selection. A cell is given as row and column; -1 for a paragraph. */
    public void tap(int blockIndex, int rowIndex, int colIndex) {
        block = blockIndex;
        row = rowIndex;
        col = colIndex;
        anchor = -1;
        extent = -1;
    }

    /** A long press starts a selection at this block; it also moves the cursor there. */
    public void startSelection(int blockIndex) {
        block = blockIndex;
        row = -1;
        col = -1;
        anchor = blockIndex;
        extent = blockIndex;
    }

    /** A drag moves the end of the selection to this block. Does nothing before a selection starts. */
    public void extendTo(int blockIndex) {
        if (anchor >= 0) extent = blockIndex;
    }

    /** True while a selection exists. A selection of one block still counts. */
    public boolean hasSelection() {
        return anchor >= 0 && extent >= 0;
    }

    /** True when the block is inside the selection. */
    public boolean isSelected(int blockIndex) {
        if (!hasSelection()) return false;
        return blockIndex >= Math.min(anchor, extent) && blockIndex <= Math.max(anchor, extent);
    }

    /** The first and last selected block, inclusive. Both are -1 without a selection. */
    public int selectionFrom() {
        return hasSelection() ? Math.min(anchor, extent) : -1;
    }

    public int selectionTo() {
        return hasSelection() ? Math.max(anchor, extent) : -1;
    }

    public int block() {
        return block;
    }

    public int row() {
        return row;
    }

    public int col() {
        return col;
    }

    public void clearSelection() {
        anchor = -1;
        extent = -1;
    }

    /** After the file changed: the cursor and selection are dropped when their block is gone. */
    public void keepWithin(int blockCount) {
        if (block >= blockCount) {
            tap(-1, -1, -1);
            return;
        }
        if (anchor >= blockCount || extent >= blockCount) clearSelection();
    }
}
