package com.hyv.excelviewer;

/**
 * When the grid must be laid out and drawn again. Anything that can change what is on screen asks for a new pass:
 * a mode change (view or edit), a sheet shown or loaded, the screen shown with a file, a size change, a selection
 * change. The screen follows this rule after every such change, so the grid never stays on an old picture.
 * Pure Java, so the rule can be checked on the host JVM.
 */
public final class RedrawRule {

    /** The events that can change what the grid shows. */
    public enum Trigger { MODE_CHANGED, SHEET_LOADED, SCREEN_SHOWN, SIZE_CHANGED, SELECTION_CHANGED, NONE }

    private RedrawRule() {}

    /** True when the grid must be drawn again after this trigger. Only NONE asks for nothing. */
    public static boolean mustRedraw(Trigger t) {
        switch (t) {
            case MODE_CHANGED:
            case SHEET_LOADED:
            case SCREEN_SHOWN:
            case SIZE_CHANGED:
            case SELECTION_CHANGED:
                return true;
            case NONE:
            default:
                return false;
        }
    }
}
