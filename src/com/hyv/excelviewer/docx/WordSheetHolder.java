package com.hyv.excelviewer.docx;

/**
 * The holder the Word page view recycles, without the view: it holds exactly one page's content at a time and replaces
 * all of it on every bind.
 *
 * The point of the class is the rule it enforces. A holder that is reused for another page must not be able to show
 * anything from the page before it, so bind() replaces the content as a whole and there is no field a caller can set
 * apart from it. The view holder on the phone is a shell around this: it asks what to show and draws that.
 */
public final class WordSheetHolder {
    private WordSheetContent content;
    /** The pictures the holder is currently holding a bitmap for, by key. Empty until the first bind. */
    private String[] held = new String[0];
    /** Bumped on every bind, so a late decode can be recognised and dropped. */
    private int token;

    /** Binds a page: the content replaces the last one completely, pictures included. */
    public void bind(WordSheetContent next) {
        content = next;
        held = next == null ? new String[0] : next.pictures.clone();
        token++;
    }

    /** The page being shown, or 0 when the holder is empty. */
    public int page() {
        return content == null ? 0 : content.page;
    }

    public int[] blocks() {
        return content == null ? new int[0] : content.blocks.clone();
    }

    /** The pictures the holder holds a bitmap for now. */
    public String[] pictures() {
        return held.clone();
    }

    /** True when the holder still holds a picture the bound page does not have: the stale-bitmap fault. */
    public boolean holdsStalePictures() {
        if (content == null) return held.length > 0;
        for (String key : held) {
            boolean found = false;
            for (String mine : content.pictures) {
                if (mine.equals(key)) {
                    found = true;
                    break;
                }
            }
            if (!found) return true;
        }
        return false;
    }

    /**
     * The token a decode carries: it changes on every bind, so a bitmap that lands late can be told apart from the one
     * the holder is waiting for and dropped instead of drawn over another page.
     */
    public int decodeToken() {
        return token;
    }

    /** True when a decode started under this token is still the one this holder is waiting for. */
    public boolean acceptsDecode(int startedWith) {
        return startedWith == token;
    }

    /** Drops the content and the bitmaps, for a holder that leaves the screen. */
    public void clear() {
        content = null;
        held = new String[0];
    }
}
