package com.hyv.excelviewer.docx;

/**
 * Where a floating object sits on the page and how it stacks. Shared by the drawn shapes and the pictures, so both
 * are placed by one rule. Sizes and offsets are in points, measured from the page's top left corner. Pure data, so the
 * host can check the same numbers another renderer gives the same file.
 */
public class Placement {
    /** Size in points. */
    public float w, h;
    /** Horizontal offset from the reference edge, NaN when the file gives none. */
    public float posX = Float.NaN;
    /** True when the horizontal place counts from the page edge, else from the text margin. */
    public boolean posFromPage;
    /** -1 not given, 0 left, 1 centre, 2 right. */
    public int hAlign = -1;
    /** Vertical offset in points; posYRef says what it counts from. */
    public float posY;
    /** Where the vertical place counts from: 0 the paragraph holding the anchor, 1 the page edge, 2 the top margin. */
    public int posYRef;
    /** -1 not given, 0 top, 1 centre, 2 bottom: the object is aligned in that frame instead of offset inside it. */
    public int vAlign = -1;
    /** True when the file floats the object at a place of its own instead of running it with the text. */
    public boolean anchored;
    /** True when the file puts the object behind the text instead of over it. */
    public boolean behind;
    /** The object's place in the stack: a higher number is nearer the reader. */
    public int zOrder;
}
