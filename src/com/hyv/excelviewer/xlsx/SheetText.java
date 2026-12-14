package com.hyv.excelviewer.xlsx;

import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.Comparator;
import java.util.List;
import java.util.Map;
import org.w3c.dom.Element;
import org.w3c.dom.Node;

/**
 * The text of the text boxes and shapes a sheet already has in the file, read for display only. A text box is a shape the
 * file marks as one; any other shape with text is a shape. Only the text is kept, with the cell where it is anchored. Pictures,
 * charts, groups and frames are left out, and so is a shape with no text. A damaged drawing or shape is skipped and the sheet
 * still opens. Nothing is drawn, changed or written here.
 */
public final class SheetText {
    private SheetText() {}

    /** The two kinds of text the sheet can show. */
    public enum Kind { TEXT_BOX, SHAPE }

    /** The line shown when the sheet has no text boxes. */
    public static final String NO_TEXT_BOXES = "لا توجد مربعات نص في هذه الورقة";
    /** The line shown when the sheet has no shapes with text. */
    public static final String NO_SHAPES = "لا توجد أشكال تحتوي على نص في هذه الورقة";

    /** The text kept for one item; longer text is cut and ends with an ellipsis. */
    static final int MAX_CHARS = 2000;
    /** Most items kept for one sheet. */
    static final int MAX_ITEMS = 100;

    /** One text box or shape: its kind, where it sits, the drawing part it came from, and its text. */
    public static final class Item {
        public final Kind kind;
        /** 0-based row and column of the top-left corner; -1 when the anchor has no cell position. */
        public final int row, col;
        /** The drawing part inside the file, for example xl/drawings/drawing1.xml. */
        public final String part;
        /** The text, one line per paragraph. Never empty. */
        public final String text;

        Item(Kind kind, int row, int col, String part, String text) {
            this.kind = kind;
            this.row = row;
            this.col = col;
            this.part = part;
            this.text = text;
        }
    }

    private static final String REL_DRAWING = "/drawing";
    private static final String[] ANCHORS = {"twoCellAnchor", "oneCellAnchor", "absoluteAnchor"};

    /**
     * The text boxes and shapes with text of one sheet, in reading order (top to bottom, then left to right). An item with no
     * cell position comes last. The sheet path is the part name of the sheet, for example xl/worksheets/sheet1.xml. Never throws.
     */
    public static List<Item> read(Map<String, byte[]> entries, String sheetPath) {
        List<Item> out = new ArrayList<>();
        if (entries == null || sheetPath == null) return out;
        try {
            byte[] rels = entries.get(SheetPictures.relsPath(sheetPath));
            if (rels == null) return out;
            List<String> drawings = new ArrayList<>(
                    SheetPictures.relTargets(rels, SheetPictures.dirOf(sheetPath), REL_DRAWING).values());
            for (int i = 0; i < drawings.size() && i < SheetPictures.MAX_DRAWINGS; i++) {
                try {
                    out.addAll(readDrawing(entries, drawings.get(i)));
                } catch (Exception damaged) {
                    // A damaged or refused drawing part is skipped; the others are still read.
                }
            }
        } catch (Exception damaged) {
            return new ArrayList<>();
        }
        Collections.sort(out, new Comparator<Item>() {
            @Override
            public int compare(Item a, Item b) {
                int ra = a.row < 0 ? Integer.MAX_VALUE : a.row, rb = b.row < 0 ? Integer.MAX_VALUE : b.row;
                if (ra != rb) return ra < rb ? -1 : 1;
                int ca = a.col < 0 ? Integer.MAX_VALUE : a.col, cb = b.col < 0 ? Integer.MAX_VALUE : b.col;
                return Integer.compare(ca, cb);
            }
        });
        if (out.size() > MAX_ITEMS) return new ArrayList<>(out.subList(0, MAX_ITEMS));
        return out;
    }

    /** The items of one kind, in the order given. */
    public static List<Item> ofKind(List<Item> all, Kind kind) {
        List<Item> out = new ArrayList<>();
        if (all == null) return out;
        for (Item i : all) if (i.kind == kind) out.add(i);
        return out;
    }

    /** The one-line caption of an item, in Modern Standard Arabic digits: "مربع النص ١ من ٢" or "الشكل ١ من ٣". */
    public static String caption(Kind kind, int index, int total) {
        String name = kind == Kind.TEXT_BOX ? "مربع النص" : "الشكل";
        return name + " " + SheetPictures.arabicDigits(index + 1) + " من " + SheetPictures.arabicDigits(total);
    }

    /** The line shown when the sheet has none of this kind. */
    public static String none(Kind kind) {
        return kind == Kind.TEXT_BOX ? NO_TEXT_BOXES : NO_SHAPES;
    }

    /** The text boxes or shapes with text in one drawing part. A drawing that declares a DTD or is damaged gives an exception. */
    private static List<Item> readDrawing(Map<String, byte[]> entries, String drawingPath) throws Exception {
        List<Item> out = new ArrayList<>();
        byte[] xml = entries.get(drawingPath);
        if (xml == null) return out;
        Element root = Workbook.parseXml(xml).getDocumentElement();
        for (Element anchor : anchorsOf(root)) {
            try {
                Element sp = SheetPictures.child(anchor, "sp"); // a picture, chart, group or frame is not a shape
                if (sp == null) continue;
                Element txBody = SheetPictures.child(sp, "txBody");
                if (txBody == null) continue;
                String text = paragraphs(txBody);
                if (text.isEmpty()) continue;
                int[] at = SheetPictures.anchorCell(anchor);
                out.add(new Item(isTextBox(sp) ? Kind.TEXT_BOX : Kind.SHAPE, at[0], at[1], drawingPath, text));
            } catch (RuntimeException damaged) {
                // A damaged shape is skipped; the other shapes of the drawing are still read.
            }
        }
        return out;
    }

    /**
     * The anchors directly under the drawing root. An anchor that Excel wraps in an alternate-content block is read from one
     * branch only (the first choice, or else the fallback), so nothing is counted twice.
     */
    private static List<Element> anchorsOf(Element root) {
        List<Element> out = new ArrayList<>();
        for (Node n = root.getFirstChild(); n != null; n = n.getNextSibling()) {
            if (!(n instanceof Element)) continue;
            String name = SheetPictures.local(n.getNodeName());
            if (isAnyOf(name, ANCHORS)) {
                out.add((Element) n);
            } else if ("AlternateContent".equals(name)) {
                Element branch = SheetPictures.child((Element) n, "Choice");
                if (branch == null) branch = SheetPictures.child((Element) n, "Fallback");
                if (branch == null) continue;
                for (Node m = branch.getFirstChild(); m != null; m = m.getNextSibling()) {
                    if (m instanceof Element && isAnyOf(SheetPictures.local(m.getNodeName()), ANCHORS)) out.add((Element) m);
                }
            }
        }
        return out;
    }

    /** True when the file marks the shape as a text box (its non-visual properties say txBox). */
    private static boolean isTextBox(Element sp) {
        Element nv = SheetPictures.child(sp, "nvSpPr");
        Element c = nv == null ? null : SheetPictures.child(nv, "cNvSpPr");
        if (c == null) return false;
        String v = c.getAttribute("txBox");
        return "1".equals(v) || "true".equals(v);
    }

    /**
     * The text of a text body: the runs and fields of each paragraph joined, one line per paragraph, a line break kept.
     * Empty when the body has no text.
     */
    static String paragraphs(Element txBody) {
        List<String> lines = new ArrayList<>();
        for (Node n = txBody.getFirstChild(); n != null; n = n.getNextSibling()) {
            if (!(n instanceof Element) || !"p".equals(SheetPictures.local(n.getNodeName()))) continue;
            StringBuilder line = new StringBuilder();
            for (Node r = n.getFirstChild(); r != null; r = r.getNextSibling()) {
                if (!(r instanceof Element)) continue;
                String name = SheetPictures.local(r.getNodeName());
                if ("r".equals(name) || "fld".equals(name)) {
                    Element t = SheetPictures.child((Element) r, "t");
                    if (t != null) line.append(t.getTextContent());
                } else if ("br".equals(name)) {
                    line.append('\n');
                }
            }
            lines.add(line.toString());
        }
        return cleanText(String.join("\n", lines));
    }

    /** Drops control characters (tabs become spaces), trims, and cuts text longer than the limit. Empty when nothing is left. */
    static String cleanText(String s) {
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < s.length(); i++) {
            char c = s.charAt(i);
            if (c == '\n') sb.append(c);
            else if (c == '\t') sb.append(' ');
            else if (!Character.isISOControl(c)) sb.append(c);
        }
        String t = sb.toString().trim();
        if (t.codePointCount(0, t.length()) > MAX_CHARS) {
            t = t.substring(0, t.offsetByCodePoints(0, MAX_CHARS)) + "…";
        }
        return t;
    }

    private static boolean isAnyOf(String name, String[] names) {
        return Arrays.asList(names).contains(name);
    }
}
