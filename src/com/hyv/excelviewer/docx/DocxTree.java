package com.hyv.excelviewer.docx;

import java.util.ArrayList;
import java.util.List;
import org.w3c.dom.Element;
import org.w3c.dom.Node;

/** The one walk over a Word document's XML tree: the element children of an element. */
public final class DocxTree {

    private DocxTree() {
    }

    /** The element children of an element, in document order. */
    public static List<Element> children(Element e) {
        List<Element> out = new ArrayList<>();
        for (Node c = e.getFirstChild(); c != null; c = c.getNextSibling()) {
            if (c instanceof Element) out.add((Element) c);
        }
        return out;
    }
}
