package com.hyv.excelviewer.math;

import org.w3c.dom.Element;
import org.w3c.dom.NodeList;

import java.util.ArrayList;
import java.util.List;

/**
 * Office Math Markup as a tree. The docx reader keeps one of these beside the paragraph's runs, so an equation can be
 * drawn as an equation instead of the flattened characters the text model carries.
 *
 * Every element the guide's files use is read: runs, fractions, super and sub scripts (apart and together), pre
 * scripts, radicals with a degree, n-ary operators with limits, delimiters that grow, matrices, equation arrays,
 * accents, bars, group characters, boxes, lower limits and functions. Anything else is kept as its text, which is the
 * safe fallback: an unknown construct reads as its own characters rather than disappearing.
 */
public final class Omml {

    public enum Kind { RUN, FRAC, SUP, SUB, SUBSUP, PRESUP, RAD, NARY, DELIM, MATRIX, EQARR, ACC, BAR, GROUPCHR, BOX, LIMLOW, FUNC, GROUP }

    public static class Node {
        public Kind kind;
        /** A run's words, or the operator character of a n-ary, an accent, a group character or a delimiter. */
        public String text = "";
        /** A run's own size in points, 0 when it takes the paragraph's. */
        public float sizePt;
        /** A run's own colour, 0 when it takes the paragraph's. */
        public int colour;
        public boolean bold, italic;
        /** The children in their order: the base, then a script, a limit, a degree or a denominator. */
        public final List<Node> items = new ArrayList<>();
        /** The rows of a matrix or an equation array, each row a list of cells. */
        public final List<List<Node>> rows = new ArrayList<>();
        /** An opening or closing delimiter, the position of an accent or a bar, and the marks of a fraction or radical. */
        public String beg = "", end = "";
        public int pos;
        public boolean hideDeg, barless;
    }

    private Omml() {
    }

    /** The tree's own characters, in reading order: what search, copy and a run without a formula still see. */
    public static String flat(Node n) {
        StringBuilder sb = new StringBuilder();
        flat(n, sb);
        return sb.toString();
    }

    private static void flat(Node n, StringBuilder sb) {
        if (n == null) return;
        if (n.kind == Kind.RUN) {
            if (n.text != null) sb.append(n.text);
            return;
        }
        if (n.kind == Kind.NARY && n.text != null) sb.append(n.text);
        for (Node kid : n.items) flat(kid, sb);
        for (List<Node> row : n.rows) for (Node cell : row) flat(cell, sb);
    }

    /** The first colour the tree's own runs set, 0 when none does. */
    public static int ink(Node n) {
        if (n == null) return 0;
        if (n.kind == Kind.RUN && n.colour != 0) return n.colour;
        for (Node kid : n.items) {
            int c = ink(kid);
            if (c != 0) return c;
        }
        for (List<Node> row : n.rows)
            for (Node cell : row) {
                int c = ink(cell);
                if (c != 0) return c;
            }
        return 0;
    }

    /** Whether any of the tree's own runs is bold. */
    public static boolean heavy(Node n) {
        if (n == null) return false;
        if (n.kind == Kind.RUN && n.bold) return true;
        for (Node kid : n.items) if (heavy(kid)) return true;
        for (List<Node> row : n.rows) for (Node cell : row) if (heavy(cell)) return true;
        return false;
    }

    /** The tree of one m:oMath element. */
    public static Node math(Element math) {
        Node group = new Node();
        group.kind = Kind.GROUP;
        for (Element child : children(math)) group.items.add(node(child));
        return group;
    }

    /** One math element as a node. Unknown elements keep their text so nothing vanishes. */
    private static Node node(Element e) {
        String name = local(e);
        Node n = new Node();
        switch (name) {
            case "r": {
                n.kind = Kind.RUN;
                n.text = textOf(e);
                if (System.getProperty("eq.probe") != null) {
                    StringBuilder kids = new StringBuilder();
                    for (Element c : children(e)) kids.append(local(c)).append(' ');
                    System.out.println("EQRKIDS '" + n.text + "' -> " + kids);
                }
                // Word sets a variable in italic and leaves a function name upright; m:nor and m:sty p say upright.
                n.italic = true;
                Element rPr = direct(e, "rPr");
                if (rPr != null) runStyle(rPr, n);
                Element mPr = direct(e, "rPr");
                if (mPr != null) mathStyle(mPr, n);
                if (direct(e, "nor") != null || (mPr != null && direct(mPr, "nor") != null)) {
                    n.italic = false;
                    n.bold = false;
                }
                return n;
            }
            case "f": {
                n.kind = Kind.FRAC;
                Element fPr = direct(e, "fPr");
                Element type = fPr == null ? null : direct(fPr, "type");
                n.barless = type != null && "noBar".equals(val(type));
                n.items.add(inner(e, "num"));
                n.items.add(inner(e, "den"));
                return n;
            }
            case "sSup":
                n.kind = Kind.SUP;
                n.items.add(inner(e, "e"));
                n.items.add(inner(e, "sup"));
                return n;
            case "sSub":
                n.kind = Kind.SUB;
                n.items.add(inner(e, "e"));
                n.items.add(inner(e, "sub"));
                return n;
            case "sSubSup":
                n.kind = Kind.SUBSUP;
                n.items.add(inner(e, "e"));
                n.items.add(inner(e, "sub"));
                n.items.add(inner(e, "sup"));
                return n;
            case "sPre":
                n.kind = Kind.PRESUP;
                n.items.add(inner(e, "sub"));
                n.items.add(inner(e, "sup"));
                n.items.add(inner(e, "e"));
                return n;
            case "rad": {
                n.kind = Kind.RAD;
                Element radPr = direct(e, "radPr");
                Element hide = radPr == null ? null : direct(radPr, "degHide");
                n.hideDeg = hide != null && ("1".equals(val(hide)) || val(hide).isEmpty());
                n.items.add(inner(e, "deg"));
                n.items.add(inner(e, "e"));
                return n;
            }
            case "nary": {
                n.kind = Kind.NARY;
                Element naryPr = direct(e, "naryPr");
                Element chr = naryPr == null ? null : direct(naryPr, "chr");
                n.text = chr == null ? "\u222B" : val(chr);
                if (n.text.isEmpty()) n.text = "\u222B";
                Element limLoc = naryPr == null ? null : direct(naryPr, "limLoc");
                // The value can come back with or without the m: prefix depending on how the parser is set up, so both
                // are read: a file that says subSup was being treated as undOvr, which stacked an integral's limits on
                // top of the sign instead of setting them beside it.
                String loc = val(limLoc);
                n.pos = "subSup".equals(loc) ? 1 : 0;
                n.items.add(inner(e, "sub"));
                n.items.add(inner(e, "sup"));
                n.items.add(inner(e, "e"));
                return n;
            }
            case "d": {
                n.kind = Kind.DELIM;
                Element dPr = direct(e, "dPr");
                n.beg = delim(dPr, "begChr", "(");
                n.end = delim(dPr, "endChr", ")");
                for (Element c : children(e)) if ("e".equals(local(c))) n.items.add(node(c));
                return n;
            }
            case "m": {
                n.kind = Kind.MATRIX;
                for (Element mr : children(e)) {
                    if (!"mr".equals(local(mr))) continue;
                    List<Node> row = new ArrayList<>();
                    for (Element c : children(mr)) if ("e".equals(local(c))) row.add(node(c));
                    n.rows.add(row);
                }
                return n;
            }
            case "eqArr": {
                n.kind = Kind.EQARR;
                for (Element c : children(e)) {
                    if (!"e".equals(local(c))) continue;
                    List<Node> row = new ArrayList<>();
                    row.add(node(c));
                    n.rows.add(row);
                }
                return n;
            }
            case "acc": {
                n.kind = Kind.ACC;
                Element accPr = direct(e, "accPr");
                Element chr = accPr == null ? null : direct(accPr, "chr");
                n.text = chr == null ? "\u0302" : val(chr);
                n.items.add(inner(e, "e"));
                return n;
            }
            case "bar": {
                n.kind = Kind.BAR;
                Element barPr = direct(e, "barPr");
                Element pos = barPr == null ? null : direct(barPr, "pos");
                n.pos = pos != null && "bot".equals(val(pos)) ? 1 : 0;
                n.items.add(inner(e, "e"));
                return n;
            }
            case "groupChr": {
                n.kind = Kind.GROUPCHR;
                Element gPr = direct(e, "groupChrPr");
                Element chr = gPr == null ? null : direct(gPr, "chr");
                n.text = chr == null ? "\u23DF" : val(chr);
                Element pos = gPr == null ? null : direct(gPr, "pos");
                n.pos = pos != null && "top".equals(val(pos)) ? 0 : 1;
                n.items.add(inner(e, "e"));
                return n;
            }
            case "borderBox":
                n.kind = Kind.BOX;
                n.items.add(inner(e, "e"));
                return n;
            case "limLow":
                n.kind = Kind.LIMLOW;
                n.items.add(inner(e, "e"));
                n.items.add(inner(e, "lim"));
                return n;
            case "func":
                n.kind = Kind.FUNC;
                n.items.add(inner(e, "fName"));
                n.items.add(inner(e, "e"));
                return n;
            case "oMathPara":
            case "oMath":
            case "e":
            case "num":
            case "den":
            case "sup":
            case "sub":
            case "lim":
            case "deg":
            case "fName": {
                n.kind = Kind.GROUP;
                for (Element c : children(e)) n.items.add(node(c));
                return n;
            }
            default: {
                // An element this reader does not know keeps its words rather than vanishing.
                n.kind = Kind.RUN;
                n.text = e.getTextContent() == null ? "" : e.getTextContent();
                return n;
            }
        }
    }

    private static Node inner(Element parent, String name) {
        Element e = direct(parent, name);
        if (e == null) return new Node() {{ kind = Kind.GROUP; }};
        Node n = new Node();
        n.kind = Kind.GROUP;
        for (Element c : children(e)) n.items.add(node(c));
        return n;
    }

    private static String delim(Element dPr, String which, String fallback) {
        if (dPr == null) return fallback;
        Element e = direct(dPr, which);
        if (e == null) return fallback;
        String v = val(e);
        return v == null ? fallback : v;
    }

    /** The words of a run: every m:t under it, in order. */
    private static String textOf(Element r) {
        StringBuilder sb = new StringBuilder();
        for (Element c : children(r)) if ("t".equals(local(c))) sb.append(c.getTextContent() == null ? "" : c.getTextContent());
        return sb.toString();
    }

    /** The run's own size, colour and face, from the w:rPr Word writes inside an m:r. */
    private static void runStyle(Element rPr, Node n) {
        for (Element c : children(rPr)) {
            String name = local(c);
            if ("sz".equals(name)) {
                try {
                    n.sizePt = Float.parseFloat(val(c)) / 2f;
                } catch (NumberFormatException ignored) {
                }
            } else if ("color".equals(name)) {
                String v = val(c);
                if (System.getProperty("eq.probe") != null)
                    System.out.println("EQRCOLOR node " + c.getNodeName() + " plain " + c.getAttribute("w:val")
                            + " val " + v + " attrs " + c.getAttributes().getLength());
                if (v != null && v.matches("[0-9A-Fa-f]{6}")) n.colour = 0xFF000000 | Integer.parseInt(v, 16);
            } else if ("b".equals(name)) {
                n.bold = !"0".equals(val(c)) && !"false".equals(val(c));
            } else if ("i".equals(name)) {
                n.italic = !"0".equals(val(c)) && !"false".equals(val(c));
            }
        }
    }

    /** The math properties of a run: m:rPr says p (plain), b (bold) and i (italic) in m:sty. */
    private static void mathStyle(Element rPr, Node n) {
        Element sty = direct(rPr, "sty");
        if (sty == null) return;
        String v = val(sty);
        if ("p".equals(v)) {
            n.italic = false;
            n.bold = false;
        } else if ("b".equals(v)) {
            n.bold = true;
            n.italic = false;
        } else if ("bi".equals(v)) {
            n.bold = true;
            n.italic = true;
        }
    }

    private static List<Element> children(Element parent) {
        List<Element> out = new ArrayList<>();
        if (parent == null) return out;
        NodeList list = parent.getChildNodes();
        for (int i = 0; i < list.getLength(); i++) {
            org.w3c.dom.Node n = list.item(i);
            if (n instanceof Element) out.add((Element) n);
        }
        return out;
    }

    private static Element direct(Element parent, String local) {
        for (Element e : children(parent)) if (local.equals(local(e))) return e;
        return null;
    }

    /**
     * An attribute by its own name, whatever prefix the document writes it with. getAttribute("w:val") returns nothing
     * on a namespace-aware parse, which silently dropped every colour, size and style flag Word writes on a run, and
     * every m:val on the math properties.
     */
    private static String val(Element e) {
        if (e == null) return "";
        org.w3c.dom.NamedNodeMap attrs = e.getAttributes();
        for (int i = 0; i < attrs.getLength(); i++) {
            org.w3c.dom.Node a = attrs.item(i);
            String name = a.getLocalName() != null ? a.getLocalName() : a.getNodeName();
            int colon = name.indexOf(':');
            if (colon >= 0) name = name.substring(colon + 1);
            if ("val".equals(name)) return a.getNodeValue() == null ? "" : a.getNodeValue();
        }
        return "";
    }

    private static String local(Element e) {
        String name = e.getLocalName();
        if (name != null) return name;
        name = e.getNodeName();
        int colon = name.indexOf(':');
        return colon < 0 ? name : name.substring(colon + 1);
    }
}
