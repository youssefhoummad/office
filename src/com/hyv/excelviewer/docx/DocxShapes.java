package com.hyv.excelviewer.docx;

import com.hyv.excelviewer.Colours;
import java.util.ArrayList;
import java.util.Collections;
import java.util.List;
import org.w3c.dom.Element;
import org.w3c.dom.Node;

/**
 * The drawn shapes and text boxes of a Word paragraph: modern DrawingML (wps shapes, wpg groups, inside w:drawing, also
 * through mc:AlternateContent) and the VML text boxes of older files. Each shape keeps its preset form, fill, outline,
 * size, rotation and the text inside it. Pictures are not here (DocxImages reads them). Only data: the view draws it.
 */
public final class DocxShapes {

    /** The mark a bulleted paragraph of a text box shows, as Word draws it. */
    private static final String BULLET = "\u2022";
    private static final double EMU_PER_PT = 12700.0;
    private static final int MAX_SHAPES = 40;
    private static final int MAX_DEPTH = 4;
    private static final int MAX_TEXT = 6000;

    private DocxShapes() {}

    /** One shape: its geometry name, colours, size and place in points, and its text. A group holds its children. */
    public static final class Shape extends Placement {
        /** The preset name: rect, roundRect, ellipse, triangle, line, rightArrow, ... or "group". */
        public String kind;
        /** The chart this shape holds, read by the shared chart reader; null for anything that is not a chart. */
        public com.hyv.excelviewer.chart.ChartModel chart;
        /** The shape's own first adjustment (a:avLst gd name="adj"), or NaN when the file gives none: the preset
         *  geometry uses it for its proportions, such as how deep a star's points cut in. */
        public double adj = Double.NaN;
        public org.w3c.dom.Element presetElement, customElement;
        /** Six hex digits, or null for no fill. */
        /** The outline a pict shape carries itself, as x,y pairs in 0..1 of its box; null for a preset shape. */
        public float[] poly;

        public String fill;
        /** Six hex digits, or null for no outline. */
        public String stroke;
        public float strokePt = 0.75f;
        /** The join of the outline: 0 round (Word's default), 1 miter, 2 bevel. */
        public int join;
        public float x;
        public float y;
        public float rot;
        public boolean flipH;
        public boolean flipV;
        /** An arrowhead at the start (head) or at the end (tail) of a line. */
        public boolean arrowStart;
        public boolean arrowEnd;
        /** The paragraphs of the text inside the shape. */
        public final List<String> text = new ArrayList<>();
        /**
         * The runs of each paragraph when the file marks them apart, one list per paragraph of {@link #text}: a word
         * set in red inside a line of white keeps its own colour instead of taking the shape's. Empty when the shape
         * writes no runs, and then {@link #text} is drawn as one.
         */
        public final List<List<Run>> runs = new ArrayList<>();

        /** One run of a paragraph: its words, and the colour, weight and size the file gives it. */
        public static final class Run {
            public String text = "";
            /** Six hex digits, or null when the run takes the shape's own colour. */
            public String hex;
            public boolean bold;
            /** The run's own size in points, or 0 when it takes the shape's. */
            public float sizePt;
        }
        public boolean rtl;
        /** 0 left (or start), 1 centred, 2 right. */
        public int align;
        /** The text colour of the first run when the file gives one, else null (automatic). */
        public String textHex;
        /** A PAGE field inside the box: the view replaces it with the page's own number. */
        public static final char PAGE_MARK = '\u0001';
        /** A NUMPAGES field inside the box: the view replaces it with the number of pages. */
        public static final char NUMPAGES_MARK = '\u0002';
        public float sizePt = 11;
        public boolean bold;
        public final List<Shape> children = new ArrayList<>();
        /**
         * The image bytes of a picture inside a group, else null. A group's picture is placed by the group at its own
         * box, so it is not drawn as a picture of the paragraph; without this it was drawn at the group's whole box.
         */
        public byte[] picture;
        /**
         * Where the text sits in the box: 0 at the top, 1 centred, 2 at the bottom, from the box's own anchor. The
         * insets are the box's own, in points; Word's defaults stand when the file gives none.
         */
        public int vAnchor;
        public float insetL = 7.2f;
        public float insetT = 3.6f;
        public float insetR = 7.2f;
        public float insetB = 3.6f;

        /**
         * Take the form of the newer drawing this pict stands in for: the preset it is drawn from, its adjustment, its
         * fill and its outline. The box and the offset stay the pict's own, which are the numbers the file writes for
         * the older form. A pict has no way of naming a preset, so a star written that way reads as a rectangle.
         */
        void formOf(Shape newer) {
            if (newer == null || newer.kind == null) return;
            if (!"rect".equals(kind)) return;
            if (poly != null) return;
            if ("rect".equals(newer.kind) || "group".equals(newer.kind)) return;
            kind = newer.kind;
            adj = newer.adj;
            presetElement = newer.presetElement;
            customElement = newer.customElement;
            fill = newer.fill;
            stroke = newer.stroke;
            strokePt = newer.strokePt;
            join = newer.join;
        }

        public Shape(String kind) {
            this.kind = kind;
            // A shape the file gives no size keeps the default box, as before.
            w = 150;
            h = 60;
        }

        public boolean isLine() {
            return kind.contains("onnector") || "line".equals(kind) || "straightConnector1".equals(kind);
        }

        public boolean hasText() {
            for (String t : text) if (!t.isEmpty()) return true;
            return false;
        }
    }

    /** The w:drawing elements under a run, taking the Choice of an AlternateContent (else its Fallback). */
    static List<Element> drawings(Element run) {
        List<Element> out = new ArrayList<>();
        scan(run, out, 0);
        return out;
    }

    private static void scan(Element e, List<Element> out, int depth) {
        if (depth > 8) return;
        for (Element c : DocxTree.children(e)) {
            String n = c.getLocalName();
            if ("drawing".equals(n)) {
                out.add(c);
            } else if ("AlternateContent".equals(n)) {
                Element pick = named(c, "Choice");
                if (pick == null) pick = named(c, "Fallback");
                if (pick != null) scan(pick, out, depth + 1);
            } else if (!"pict".equals(n) && !"txbxContent".equals(n) && !"rPr".equals(n)) {
                scan(c, out, depth + 1);
            }
        }
    }

    /** The bytes of a picture the drawing names, or null when the file does not carry them. */
    public interface Bytes {
        byte[] bytes(String relId);
    }

    /** The shapes of one w:drawing, usually one; empty when it holds only pictures. */
    static List<Shape> parse(Element drawing, DocxReader.Theme theme) {
        return parse(drawing, theme, null);
    }

    /** The shapes of one w:drawing, with the pictures of a group resolved through the file's parts. */
    static List<Shape> parse(Element drawing, DocxReader.Theme theme, Bytes pics) {
        List<Shape> out = new ArrayList<>();
        try {
            Element holder = find(drawing, "wsp", 0);
            Element group = find(drawing, "wgp", 0);
            // The outer element wins: a group holds its shapes.
            Element top = group != null && (holder == null || isAbove(group, holder)) ? group : holder;
            if (top == null) {
                // A SmartArt diagram is a graphic frame of its own: the shapes Office saved for it live in a diagram
                // drawing part, reached from the diagram's data part. They are drawn as they are, not laid out here.
                List<Shape> diagram = diagram(drawing, theme, pics);
                if (diagram != null) {
                    out.addAll(diagram);
                    return out;
                }
                // A chart is not a wps shape: it is a graphic frame whose data lives in a chart part of its own.
                Shape chartShape = chart(drawing, pics);
                if (chartShape != null) out.add(chartShape);
                return out;
            }
            Element extent = find(drawing, "extent", 0);
            int[] count = {0};
            Shape s = "wgp".equals(top.getLocalName()) ? group(top, theme, 0, count, pics) : wsp(top, theme, count);
            if (s == null) return out;
            if (extent != null) {
                double cx = num(extent.getAttribute("cx"));
                double cy = num(extent.getAttribute("cy"));
                if (cx > 0 && cy > 0 && s.kind.equals("group")) {
                    rescaleGroup(s, (float) (cx / EMU_PER_PT), (float) (cy / EMU_PER_PT));
                } else if (cx > 0 && cy > 0) {
                    s.w = (float) (cx / EMU_PER_PT);
                    s.h = (float) (cy / EMU_PER_PT);
                }
            }
            Element anchor = named(drawing, "anchor");
            if (anchor != null) {
                s.anchored = true;
                String z = anchor.getAttribute("relativeHeight");
                if (z != null && !z.isEmpty()) {
                    try {
                        s.zOrder = Integer.parseInt(z.trim());
                    } catch (NumberFormatException ignored) {
                        s.zOrder = 0;
                    }
                }
                String behind = anchor.getAttribute("behindDoc");
                s.behind = "1".equals(behind) || "true".equalsIgnoreCase(behind);
                readPlace(anchor, s);
            }
            out.add(s);
        } catch (RuntimeException ex) {
            // A shape that cannot be read is left out; the rest of the file still shows.
            return new ArrayList<>();
        }
        return out;
    }

    /**
     * The place an anchor gives its shape: an offset inside a frame or an alignment in it, on both axes. The frame is
     * the page edge, the text margin box, or the paragraph holding the anchor.
     */
    static void readPlace(Element anchor, Placement s) {
        Element ph = named(anchor, "positionH");
        if (ph != null) {
            s.posFromPage = "page".equals(ph.getAttribute("relativeFrom"));
            Element al = named(ph, "align");
            Element off = named(ph, "posOffset");
            if (al != null) {
                String a = al.getTextContent().trim();
                s.hAlign = "center".equals(a) ? 1 : "right".equals(a) || "outside".equals(a) ? 2 : 0;
            } else if (off != null) {
                s.posX = (float) (num(off.getTextContent().trim()) / EMU_PER_PT);
            }
        }
        Element pv = named(anchor, "positionV");
        if (pv != null) {
            String ref = pv.getAttribute("relativeFrom");
            // The page edge, the top margin, or the paragraph holding the anchor (the default).
            s.posYRef = "page".equals(ref) ? 1
                    : "margin".equals(ref) || "topMargin".equals(ref) || "bottomMargin".equals(ref) ? 2 : 0;
            Element al = named(pv, "align");
            Element off = named(pv, "posOffset");
            if (al != null) {
                String a = al.getTextContent().trim();
                s.vAlign = "center".equals(a) ? 1 : "bottom".equals(a) ? 2 : 0;
            } else if (off != null) {
                float y = (float) (num(off.getTextContent().trim()) / EMU_PER_PT);
                // An offset from the paragraph pushes the shape down only: a negative one is dropped, as before.
                s.posY = s.posYRef == 0 ? (float) Math.max(0, Math.min(500, y)) : y;
            }
        }
    }

    /** True when a is an ancestor of b. */
    private static boolean isAbove(Element a, Element b) {
        for (Node n = b.getParentNode(); n != null; n = n.getParentNode()) {
            if (n == a) return true;
        }
        return false;
    }

    private static void rescaleGroup(Shape g, float w, float h) {
        if (g.w <= 0 || g.h <= 0) {
            g.w = w;
            g.h = h;
            return;
        }
        float fx = w / g.w;
        float fy = h / g.h;
        g.w = w;
        g.h = h;
        scaleKids(g, fx, fy);
    }

    private static void scaleKids(Shape g, float fx, float fy) {
        for (Shape c : g.children) {
            c.x *= fx;
            c.y *= fy;
            c.w *= fx;
            c.h *= fy;
            scaleKids(c, fx, fy);
        }
    }

    private static Shape group(Element wgp, DocxReader.Theme theme, int depth, int[] count, Bytes pics) {
        Shape g = new Shape("group");
        if (depth >= MAX_DEPTH) return g;
        Element pr = named(wgp, "grpSpPr");
        Element xf = pr == null ? null : named(pr, "xfrm");
        double ox = 0, oy = 0, cx = 0, cy = 0, chx = 0, chy = 0, chw = 0, chh = 0;
        if (xf != null) {
            Element off = named(xf, "off");
            Element ext = named(xf, "ext");
            Element cho = named(xf, "chOff");
            Element che = named(xf, "chExt");
            if (off != null) { ox = num(off.getAttribute("x")); oy = num(off.getAttribute("y")); }
            if (ext != null) { cx = num(ext.getAttribute("cx")); cy = num(ext.getAttribute("cy")); }
            if (cho != null) { chx = num(cho.getAttribute("x")); chy = num(cho.getAttribute("y")); }
            if (che != null) { chw = num(che.getAttribute("cx")); chh = num(che.getAttribute("cy")); }
            g.rot = (float) (num(xf.getAttribute("rot")) / 60000.0);
        }
        if (cx > 0 && cy > 0) {
            g.w = (float) (cx / EMU_PER_PT);
            g.h = (float) (cy / EMU_PER_PT);
        }
        double sx = chw > 0 && cx > 0 ? cx / chw : 1;
        double sy = chh > 0 && cy > 0 ? cy / chh : 1;
        for (Element c : DocxTree.children(wgp)) {
            if (count[0] >= MAX_SHAPES) break;
            String n = c.getLocalName();
            Shape child = null;
            if ("wsp".equals(n)) child = wsp(c, theme, count);
            // A picture inside a group is a child like a shape: it keeps its own box, scaled by the group.
            else if ("pic".equals(n)) child = picture(c, pics, count);
            // A group inside a group is written grpSp, not wgp: the bar beside a label can live one level down, and
            // skipping it dropped a drawn element the page shows.
            else if ("wgp".equals(n) || "grpSp".equals(n)) child = group(c, theme, depth + 1, count, pics);
            if (child == null) continue;
            // Child positions are in the group's inner space; the group's own scale takes them to points.
            Element cpr = "wsp".equals(n) ? named(c, "spPr")
                    : "pic".equals(n) ? named(c, "spPr") : named(c, "grpSpPr");
            Element cxf = cpr == null ? null : named(cpr, "xfrm");
            Element coff = cxf == null ? null : named(cxf, "off");
            if (coff != null) {
                child.x = (float) ((num(coff.getAttribute("x")) - chx) * sx / EMU_PER_PT);
                child.y = (float) ((num(coff.getAttribute("y")) - chy) * sy / EMU_PER_PT);
            }
            Element cext = cxf == null ? null : named(cxf, "ext");
            if (cext != null) {
                child.w = (float) (num(cext.getAttribute("cx")) * sx / EMU_PER_PT);
                child.h = (float) (num(cext.getAttribute("cy")) * sy / EMU_PER_PT);
            }
            g.children.add(child);
        }
        return g;
    }

    /** A picture inside a group: its own box and its image, placed by the group like any other child. */
    /**
     * A SmartArt diagram in a Word drawing, as the shapes Office saved for it, or null when the drawing holds no
     * diagram. The drawing names the diagram's data part, and that part names the diagram drawing part: the shapes
     * Office last laid out, which sit from the drawing's own top-left corner. A diagram whose file carries no such
     * drawing says so in one line rather than drawing nothing.
     */
    private static List<Shape> diagram(Element drawing, DocxReader.Theme theme, Bytes pics) {
        Element relIds = find(drawing, "relIds", 0);
        if (relIds == null) return null;
        float fw = 0f, fh = 0f;
        Element extent = find(drawing, "extent", 0);
        if (extent != null) {
            double cx = num(extent.getAttribute("cx"));
            double cy = num(extent.getAttribute("cy"));
            if (cx > 0) fw = (float) (cx / EMU_PER_PT);
            if (cy > 0) fh = (float) (cy / EMU_PER_PT);
        }
        List<Shape> out = new ArrayList<>();
        Element tree = null;
        if (pics != null) {
            String dm = relOf(relIds, "dm");
            byte[] data = dm == null ? null : pics.bytes(dm);
            Element model = null;
            if (data != null) {
                try {
                    model = DocxReader.parseXml(data).getDocumentElement();
                } catch (Exception unreadable) {
                    model = null;
                }
            }
            Element modelExt = model == null ? null : find(model, "dataModelExt", 0);
            String rid = modelExt == null ? null : relOf(modelExt, "relId");
            byte[] bytes = rid == null ? null : pics.bytes(rid);
            if (bytes != null) {
                try {
                    Element root = DocxReader.parseXml(bytes).getDocumentElement();
                    tree = root == null ? null : find(root, "spTree", 0);
                } catch (Exception unreadable) {
                    tree = null;
                }
            }
        }
        int[] count = {0};
        if (tree != null) {
            for (Element child : elements(tree)) {
                String n = child.getLocalName();
                if (!"sp".equals(n) && !"grpSp".equals(n)) continue;
                Shape s = "grpSp".equals(n) ? group(child, theme, 0, count, pics) : wsp(child, theme, count);
                if (s == null) continue;
                Element spPr = named(child, "spPr");
                Element xf = spPr == null ? null : named(spPr, "xfrm");
                if (xf != null) {
                    Element off = named(xf, "off");
                    if (off != null) {
                        s.x = (float) (num(off.getAttribute("x")) / EMU_PER_PT);
                        s.y = (float) (num(off.getAttribute("y")) / EMU_PER_PT);
                    }
                }
                out.add(s);
            }
        }
        if (out.isEmpty()) {
            Shape note = new Shape("rect");
            note.w = fw > 0 ? fw : 200f;
            note.h = fh > 0 ? fh : 24f;
            note.align = 1;
            note.vAnchor = 1;
            note.sizePt = 10f;
            note.textHex = "6B6B6B";
            note.text.add("تعذّر عرض رسم SmartArt هنا.");
            out.add(note);
        }
        return out;
    }

    /** A relationship id on an element, found by local name whatever prefix the file writes it with. */
    private static String relOf(Element e, String local) {
        if (e == null) return null;
        for (int i = 0; i < e.getAttributes().getLength(); i++) {
            Node a = e.getAttributes().item(i);
            if (local.equals(a.getLocalName())) return a.getNodeValue();
        }
        String prefixed = e.getAttribute("r:" + local);
        return prefixed == null || prefixed.isEmpty() ? null : prefixed;
    }

    /** The element children of an element. */
    private static List<Element> elements(Element parent) {
        List<Element> out = new ArrayList<>();
        if (parent == null) return out;
        org.w3c.dom.NodeList list = parent.getChildNodes();
        for (int i = 0; i < list.getLength(); i++) {
            Node n = list.item(i);
            if (n instanceof Element) out.add((Element) n);
        }
        return out;
    }

    /** A chart in a drawing: its box from wp:extent, its data from the chart part the relationship names. */
    private static Shape chart(Element drawing, Bytes parts) {
        Element ref = find(drawing, "chart", 0);
        if (ref == null || parts == null) return null;
        String rid = null;
        for (int i = 0; i < ref.getAttributes().getLength(); i++) {
            org.w3c.dom.Node a = ref.getAttributes().item(i);
            if ("id".equals(a.getLocalName())) rid = a.getNodeValue();
        }
        if (rid == null) return null;
        byte[] data = parts.bytes(rid);
        if (data == null) return null;
        Element root;
        try {
            root = DocxReader.parseXml(data).getDocumentElement();
        } catch (Exception unreadable) {
            return null;
        }
        if (root == null) return null;
        Shape s = new Shape("chart");
        s.chart = com.hyv.excelviewer.chart.ChartReader.read(root, null);
        Element extent = find(drawing, "extent", 0);
        if (extent != null) {
            double cx = num(extent.getAttribute("cx"));
            double cy = num(extent.getAttribute("cy"));
            if (cx > 0 && cy > 0) {
                s.w = (float) (cx / EMU_PER_PT);
                s.h = (float) (cy / EMU_PER_PT);
            }
        }
        Element anchor = named(drawing, "anchor");
        if (anchor != null) {
            s.anchored = true;
            readPlace(anchor, s);
        }
        return s;
    }

    private static Shape picture(Element pic, Bytes pics, int[] count) {
        Shape s = new Shape("picture");
        count[0]++;
        if (pics != null) {
            Element blip = find(pic, "blip", 0);
            String id = blip == null ? null : blip.getAttribute("r:embed");
            if (id == null || id.isEmpty()) {
                for (int i = 0; blip != null && i < blip.getAttributes().getLength(); i++) {
                    Node a = blip.getAttributes().item(i);
                    if ("embed".equals(a.getLocalName())) { id = a.getNodeValue(); break; }
                }
            }
            if (id != null && !id.isEmpty()) s.picture = pics.bytes(id);
        }
        return s;
    }

    private static Shape wsp(Element wsp, DocxReader.Theme theme, int[] count) {
        count[0]++;
        Element spPr = named(wsp, "spPr");
        Element geom = spPr == null ? null : named(spPr, "prstGeom");
        String kind = geom == null ? "rect" : orElse(geom.getAttribute("prst"), "rect");
        Shape s = new Shape(kind);
        s.presetElement = geom;
        s.customElement = spPr == null ? null : named(spPr, "custGeom");
        if (geom != null) {
            // The preset's own adjustments: Word writes them as gd name="adj" (and adj2, adj3) in the geometry's
            // avLst. Without them a star draws with the preset's default proportions instead of the file's.
            org.w3c.dom.NodeList gds = geom.getElementsByTagName("a:gd");
            for (int gi = 0; gi < gds.getLength(); gi++) {
                org.w3c.dom.Node node = gds.item(gi);
                if (!(node instanceof Element)) continue;
                Element gd = (Element) node;
                if (!"adj".equals(gd.getAttribute("name"))) continue;
                String v = gd.getAttribute("fmla");
                if (v == null || !v.startsWith("val ")) continue;
                try {
                    s.adj = Double.parseDouble(v.substring(4).trim());
                } catch (NumberFormatException ignored) {
                    // A value the file writes badly keeps the preset's default.
                }
            }
        }
        Element xf = spPr == null ? null : named(spPr, "xfrm");
        if (xf != null) {
            Element ext = named(xf, "ext");
            if (ext != null) {
                double cx = num(ext.getAttribute("cx"));
                double cy = num(ext.getAttribute("cy"));
                if (cx >= 0 && cy >= 0 && (cx > 0 || cy > 0)) {
                    s.w = (float) (cx / EMU_PER_PT);
                    s.h = (float) (cy / EMU_PER_PT);
                }
            }
            s.rot = (float) (num(xf.getAttribute("rot")) / 60000.0);
            s.flipH = "1".equals(xf.getAttribute("flipH")) || "true".equals(xf.getAttribute("flipH"));
            s.flipV = "1".equals(xf.getAttribute("flipV")) || "true".equals(xf.getAttribute("flipV"));
        }
        // Fill and outline: the shape's own, else the style reference Word writes for a plain inserted shape.
        Element style = named(wsp, "style");
        String[] fill = colourOfFill(spPr, theme);
        if (fill == null && style != null && (spPr == null || named(spPr, "noFill") == null)) {
            Element ref = named(style, "fillRef");
            if (ref != null && !"0".equals(ref.getAttribute("idx"))) fill = new String[] {colourIn(ref, theme)};
        }
        s.fill = fill == null ? null : fill[0];
        Element ln = spPr == null ? null : named(spPr, "ln");
        String stroke = null;
        boolean strokeKnown = false;
        if (ln != null) {
            double w = num(ln.getAttribute("w"));
            if (w > 0) s.strokePt = (float) Math.max(0.25, Math.min(20, w / EMU_PER_PT));
            if (named(ln, "noFill") != null) {
                strokeKnown = true;
            } else if (named(ln, "solidFill") != null) {
                stroke = colourIn(named(ln, "solidFill"), theme);
                strokeKnown = true;
            }
            // The join the file asks for. Word strokes its shapes with a round join unless the file says otherwise,
            // which is what makes a star's ten points read as a scallop.
            if (named(ln, "miter") != null) s.join = 1;
            else if (named(ln, "bevel") != null) s.join = 2;
            else s.join = 0;
            Element tail = named(ln, "tailEnd");
            Element head = named(ln, "headEnd");
            s.arrowEnd = tail != null && arrowType(tail.getAttribute("type"));
            s.arrowStart = head != null && arrowType(head.getAttribute("type"));
        }
        if (!strokeKnown && style != null) {
            Element ref = named(style, "lnRef");
            if (ref != null && !"0".equals(ref.getAttribute("idx"))) stroke = colourIn(ref, theme);
        }
        s.stroke = stroke;
        if (s.isLine() && s.stroke == null && !strokeKnown) s.stroke = "000000";
        text(wsp, s);
        body(wsp, s);
        return s;
    }

    /**
     * Where the text of a text box sits inside it and how far it is inset: the box's bodyPr, which the file writes for
     * every shape. Word anchors the text at the top unless the box says otherwise, so a box with no anchor attribute
     * keeps the text at its top edge rather than in the middle.
     */
    private static void body(Element wsp, Shape s) {
        Element bodyPr = named(wsp, "bodyPr");
        // In a SmartArt drawing the body properties sit inside the body element, not on the shape itself.
        if (bodyPr == null) {
            Element txBody = named(wsp, "txBody");
            bodyPr = txBody == null ? null : named(txBody, "bodyPr");
        }
        if (bodyPr == null) return;
        String anchor = bodyPr.getAttribute("anchor");
        s.vAnchor = "ctr".equals(anchor) ? 1 : "b".equals(anchor) ? 2 : 0;
        s.insetL = insetOf(bodyPr, "lIns", s.insetL);
        s.insetT = insetOf(bodyPr, "tIns", s.insetT);
        s.insetR = insetOf(bodyPr, "rIns", s.insetR);
        s.insetB = insetOf(bodyPr, "bIns", s.insetB);
    }

    /** One inset of a text box in points; the file's default stands when it is missing or not a number. */
    private static float insetOf(Element bodyPr, String name, float fallback) {
        String v = bodyPr.getAttribute(name);
        if (v == null || v.isEmpty()) return fallback;
        double emu = num(v);
        if (emu < 0 || emu > 1000000) return fallback;
        return (float) (emu / EMU_PER_PT);
    }

    private static boolean arrowType(String t) {
        return t != null && !t.isEmpty() && !"none".equals(t);
    }

    /** {hex} for a solid fill, {null} never; null when the shape says nothing, a null hex array entry for no fill. */
    private static String[] colourOfFill(Element spPr, DocxReader.Theme theme) {
        if (spPr == null) return null;
        for (Element c : DocxTree.children(spPr)) {
            String n = c.getLocalName();
            if ("noFill".equals(n)) return new String[] {null};
            if ("solidFill".equals(n)) return new String[] {colourIn(c, theme)};
            if ("gradFill".equals(n)) {
                Element gs = find(c, "gs", 0);
                return new String[] {gs == null ? null : colourIn(gs, theme)};
            }
            if ("blipFill".equals(n) || "pattFill".equals(n)) return new String[] {"D9D9D9"};
        }
        return null;
    }

    /** The first colour element under holder as six hex digits, with its luminance changes, or null. */
    private static String colourIn(Element holder, DocxReader.Theme theme) {
        for (Element c : DocxTree.children(holder)) {
            String n = c.getLocalName();
            String hex = null;
            if ("srgbClr".equals(n)) {
                hex = WordFormat.hex(c.getAttribute("val"));
            } else if ("schemeClr".equals(n)) {
                String name = c.getAttribute("val");
                if ("tx1".equals(name)) name = "dk1";
                else if ("bg1".equals(name)) name = "lt1";
                else if ("tx2".equals(name)) name = "dk2";
                else if ("bg2".equals(name)) name = "lt2";
                else if ("phClr".equals(name)) name = "accent1";
                hex = theme == null ? null : theme.colour(name, null, null);
                if (hex == null) hex = fallbackScheme(name);
            } else if ("prstClr".equals(n)) {
                hex = presetColour(c.getAttribute("val"));
            } else if ("sysClr".equals(n)) {
                hex = WordFormat.hex(c.getAttribute("lastClr"));
            }
            if (hex == null) continue;
            double mod = 1, off = 0;
            for (Element m : DocxTree.children(c)) {
                String mn = m.getLocalName();
                double v = num(m.getAttribute("val")) / 100000.0;
                if ("lumMod".equals(mn)) mod = v;
                else if ("lumOff".equals(mn)) off = v;
            }
            return mod == 1 && off == 0 ? hex : luminance(hex, mod, off);
        }
        return null;
    }

    private static String fallbackScheme(String name) {
        if (name == null) return null;
        switch (name) {
            case "accent1": return "4472C4";
            case "accent2": return "ED7D31";
            case "accent3": return "A5A5A5";
            case "accent4": return "FFC000";
            case "accent5": return "5B9BD5";
            case "accent6": return "70AD47";
            case "dk1": return "000000";
            case "lt1": return "FFFFFF";
            default: return null;
        }
    }

    private static String presetColour(String v) {
        if (v == null) return null;
        switch (v) {
            case "black": return "000000";
            case "white": return "FFFFFF";
            case "red": return "FF0000";
            case "green": return "008000";
            case "blue": return "0000FF";
            case "yellow": return "FFFF00";
            case "gray": case "grey": return "808080";
            default: return null;
        }
    }

    /** The colour with its luminance multiplied and offset, as DrawingML's lumMod and lumOff do (in HSL). */
    static String luminance(String hex, double mod, double off) {
        int v = Integer.parseInt(hex, 16);
        double r = ((v >> 16) & 255) / 255.0, g = ((v >> 8) & 255) / 255.0, b = (v & 255) / 255.0;
        double max = Math.max(r, Math.max(g, b)), min = Math.min(r, Math.min(g, b));
        double l = (max + min) / 2, h = 0, s = 0;
        if (max != min) {
            double d = max - min;
            s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
            if (max == r) h = (g - b) / d + (g < b ? 6 : 0);
            else if (max == g) h = (b - r) / d + 2;
            else h = (r - g) / d + 4;
            h /= 6;
        }
        l = Math.max(0, Math.min(1, l * mod + off));
        double q = l < 0.5 ? l * (1 + s) : l + s - l * s;
        double p = 2 * l - q;
        int rr = (int) Math.round(255 * (s == 0 ? l : Colours.hue(p, q, h + 1.0 / 3)));
        int gg = (int) Math.round(255 * (s == 0 ? l : Colours.hue(p, q, h)));
        int bb = (int) Math.round(255 * (s == 0 ? l : Colours.hue(p, q, h - 1.0 / 3)));
        return String.format(java.util.Locale.ROOT, "%02X%02X%02X", rr, gg, bb);
    }

    /** The text of a text box: its paragraphs, the direction, alignment, size and colour of its first run. */
    private static void text(Element wsp, Shape s) {
        Element tx = find(wsp, "txbxContent", 0);
        if (tx != null) {
            readParagraphs(tx, s);
            return;
        }
        // A shape from a SmartArt drawing carries a DrawingML body instead: a:txBody with a:p paragraphs and a:r runs,
        // not a Word text box. Its words, sizes, weight, colour and alignment are read here the same way.
        Element body = named(wsp, "txBody");
        if (body == null) return;
        int total = 0;
        boolean first = true;
        for (Element para : DocxTree.children(body)) {
            if (!"p".equals(para.getLocalName())) continue;
            StringBuilder sb = new StringBuilder();
            List<Shape.Run> paraRuns = new ArrayList<>();
            Element paraPr = named(para, "pPr");
            if (paraPr != null && named(paraPr, "buChar") != null) sb.append(BULLET).append("  ");
            for (Element run : DocxTree.children(para)) {
                if (!"r".equals(run.getLocalName())) continue;
                StringBuilder words = new StringBuilder();
                for (Element t : DocxTree.children(run)) {
                    if ("t".equals(t.getLocalName()) && t.getTextContent() != null) words.append(t.getTextContent());
                }
                if (words.length() == 0) continue;
                Shape.Run r = new Shape.Run();
                r.text = words.toString();
                Element runPr = named(run, "rPr");
                if (runPr != null) {
                    String sz = runPr.getAttribute("sz");
                    if (sz != null && !sz.isEmpty()) {
                        try {
                            r.sizePt = Float.parseFloat(sz) / 100f;
                        } catch (NumberFormatException ignored) {
                            r.sizePt = 0f;
                        }
                    }
                    String bold = runPr.getAttribute("b");
                    r.bold = "1".equals(bold) || "true".equals(bold);
                    Element runFill = named(runPr, "solidFill");
                    if (runFill != null) {
                        try {
                            r.hex = colourIn(runFill, null);
                        } catch (RuntimeException ignored) {
                            r.hex = null;
                        }
                    }
                }
                paraRuns.add(r);
                sb.append(r.text);
            }
            s.runs.add(paraRuns);
            String words = sb.toString();
            if (total + words.length() > MAX_TEXT) words = words.substring(0, Math.max(0, MAX_TEXT - total));
            total += words.length();
            s.text.add(words);
            if (paraPr != null) {
                String algn = paraPr.getAttribute("algn");
                if ("ctr".equals(algn)) s.align = 1;
                else if ("r".equals(algn)) s.align = 2;
                if ("1".equals(paraPr.getAttribute("rtl"))) s.rtl = true;
            }
            for (int i = 0; i < words.length() && !s.rtl; i++) {
                char ch = words.charAt(i);
                if (ch >= 0x0590 && ch <= 0x08FF) s.rtl = true;
            }
            if (first && !words.isEmpty()) {
                first = false;
                for (Element run : DocxTree.children(para)) {
                    if (!"r".equals(run.getLocalName())) continue;
                    Element runPr = named(run, "rPr");
                    if (runPr != null) {
                        String sz = runPr.getAttribute("sz");
                        if (sz != null && !sz.isEmpty()) {
                            try {
                                s.sizePt = Float.parseFloat(sz) / 100f;
                            } catch (NumberFormatException ignored) {
                                // A size the file writes badly keeps the default.
                            }
                        }
                        String bold = runPr.getAttribute("b");
                        s.bold = "1".equals(bold) || "true".equals(bold);
                        Element fill = named(runPr, "solidFill");
                        if (fill != null) {
                            try {
                                String hex = colourIn(fill, null);
                                if (hex != null) s.textHex = hex;
                            } catch (RuntimeException ignored) {
                                // A theme colour with no theme to resolve it keeps the automatic colour.
                            }
                        }
                    }
                    break;
                }
            }
        }
    }

    private static void readParagraphs(Element tx, Shape s) {
        int total = 0;
        boolean first = true;
        for (Element p : DocxTree.children(tx)) {
            if (!"p".equals(p.getLocalName())) continue;
            StringBuilder sb = new StringBuilder();
            // A list inside a box carries its marker in the numbering, not in its text: without this the names of a
            // cover stand as a bare column where the desktop shows a bullet before each one.
            Element paraPr = named(p, "pPr");
            boolean bullet = paraPr != null && named(paraPr, "numPr") != null;
            if (bullet) sb.append(BULLET).append("  ");
            textOfFields(p, sb);
            String t = sb.toString();
            if (total + t.length() > MAX_TEXT) t = t.substring(0, Math.max(0, MAX_TEXT - total));
            total += t.length();
            s.text.add(t);
            Element pPr = named(p, "pPr");
            if (pPr != null) {
                Element bidi = named(pPr, "bidi");
                if (bidi != null && !"0".equals(val(bidi)) && !"false".equals(val(bidi))) {
                    s.rtl = true;
                }
                if (first) {
                    Element jc = named(pPr, "jc");
                    String v = jc == null ? "" : val(jc);
                    s.align = "center".equals(v) ? 1 : "right".equals(v) || "end".equals(v) ? 2 : 0;
                }
            }
            for (int i = 0; i < t.length() && !s.rtl; i++) {
                char ch = t.charAt(i);
                if (ch >= 0x0590 && ch <= 0x08FF) s.rtl = true;
            }
            if (first && !t.isEmpty()) {
                first = false;
                firstRun(p, s);
            }
            if (total >= MAX_TEXT) break;
        }
    }

    /**
     * The text of a paragraph in a box, with a page or page-count field standing as a mark for the view to fill in:
     * the cached result a field carries is the number of the page the file was saved on, so drawing it would put that
     * page's number on every page. Any other field keeps its cached result, which is the text the file shows.
     */
    private static void textOfFields(Element p, StringBuilder sb) {
        int depth = 0;
        StringBuilder instr = new StringBuilder();
        for (Element c : DocxTree.children(p)) {
            String n = c.getLocalName();
            if ("r".equals(n)) {
                Element fc = named(c, "fldChar");
                if (fc != null) {
                    // The kind of a field character is in fldCharType, not in val.
                    String t = attrOf(fc, "fldCharType");
                    if ("begin".equals(t)) {
                        depth++;
                        instr.setLength(0);
                    } else if ("separate".equals(t)) {
                        String what = instr.toString().toUpperCase(java.util.Locale.ROOT);
                        if (what.contains("NUMPAGES")) sb.append(Shape.NUMPAGES_MARK);
                        else if (what.contains("PAGE")) sb.append(Shape.PAGE_MARK);
                    } else if ("end".equals(t)) {
                        depth = Math.max(0, depth - 1);
                        instr.setLength(0);
                    }
                    continue;
                }
                Element it = named(c, "instrText");
                if (it != null) {
                    instr.append(it.getTextContent());
                    continue;
                }
                // A field's cached result is replaced by its mark, so it is not drawn as it stands.
                if (depth > 0 && (instr.toString().toUpperCase(java.util.Locale.ROOT).contains("PAGE"))) continue;
                textOf(c, sb);
                continue;
            }
            if ("fldSimple".equals(n)) {
                String what = String.valueOf(c.getAttribute("instr")).toUpperCase(java.util.Locale.ROOT);
                if (what.contains("NUMPAGES")) sb.append(Shape.NUMPAGES_MARK);
                else if (what.contains("PAGE")) sb.append(Shape.PAGE_MARK);
                else textOf(c, sb);
                continue;
            }
            textOf(c, sb);
        }
    }

    private static void firstRun(Element p, Shape s) {
        // The run that carries the words, not the run that only opens a field: the numeral of a page field is set by
        // the run that holds the result, and that run's size and colour are the ones the number is drawn in.
        Element carrying = null;
        for (Element r : DocxTree.children(p)) {
            if (!"r".equals(r.getLocalName())) continue;
            if (named(r, "fldChar") != null || named(r, "instrText") != null) continue;
            if (named(r, "t") != null) {
                carrying = r;
                break;
            }
        }
        for (Element r : DocxTree.children(p)) {
            if (!"r".equals(r.getLocalName())) continue;
            if (carrying != null && r != carrying) continue;
            Element rPr = named(r, "rPr");
            if (rPr == null) return;
            Element sz = named(rPr, "sz");
            Element szCs = named(rPr, "szCs");
            // A run marked right-to-left is drawn at its complex-script size, which is the size a page number in an
            // Arabic header takes: فوائد's numeral is 15pt that way and 18pt the other.
            Element rtlEl = named(rPr, "rtl");
            boolean rtlRun = rtlEl != null && !"0".equals(val(rtlEl)) && !"false".equals(val(rtlEl));
            Element use = (s.rtl || rtlRun) && szCs != null ? szCs : sz;
            if (use != null) {
                double hp = num(val(use));
                if (hp >= 4 && hp <= 400) s.sizePt = (float) (hp / 2);
            }
            Element col = named(rPr, "color");
            if (col != null) s.textHex = WordFormat.hex(val(col));
            Element b = named(rPr, s.rtl ? "bCs" : "b");
            s.bold = b != null && !"0".equals(val(b)) && !"false".equals(val(b));
            return;
        }
    }

    private static void textOf(Element e, StringBuilder sb) {
        for (Element c : DocxTree.children(e)) {
            String n = c.getLocalName();
            if ("t".equals(n)) sb.append(c.getTextContent());
            else if ("tab".equals(n)) sb.append(' ');
            else if ("br".equals(n) || "cr".equals(n)) sb.append('\n');
            else if ("pPr".equals(n) || "rPr".equals(n) || "del".equals(n) || "drawing".equals(n) || "pict".equals(n)
                    || "instrText".equals(n)) continue;
            else if ("AlternateContent".equals(n)) {
                Element pick = named(c, "Choice");
                if (pick == null) pick = named(c, "Fallback");
                if (pick != null) textOf(pick, sb);
            } else textOf(c, sb);
        }
    }

    /** The VML text box of an older file as a shape, or null when the element has no text box with text. */
    static Shape parseVml(Element pict) {
        try {
            for (Element c : DocxTree.children(pict)) {
                String n = c.getLocalName();
                if (!"rect".equals(n) && !"roundrect".equals(n) && !"oval".equals(n) && !"shape".equals(n)) continue;
                Element tx = find(c, "txbxContent", 0);
                if (tx == null) continue;
                Shape s = new Shape("oval".equals(n) ? "ellipse" : "roundrect".equals(n) ? "roundRect" : "rect");
                readParagraphs(tx, s);
                if (!s.hasText()) return null;
                String fill = strip(c.getAttribute("fillcolor"));
                s.fill = "f".equals(c.getAttribute("filled")) || "false".equals(c.getAttribute("filled")) ? null
                        : fill == null ? "FFFFFF" : fill;
                String stroke = strip(c.getAttribute("strokecolor"));
                s.stroke = "f".equals(c.getAttribute("stroked")) || "false".equals(c.getAttribute("stroked")) ? null
                        : stroke == null ? "000000" : stroke;
                String style = c.getAttribute("style");
                double w = styleNum(style, "width");
                double h = styleNum(style, "height");
                if (w > 0) s.w = (float) w;
                if (h > 0) s.h = (float) h;
                // An older file places its text box with a style: the margins are its offset, and the mso flags say
                // whether they count from the page edge or from the text margin.
                double ml = styleNum(style, "margin-left");
                double mt = styleNum(style, "margin-top");
                if (style.contains("position:absolute")) s.anchored = true;
                int zi = style.indexOf("z-index:");
                if (zi >= 0) {
                    int i = zi + 8;
                    StringBuilder zb = new StringBuilder();
                    while (i < style.length() && (Character.isDigit(style.charAt(i)) || style.charAt(i) == '-')) zb.append(style.charAt(i++));
                    try {
                        s.zOrder = Integer.parseInt(zb.toString());
                    } catch (NumberFormatException ignored) {
                        s.zOrder = 0;
                    }
                }
                // The frame the style measures in, whether it gives an offset or an alignment.
                s.posFromPage = style.contains("mso-position-horizontal-relative:page");
                s.posYRef = style.contains("mso-position-vertical-relative:page") ? 1
                        : style.contains("mso-position-vertical-relative:margin") ? 2 : 0;
                if (ml != 0 || mt != 0) {
                    s.posX = (float) ml;
                    s.posY = (float) Math.max(0, mt);
                }
                if (style.contains("mso-position-horizontal:center")) s.hAlign = 1;
                else if (style.contains("mso-position-horizontal:right")) s.hAlign = 2;
                if (style.contains("mso-position-vertical:center")) s.vAlign = 1;
                else if (style.contains("mso-position-vertical:bottom")) s.vAlign = 2;
                return s;
            }
        } catch (RuntimeException ex) {
            return null;
        }
        return null;
    }

    /**
     * Every VML shape a header or a footer draws, read from the older pict form the file keeps beside the newer one:
     * the rules of a frame, the box of a decoration, and the text box that sits inside it.
     *
     * <p>Each shape's box comes from its own style, in points: width, height, margin-left and margin-top. The mso flags
     * say which frame those margins count from, and a group scales its children by its own coordsize and coordorigin,
     * so a rule drawn at y=422 of a 312 tall group whose origin is 110 is the group's bottom edge.
     */
    static List<Shape> parseVmlShapes(Element pict) {
        List<Shape> out = new ArrayList<>();
        if (pict == null) return out;
        for (Element c : DocxTree.children(pict)) {
            Shape s = vmlShape(c, 0);
            if (s != null) out.add(s);
        }
        return out;
    }

    /**
     * The newer drawing form a pict shape keeps inside its o:gfxdata attribute: a zip holding one document, whose
     * wps:wsp names the preset the shape is drawn from (a:prstGeom), its adjustment, its fill and its outline. A pict
     * has no way of saying "ten point star", so without this every freeform in a header reads as a rectangle. The
     * pict's own box and offset stay the ones used: those are the numbers the file gives for the older form, and they
     * are the ones that matched فوائد's PDF.
     */
    private static void gfxFacts(Element e, Shape s) {
        String b64 = e.getAttribute("o:gfxdata");
        if (b64 == null || b64.isEmpty()) return;
        try {
            byte[] zip = android.util.Base64.decode(b64.replaceAll("\\s+", ""), android.util.Base64.DEFAULT);
            java.util.zip.ZipInputStream in = new java.util.zip.ZipInputStream(
                    new java.io.ByteArrayInputStream(zip));
            java.util.zip.ZipEntry entry;
            byte[] doc = null;
            while ((entry = in.getNextEntry()) != null) {
                if (!"document.xml".equals(entry.getName())) continue;
                java.io.ByteArrayOutputStream out = new java.io.ByteArrayOutputStream();
                byte[] buf = new byte[8192];
                int r;
                while ((r = in.read(buf)) > 0) out.write(buf, 0, r);
                doc = out.toByteArray();
                break;
            }
            in.close();
            if (doc == null) return;
            Element root = DocxReader.parseXml(doc).getDocumentElement();
            Element wsp = find(root, "wsp", 0);
            Element spPr = wsp == null ? null : find(wsp, "spPr", 0);
            if (spPr == null) return;
            Element geom = find(spPr, "prstGeom", 0);
            if (geom != null) {
                String prst = geom.getAttribute("prst");
                if (prst != null && !prst.isEmpty()) s.kind = prst;
                Element gd = find(geom, "gd", 0);
                if (gd != null) {
                    String fmla = gd.getAttribute("fmla");
                    if (fmla != null && fmla.startsWith("val ")) {
                        try {
                            s.adj = Double.parseDouble(fmla.substring(4).trim());
                        } catch (NumberFormatException ignored) {
                            // A value the file writes badly keeps the preset's default.
                        }
                    }
                }
            }
            String fill = gfxColour(find(spPr, "solidFill", 0));
            if (find(spPr, "noFill", 0) != null) s.fill = null;
            else if (fill != null) s.fill = fill;
            Element ln = find(spPr, "ln", 0);
            if (ln != null) {
                double w = num(ln.getAttribute("w"));
                if (w > 0) s.strokePt = (float) Math.max(0.25, Math.min(20, w / EMU_PER_PT));
                if (find(ln, "noFill", 0) != null) s.stroke = null;
                else {
                    String stroke = gfxColour(find(ln, "solidFill", 0));
                    if (stroke != null) s.stroke = stroke;
                }
                if (find(ln, "miter", 0) != null) s.join = 1;
                else if (find(ln, "bevel", 0) != null) s.join = 2;
                else s.join = 0;
            }
        } catch (Exception ignored) {
            // A blob the file writes badly leaves the pict's own attributes in charge.
        }
    }

    /** A colour inside a newer form's fill or outline, as hex: the shape's own, or the theme slot Word names. */
    private static String gfxColour(Element fill) {
        if (fill == null) return null;
        Element srgb = find(fill, "srgbClr", 0);
        if (srgb != null) {
            String v = srgb.getAttribute("val");
            return v == null || v.isEmpty() ? null : v.toUpperCase(java.util.Locale.ROOT);
        }
        Element scheme = find(fill, "schemeClr", 0);
        if (scheme != null) {
            String v = scheme.getAttribute("val");
            if ("bg1".equals(v) || "lt1".equals(v)) return "FFFFFF";
            if ("tx1".equals(v) || "dk1".equals(v)) return "000000";
        }
        return null;
    }

    private static Shape vmlShape(Element e, int depth) {
        if (depth > 2) return null;
        String n = e.getLocalName();
        if ("shapetype".equals(n)) return null;
        boolean group = "group".equals(n);
        if (!group && !"shape".equals(n) && !"rect".equals(n) && !"roundrect".equals(n)
                && !"oval".equals(n) && !"line".equals(n)) return null;
        // A v:shape that holds a picture is the picture, which the reader draws as a picture: drawing it here too
        // would put a white box with a black outline over every header's logo.
        if (find(e, "imagedata", 0) != null) return null;
        String kind = group ? "group" : "oval".equals(n) ? "ellipse"
                : "roundrect".equals(n) ? "roundRect" : "line".equals(n) ? "line" : "rect";
        Shape s = new Shape(kind);
        String style = e.getAttribute("style");
        double w = styleNum(style, "width"), h = styleNum(style, "height");
        if (w > 0) s.w = (float) w;
        if (h > 0) s.h = (float) h;
        s.anchored = style.contains("position:absolute");
        // The offset the file gives, in its own points. It counts from the frame the mso flags name, and the caller
        // places it; nothing here turns a right-to-left page into a left-to-right one.
        if (style.contains("margin-left:")) s.posX = (float) styleNum(style, "margin-left");
        if (style.contains("margin-top:")) s.posY = (float) styleNum(style, "margin-top");
        s.posFromPage = style.contains("mso-position-horizontal-relative:page");
        s.posYRef = style.contains("mso-position-vertical-relative:page") ? 1
                : style.contains("mso-position-vertical-relative:margin") ? 2 : 0;
        if (style.contains("mso-position-horizontal:center")) s.hAlign = 1;
        else if (style.contains("mso-position-horizontal:right")) s.hAlign = 2;
        else if (style.contains("mso-position-horizontal:left")) s.hAlign = 0;
        if (style.contains("mso-position-vertical:center")) s.vAlign = 1;
        else if (style.contains("mso-position-vertical:bottom")) s.vAlign = 2;
        else if (style.contains("mso-position-vertical:top")) s.vAlign = 0;
        int zi = style.indexOf("z-index:");
        if (zi >= 0) {
            int i = zi + 8;
            StringBuilder zb = new StringBuilder();
            while (i < style.length() && (Character.isDigit(style.charAt(i)) || style.charAt(i) == '-')) {
                zb.append(style.charAt(i++));
            }
            try {
                s.zOrder = Integer.parseInt(zb.toString());
            } catch (NumberFormatException ignored) {
                s.zOrder = 0;
            }
        }
        // A shape that names a shapetype is a text box: with no colour of its own it draws no box at all, which is what
        // فوائد's PDF shows, the number inside the star's frame and no second frame around it.
        boolean textBox = e.getAttribute("type").startsWith("#");
        String fill = vmlColour(e.getAttribute("fillcolor"));
        String stroke = vmlColour(e.getAttribute("strokecolor"));
        boolean filled = !"f".equals(e.getAttribute("filled")) && !"false".equals(e.getAttribute("filled"));
        boolean stroked = !"f".equals(e.getAttribute("stroked")) && !"false".equals(e.getAttribute("stroked"));
        s.fill = filled ? (fill != null ? fill : textBox ? null : "FFFFFF") : null;
        s.stroke = stroked ? (stroke != null ? stroke : textBox ? null : "000000") : null;
        // The join a pict asks for is not the join Word draws: فوائد's star writes joinstyle="miter" and Word renders
        // it with the round join, which is what turns its ten shallow points into the scalloped seal in its PDF.
        String joinStyle = "";
        s.join = "miter".equals(joinStyle) ? 1 : "bevel".equals(joinStyle) ? 2 : 0;
        double sw = ptOf(e.getAttribute("strokeweight"), 1);
        if (sw > 0) s.strokePt = (float) sw;
        // A freeform pict carries its own outline: o:connecttype="custom" lists the vertices of the polygon in the
        // shape's coordinate space, and Word draws those vertices rather than the preset the newer form names. The
        // star beside فوائد's page number is written that way: ten shallow points, not the preset's sharp star.
        Element vpath = find(e, "path", 0);
        if (vpath != null && "custom".equals(vpath.getAttribute("o:connecttype"))) {
            double[] cs2 = pair(e.getAttribute("coordsize"));
            double cs2W = cs2[0] > 0 ? cs2[0] : s.w, cs2H = cs2[1] > 0 ? cs2[1] : s.h;
            String locs = vpath.getAttribute("o:connectlocs");
            if (locs != null && !locs.isEmpty() && cs2W > 0 && cs2H > 0) {
                String[] parts = locs.split(";");
                List<Float> pts = new ArrayList<>();
                for (String part : parts) {
                    int comma = part.indexOf(',');
                    if (comma < 0) continue;
                    try {
                        pts.add((float) (num(part.substring(0, comma)) / cs2W));
                        pts.add((float) (num(part.substring(comma + 1)) / cs2H));
                    } catch (NumberFormatException ignored) {
                        // A vertex the file writes badly is dropped with the rest of the outline.
                    }
                }
                if (pts.size() >= 6) {
                    float[] poly = new float[pts.size()];
                    for (int i = 0; i < poly.length; i++) poly[i] = pts.get(i);
                    s.poly = poly;
                }
            }
        }
        Element tx = find(e, "txbxContent", 0);
        if (tx != null) readParagraphs(tx, s);
        // A freeform pict keeps the newer form of itself in o:gfxdata: a small zip whose document names the preset it is
        // drawn from and the colours it uses. The pict attributes alone call every freeform a rectangle, which is how the
        // ten point star around فوائد's page number came out as the square the user saw.
        if (!group) gfxFacts(e, s);
        if (!group) return s;
        double[] cs = pair(e.getAttribute("coordsize"));
        double[] co = pair(e.getAttribute("coordorigin"));
        double csW = cs[0] > 0 ? cs[0] : Math.max(1, s.w), csH = cs[1] > 0 ? cs[1] : Math.max(1, s.h);
        double sx = s.w / csW, sy = s.h / csH;
        for (Element k : DocxTree.children(e)) {
            String kn = k.getLocalName();
            if ("line".equals(kn)) {
                double[] f = pair(k.getAttribute("from")), t = pair(k.getAttribute("to"));
                Shape c = new Shape("line");
                c.x = (float) ((Math.min(f[0], t[0]) - co[0]) * sx);
                c.y = (float) ((Math.min(f[1], t[1]) - co[1]) * sy);
                c.w = (float) (Math.abs(t[0] - f[0]) * sx);
                c.h = (float) (Math.abs(t[1] - f[1]) * sy);
                c.flipH = f[0] > t[0];
                c.flipV = f[1] > t[1];
                String col = vmlColour(k.getAttribute("strokecolor"));
                c.stroke = col == null ? "000000" : col;
                double cw = ptOf(k.getAttribute("strokeweight"), 1);
                if (cw > 0) c.strokePt = (float) cw;
                s.children.add(c);
                continue;
            }
            Shape c = vmlShape(k, depth + 1);
            if (c == null) continue;
            // A child of a group carries its box in the group's own units, not in points.
            String ks = k.getAttribute("style");
            if (ks.contains("margin-left:")) c.x = (float) ((styleNum(ks, "margin-left") - co[0]) * sx);
            if (ks.contains("margin-top:")) c.y = (float) ((styleNum(ks, "margin-top") - co[1]) * sy);
            if (styleNum(ks, "width") > 0) c.w = (float) (styleNum(ks, "width") * sx);
            if (styleNum(ks, "height") > 0) c.h = (float) (styleNum(ks, "height") * sy);
            s.children.add(c);
        }
        return s;
    }

    /** A VML colour as six hex digits: "#e8b362", "white [3212]", "black", or null. */
    private static String vmlColour(String v) {
        if (v == null) return null;
        String s = v.trim();
        int sp = s.indexOf(' ');
        if (sp > 0) s = s.substring(0, sp);
        if (s.isEmpty()) return null;
        if (s.startsWith("#")) s = s.substring(1);
        String named = namedColour(s.toLowerCase());
        return named != null ? named : WordFormat.hex(s);
    }

    private static String namedColour(String v) {
        if ("white".equals(v)) return "FFFFFF";
        if ("black".equals(v)) return "000000";
        if ("red".equals(v)) return "FF0000";
        if ("blue".equals(v)) return "0000FF";
        if ("green".equals(v)) return "008000";
        if ("yellow".equals(v)) return "FFFF00";
        if ("gray".equals(v) || "grey".equals(v)) return "808080";
        if ("silver".equals(v)) return "C0C0C0";
        if ("maroon".equals(v)) return "800000";
        if ("navy".equals(v)) return "000080";
        if ("purple".equals(v)) return "800080";
        if ("teal".equals(v)) return "008080";
        if ("aqua".equals(v)) return "00FFFF";
        if ("lime".equals(v)) return "00FF00";
        if ("fuchsia".equals(v)) return "FF00FF";
        if ("olive".equals(v)) return "808000";
        return null;
    }

    /** A length in points from "1.5pt", "2", "0.02in" or "4px"; the fallback when the value is not a number. */
    private static double ptOf(String v, double fallback) {
        if (v == null || v.isEmpty()) return fallback;
        String s = v.trim();
        int i = 0;
        StringBuilder sb = new StringBuilder();
        if (i < s.length() && (s.charAt(i) == '-' || s.charAt(i) == '+')) sb.append(s.charAt(i++));
        while (i < s.length() && (Character.isDigit(s.charAt(i)) || s.charAt(i) == '.')) sb.append(s.charAt(i++));
        if (sb.length() == 0) return fallback;
        double n;
        try {
            n = Double.parseDouble(sb.toString());
        } catch (NumberFormatException ex) {
            return fallback;
        }
        String unit = s.substring(i).trim();
        if (unit.startsWith("px")) return n * 0.75;
        if (unit.startsWith("in")) return n * 72;
        if (unit.startsWith("cm")) return n * 72 / 2.54;
        if (unit.startsWith("mm")) return n * 72 / 25.4;
        return n;
    }

    /** A pair of numbers from "63530,312" or ",110"; a missing half counts as zero. */
    private static double[] pair(String v) {
        double[] out = new double[] {0, 0};
        if (v == null) return out;
        int comma = v.indexOf(',');
        if (comma < 0) {
            out[0] = num(v);
            return out;
        }
        out[0] = num(v.substring(0, comma));
        out[1] = num(v.substring(comma + 1));
        return out;
    }

    private static String strip(String v) {
        if (v == null || v.isEmpty()) return null;
        return WordFormat.hex(v.startsWith("#") ? v.substring(1) : v);
    }

    /** A VML length in points from "width:120pt", or 0. Only pt and px (taken as 0.75 pt) are read. */
    private static double styleNum(String style, String key) {
        if (style == null) return 0;
        int at = style.indexOf(key + ":");
        if (at < 0) return 0;
        int i = at + key.length() + 1;
        StringBuilder sb = new StringBuilder();
        if (i < style.length() && style.charAt(i) == '-') sb.append(style.charAt(i++));
        while (i < style.length() && (Character.isDigit(style.charAt(i)) || style.charAt(i) == '.')) sb.append(style.charAt(i++));
        if (sb.length() == 0 || "-".contentEquals(sb)) return 0;
        double v = Double.parseDouble(sb.toString());
        return style.startsWith("px", i) ? v * 0.75 : style.startsWith("in", i) ? v * 72 : v;
    }

    // ---- small DOM helpers --------------------------------------------------------------------------------

    private static Element named(Element e, String local) {
        for (Node c = e.getFirstChild(); c != null; c = c.getNextSibling()) {
            if (c instanceof Element && local.equals(c.getLocalName())) return (Element) c;
        }
        return null;
    }

    /** The first descendant with the local name, searching in document order, without going into text. */
    private static Element find(Element e, String local, int depth) {
        if (depth > 12) return null;
        for (Element c : DocxTree.children(e)) {
            if (local.equals(c.getLocalName())) return c;
            Element deeper = find(c, local, depth + 1);
            if (deeper != null) return deeper;
        }
        return null;
    }

    private static double num(String v) {
        if (v == null || v.isEmpty()) return 0;
        try {
            return Double.parseDouble(v.trim());
        } catch (NumberFormatException ex) {
            return 0;
        }
    }

    /** The attribute of a Word element with the given local name, whatever its prefix. */
    private static String attrOf(Element e, String local) {
        org.w3c.dom.NamedNodeMap m = e.getAttributes();
        for (int i = 0; m != null && i < m.getLength(); i++) {
            Node a = m.item(i);
            if (local.equals(a.getLocalName())) return a.getNodeValue();
        }
        return "";
    }

    /** The w:val of a Word element, whatever its prefix. */
    private static String val(Element e) {
        org.w3c.dom.NamedNodeMap m = e.getAttributes();
        for (int i = 0; m != null && i < m.getLength(); i++) {
            Node a = m.item(i);
            if ("val".equals(a.getLocalName())) return a.getNodeValue();
        }
        return "";
    }

    private static String orElse(String v, String d) {
        return v == null || v.isEmpty() ? d : v;
    }

    /** The shapes list with nothing in it. */
    static List<Shape> none() {
        return Collections.emptyList();
    }
}
