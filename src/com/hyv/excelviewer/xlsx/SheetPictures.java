package com.hyv.excelviewer.xlsx;

import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.Comparator;
import java.util.HashMap;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import org.w3c.dom.Element;
import org.w3c.dom.Node;
import org.w3c.dom.NodeList;

/**
 * The pictures a sheet already has in the file, read for display only. Only a plain picture counts: an image embedded in a
 * drawing part and anchored on the sheet. Shapes, charts, groups, linked pictures and anything else are left out. A damaged
 * drawing or picture is skipped and the sheet still opens. Nothing is drawn, changed or written here.
 */
public final class SheetPictures {
    private SheetPictures() {}

    /** The line shown when the sheet has no pictures. */
    public static final String NONE = "لا توجد صور في هذه الورقة";

    /** A picture larger than this is skipped. */
    static final int MAX_BYTES = 8 * 1024 * 1024;
    /** Most pictures kept for one sheet. */
    static final int MAX_PICTURES = 100;
    /** Most drawing parts followed from one sheet. */
    static final int MAX_DRAWINGS = 10;

    /** One picture: where it sits and the image bytes as stored in the file. */
    public static final class Picture {
        /** 0-based row and column of the top-left corner; -1 when the anchor has no cell (an absolute position). */
        public final int row, col;
        /** The image part inside the file, for example xl/media/image1.png. */
        public final String part;
        /** The image bytes. They are shared with the file contents and never written back. */
        public final byte[] bytes;

        Picture(int row, int col, String part, byte[] bytes) {
            this.row = row;
            this.col = col;
            this.part = part;
            this.bytes = bytes;
        }
    }

    private static final String REL_DRAWING = "/drawing", REL_IMAGE = "/image";
    private static final String[] ANCHORS = {"twoCellAnchor", "oneCellAnchor", "absoluteAnchor"};

    /**
     * The pictures of one sheet, in reading order (top to bottom, then left to right). A picture with no cell position
     * comes last. The sheet path is the part name of the sheet, for example xl/worksheets/sheet1.xml. Never throws.
     */
    public static List<Picture> read(Map<String, byte[]> entries, String sheetPath) {
        List<Picture> out = new ArrayList<>();
        if (entries == null || sheetPath == null) return out;
        try {
            byte[] rels = entries.get(relsPath(sheetPath));
            if (rels == null) return out;
            List<String> drawings = new ArrayList<>(relTargets(rels, dirOf(sheetPath), REL_DRAWING).values());
            for (int i = 0; i < drawings.size() && i < MAX_DRAWINGS; i++) {
                try {
                    out.addAll(readDrawing(entries, drawings.get(i)));
                } catch (Exception damaged) {
                    // A damaged or refused drawing part is skipped; the others are still read.
                }
            }
        } catch (Exception damaged) {
            return new ArrayList<>();
        }
        Collections.sort(out, new Comparator<Picture>() {
            @Override
            public int compare(Picture a, Picture b) {
                int ra = a.row < 0 ? Integer.MAX_VALUE : a.row, rb = b.row < 0 ? Integer.MAX_VALUE : b.row;
                if (ra != rb) return ra < rb ? -1 : 1;
                int ca = a.col < 0 ? Integer.MAX_VALUE : a.col, cb = b.col < 0 ? Integer.MAX_VALUE : b.col;
                return Integer.compare(ca, cb);
            }
        });
        if (out.size() > MAX_PICTURES) return new ArrayList<>(out.subList(0, MAX_PICTURES));
        return out;
    }

    /** The text for the position of a picture, in Modern Standard Arabic digits: "الصورة ١ من ٣". */
    public static String caption(int index, int total) {
        return "الصورة " + arabicDigits(index + 1) + " من " + arabicDigits(total);
    }

    /** A number written with Arabic-Indic digits. */
    public static String arabicDigits(int n) {
        String s = Integer.toString(n);
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < s.length(); i++) {
            char c = s.charAt(i);
            sb.append(c >= '0' && c <= '9' ? (char) ('٠' + (c - '0')) : c);
        }
        return sb.toString();
    }

    /** The pictures anchored in one drawing part. A drawing that declares a DTD or is damaged gives an exception. */
    private static List<Picture> readDrawing(Map<String, byte[]> entries, String drawingPath) throws Exception {
        List<Picture> out = new ArrayList<>();
        byte[] xml = entries.get(drawingPath);
        if (xml == null) return out;
        byte[] rels = entries.get(relsPath(drawingPath));
        Map<String, String> images = rels == null
                ? new HashMap<String, String>() : relTargets(rels, dirOf(drawingPath), REL_IMAGE);
        if (images.isEmpty()) return out;
        NodeList kids = Workbook.parseXml(xml).getDocumentElement().getChildNodes();
        for (int i = 0; i < kids.getLength(); i++) {
            Node n = kids.item(i);
            if (!(n instanceof Element) || !isAnyOf(local(n.getNodeName()), ANCHORS)) continue;
            Element anchor = (Element) n;
            Element pic = child(anchor, "pic");
            if (pic == null) continue; // a shape, chart, group or frame is not a plain picture
            Element blipFill = child(pic, "blipFill");
            Element blip = blipFill == null ? null : child(blipFill, "blip");
            if (blip == null) continue;
            String embed = embedId(blip);
            if (embed.isEmpty() || !images.containsKey(embed)) continue; // a linked or missing picture
            String part = images.get(embed);
            byte[] bytes = entries.get(part);
            if (bytes == null || bytes.length == 0 || bytes.length > MAX_BYTES || !isImage(bytes)) continue;
            int[] at = anchorCell(anchor);
            out.add(new Picture(at[0], at[1], part, bytes));
        }
        return out;
    }

    /** The row and column of the top-left corner; -1, -1 when the anchor has no cell position. */
    static int[] anchorCell(Element anchor) {
        if ("absoluteAnchor".equals(local(anchor.getNodeName()))) return new int[] {-1, -1};
        Element from = child(anchor, "from");
        if (from == null) return new int[] {-1, -1};
        int row = number(child(from, "row")), col = number(child(from, "col"));
        if (row < 0 || col < 0) return new int[] {-1, -1};
        return new int[] {row, col};
    }

    private static int number(Element e) {
        if (e == null) return -1;
        try {
            int v = Integer.parseInt(e.getTextContent().trim());
            return v >= 0 ? v : -1;
        } catch (NumberFormatException bad) {
            return -1;
        }
    }

    /** The embedded picture's relationship id. A linked picture has only a link attribute, which gives no id here. */
    private static String embedId(Element blip) {
        for (int i = 0; i < blip.getAttributes().getLength(); i++) {
            Node a = blip.getAttributes().item(i);
            if ("embed".equals(local(a.getNodeName()))) return a.getNodeValue();
        }
        return "";
    }

    /**
     * The targets of the relationships of one kind, keyed by relationship id, as part names. External targets are left
     * out, so only parts inside the file are followed.
     */
    static Map<String, String> relTargets(byte[] relsXml, String partDir, String typeSuffix) throws Exception {
        Map<String, String> out = new LinkedHashMap<>();
        NodeList rl = Workbook.parseXml(relsXml).getElementsByTagName("Relationship");
        for (int i = 0; i < rl.getLength(); i++) {
            Element r = (Element) rl.item(i);
            String target = r.getAttribute("Target");
            if (target.isEmpty() || !r.getAttribute("Type").endsWith(typeSuffix)) continue;
            if ("External".equalsIgnoreCase(r.getAttribute("TargetMode"))) continue;
            String id = r.getAttribute("Id");
            if (id.isEmpty() || out.containsKey(id)) continue;
            out.put(id, Workbook.partPath((target.startsWith("/") ? "" : "/" + partDir) + target));
        }
        return out;
    }

    /** The relationship part of a part, for example xl/worksheets/_rels/sheet1.xml.rels. */
    static String relsPath(String part) {
        int slash = part.lastIndexOf('/');
        return part.substring(0, slash + 1) + "_rels/" + part.substring(slash + 1) + ".rels";
    }

    /** The folder of a part with its trailing slash, for example xl/worksheets/. */
    static String dirOf(String part) {
        return part.substring(0, part.lastIndexOf('/') + 1);
    }

    /** True when the bytes start with the signature of a picture format a phone can show: PNG, JPEG, GIF or WebP. */
    static boolean isImage(byte[] b) {
        if (b.length >= 8 && b[0] == (byte) 0x89 && b[1] == 'P' && b[2] == 'N' && b[3] == 'G') return true;
        if (b.length >= 3 && b[0] == (byte) 0xFF && b[1] == (byte) 0xD8 && b[2] == (byte) 0xFF) return true;
        if (b.length >= 4 && b[0] == 'G' && b[1] == 'I' && b[2] == 'F' && b[3] == '8') return true;
        return b.length >= 12 && b[0] == 'R' && b[1] == 'I' && b[2] == 'F' && b[3] == 'F'
                && b[8] == 'W' && b[9] == 'E' && b[10] == 'B' && b[11] == 'P';
    }

    /** The first child element with this local name, or null. */
    static Element child(Element parent, String name) {
        for (Node n = parent.getFirstChild(); n != null; n = n.getNextSibling()) {
            if (n instanceof Element && name.equals(local(n.getNodeName()))) return (Element) n;
        }
        return null;
    }

    /** The name without its prefix: "xdr:pic" gives "pic". */
    static String local(String qname) {
        int colon = qname.indexOf(':');
        return colon < 0 ? qname : qname.substring(colon + 1);
    }

    private static boolean isAnyOf(String name, String[] names) {
        return Arrays.asList(names).contains(name);
    }
}
