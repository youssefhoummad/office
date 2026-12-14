package com.hyv.excelviewer.docx;

import java.io.IOException;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;
import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.NamedNodeMap;
import org.w3c.dom.Node;
import org.w3c.dom.NodeList;

/**
 * The pictures of a Word file: which drawings sit in which paragraph (inline and anchored), which media part each one
 * uses through the relationship file, and what the view shows for it. Floating position is not reproduced; an anchored
 * picture is shown in document order at its paragraph. Pure logic, so the host tests check it without Android. The
 * decoding is done by the screen, with the same capped decoder the spreadsheet pictures use.
 */
public final class DocxImages {
    private DocxImages() {
    }

    /** The most pictures shown for one document. Later references show a short note instead. */
    public static final int MAX_SHOWN = 200;

    /** The most media bytes kept from one document. Media past this budget is not kept; its pictures say too big. */
    public static final long MAX_MEDIA_BYTES = 50L * 1024 * 1024;

    /** A picture larger than this is not shown. Same limit as the spreadsheet pictures. */
    public static final long MAX_SHOW_BYTES = 8L * 1024 * 1024;

    /** The zip folder of the media parts. */
    public static final String MEDIA_PREFIX = "word/media/";

    /** The relationship part of the main text. */
    public static final String REL_PART = "word/_rels/document.xml.rels";

    /** The plain placeholder for a picture that is missing, has an unknown type, or cannot be decoded. */
    public static final String MSG_MISSING = "تعذّر قراءة هذه الصورة.";
    public static final String MSG_TOO_BIG = "الصورة كبيرة جدا، لا تظهر هنا.";
    public static final String MSG_OVER_LIMIT = "لا تظهر هذه الصورة، لأن الملف فيه أكثر من مئتي صورة.";

    private static final String REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";

    /** What the view does with one picture reference. */
    public enum Status { SHOW, MISSING, UNKNOWN_TYPE, TOO_BIG, OVER_LIMIT }

    /** A picture reference in document order: its relationship id, whether it floats, and where. */
    public static final class Ref {
        public final String rId;
        public final boolean anchored;
        /** Where the file floats the picture, null when it runs in the text. */
        public final Placement place;
        /** Width and height of the picture in EMU (914400 to an inch), 0 when the file does not say. */
        public final long cx;
        public final long cy;

        Ref(String rId, boolean anchored) {
            this(rId, anchored, 0, 0, null);
        }

        Ref(String rId, boolean anchored, long cx, long cy) {
            this(rId, anchored, cx, cy, null);
        }

        Ref(String rId, boolean anchored, long cx, long cy, Placement place) {
            this.rId = rId;
            this.anchored = anchored;
            this.cx = cx;
            this.cy = cy;
            this.place = place;
        }
    }

    /** One picture as the view gets it. The bytes are shared with the file contents and never written back. */
    public static final class Picture {
        public final Status status;
        /** The media part inside the file, for example word/media/image1.png. Null when there is none. */
        public final String part;
        /** "png", "jpeg", "gif" or "bmp" when shown, otherwise null. */
        public final String kind;
        /** The image bytes when shown, otherwise null. */
        public final byte[] bytes;
        public final boolean anchored;
        /** Where the file floats the picture, null when it runs in the text. */
        public final Placement place;
        /** Width and height in EMU as the drawing gives them, 0 when unknown. */
        public final long cx;
        public final long cy;

        Picture(Status status, String part, String kind, byte[] bytes, boolean anchored) {
            this(status, part, kind, bytes, anchored, 0, 0, null);
        }

        Picture(Status status, String part, String kind, byte[] bytes, boolean anchored, long cx, long cy) {
            this(status, part, kind, bytes, anchored, cx, cy, null);
        }

        Picture(Status status, String part, String kind, byte[] bytes, boolean anchored, long cx, long cy,
                Placement place) {
            this.status = status;
            this.part = part;
            this.kind = kind;
            this.bytes = bytes;
            this.anchored = anchored;
            this.cx = cx;
            this.cy = cy;
            this.place = place;
        }

        /** The plain note to show in place of the picture, or null when it is shown. */
        public String note() {
            return noteFor(status);
        }
    }

    /** The note for a picture that is not shown, or null for a shown one. Only the placeholder is decided here. */
    public static String noteFor(Status status) {
        switch (status) {
            case MISSING:
            case UNKNOWN_TYPE:
                return MSG_MISSING;
            case TOO_BIG:
                return MSG_TOO_BIG;
            case OVER_LIMIT:
                return MSG_OVER_LIMIT;
            default:
                return null;
        }
    }

    /**
     * True when a media part of this size may still be kept. The budget counts the media parts in zip order, so the
     * reader and the edit model keep the same parts.
     */
    public static boolean keepsMedia(long keptSoFar, long size) {
        return size >= 0 && keptSoFar + size <= MAX_MEDIA_BYTES;
    }

    /** The picture type from the bytes: png, jpeg, gif or bmp. Null for any other type, including a truncated file. */
    public static String kindOf(byte[] b) {
        if (b == null || b.length < 4) return null;
        if ((b[0] & 0xFF) == 0x89 && b[1] == 'P' && b[2] == 'N' && b[3] == 'G') return "png";
        if ((b[0] & 0xFF) == 0xFF && (b[1] & 0xFF) == 0xD8 && (b[2] & 0xFF) == 0xFF) return "jpeg";
        if (b[0] == 'G' && b[1] == 'I' && b[2] == 'F' && b[3] == '8') return "gif";
        if (b[0] == 'B' && b[1] == 'M' && b.length >= 26) return "bmp";
        return null;
    }

    /**
     * The relationship targets of the main text, by id, each resolved to a zip part name. An external target keeps
     * its own address (a link), so it is never read as a part. Throws the same refusal as the reader for a DTD.
     */
    public static Map<String, String> relations(byte[] rels) throws IOException {
        Map<String, String> out = new HashMap<>();
        if (rels == null) return out;
        Document doc = DocxReader.parseXml(rels);
        NodeList list = doc.getElementsByTagNameNS(REL_NS, "Relationship");
        if (list.getLength() == 0) list = doc.getElementsByTagNameNS("*", "Relationship");
        for (int i = 0; i < list.getLength(); i++) {
            Element r = (Element) list.item(i);
            String id = r.getAttribute("Id");
            if (id == null || id.isEmpty()) continue;
            boolean external = "External".equalsIgnoreCase(r.getAttribute("TargetMode"));
            out.put(id, external ? r.getAttribute("Target") : resolveTarget(r.getAttribute("Target")));
        }
        return out;
    }

    /**
     * A relationship target resolved against the word folder: "media/a.png" becomes "word/media/a.png", a target that
     * starts with a slash is taken from the package root, and "..", "." and empty parts are folded. Empty when the
     * target leaves the package or is missing.
     */
    static String resolveTarget(String target) {
        if (target == null) return "";
        String t = target.trim().replace('\\', '/');
        if (t.isEmpty()) return "";
        String full = t.startsWith("/") ? t.substring(1) : "word/" + t;
        List<String> out = new ArrayList<>();
        for (String seg : full.split("/")) {
            if (seg.isEmpty() || seg.equals(".")) continue;
            if (seg.equals("..")) {
                if (out.isEmpty()) return "";
                out.remove(out.size() - 1);
                continue;
            }
            out.add(seg);
        }
        return String.join("/", out);
    }

    /** The picture references under an element (a paragraph or a table), in document order. */
    public static List<Ref> refs(Element e) {
        List<Ref> out = new ArrayList<>();
        collect(e, out, 0);
        return out;
    }

    private static void collect(Element e, List<Ref> out, int depth) {
        if (depth > 64) return;
        for (Element c : DocxTree.children(e)) {
            if ("drawing".equals(c.getLocalName())) {
                drawing(c, out);
            } else {
                collect(c, out, depth + 1);
            }
        }
    }

    /** The blips of an inline or anchored drawing, each with its embed id. Other drawings give nothing. */
    private static void drawing(Element d, List<Ref> out) {
        for (Element c : DocxTree.children(d)) {
            String n = c.getLocalName();
            if (!"inline".equals(n) && !"anchor".equals(n)) continue;
            boolean anchored = "anchor".equals(n);
            long[] size = extent(c);
            Placement place = null;
            if (anchored) {
                place = new Placement();
                DocxShapes.readPlace(c, place);
                // A centred or bottom-aligned picture is placed by its own size, so the place carries the extent.
                place.w = (float) (size[0] / 12700.0);
                place.h = (float) (size[1] / 12700.0);
            }
            NodeList blips = c.getElementsByTagNameNS("*", "blip");
            for (int i = 0; i < blips.getLength(); i++) {
                Element blip = (Element) blips.item(i);
                // A picture that belongs to a group is drawn by the group at its own box inside it, not as a picture
                // of the paragraph at the group's whole box.
                if (inGroup(blip, c)) continue;
                String id = attrLocal(blip, "embed");
                if (id != null && !id.isEmpty()) out.add(new Ref(id, anchored, size[0], size[1], place));
            }
        }
    }

    /**
     * Resolves one reference. Every reference counts toward the limit of shown pictures, in document order. A part
     * that was skipped for the media budget is too big; a part that is absent or external is missing.
     */
    public static Picture resolve(Ref r, Map<String, String> rels, Map<String, byte[]> media, Set<String> skipped,
            int[] shown) {
        if (shown[0] >= MAX_SHOWN) {
            return new Picture(Status.OVER_LIMIT, null, null, null, r.anchored, r.cx, r.cy, r.place);
        }
        shown[0]++;
        String part = rels.get(r.rId);
        if (part == null || part.isEmpty()) {
            return new Picture(Status.MISSING, null, null, null, r.anchored, 0, 0, r.place);
        }
        byte[] bytes = media.get(part);
        if (bytes == null) {
            Status s = skipped.contains(part) ? Status.TOO_BIG : Status.MISSING;
            return new Picture(s, part, null, null, r.anchored, 0, 0, r.place);
        }
        String kind = kindOf(bytes);
        if (kind == null) return new Picture(Status.UNKNOWN_TYPE, part, null, null, r.anchored, 0, 0, r.place);
        if (bytes.length > MAX_SHOW_BYTES) return new Picture(Status.TOO_BIG, part, null, null, r.anchored, 0, 0, r.place);
        return new Picture(Status.SHOW, part, kind, bytes, r.anchored, r.cx, r.cy, r.place);
    }

    /** The size of a drawing from its extent element, in EMU. Zeros when the element is missing or not a number. */
    private static long[] extent(Element drawing) {
        for (Element c : DocxTree.children(drawing)) {
            if (!"extent".equals(c.getLocalName())) continue;
            try {
                long cx = Long.parseLong(attrLocal(c, "cx"));
                long cy = Long.parseLong(attrLocal(c, "cy"));
                if (cx > 0 && cy > 0 && cx < 100000000000L && cy < 100000000000L) return new long[] {cx, cy};
            } catch (RuntimeException ignored) {
                // A damaged size leaves the picture at its own proportions.
            }
        }
        return new long[] {0, 0};
    }

    /** True when the node sits under a group inside the drawing, so the group places it. */
    private static boolean inGroup(Node node, Element drawing) {
        for (Node n = node.getParentNode(); n != null && n != drawing; n = n.getParentNode()) {
            if (n instanceof Element) {
                String name = ((Element) n).getLocalName();
                if ("wgp".equals(name) || "grpSp".equals(name)) return true;
            }
        }
        return false;
    }

    private static String attrLocal(Element e, String localName) {
        NamedNodeMap map = e.getAttributes();
        for (int i = 0; i < map.getLength(); i++) {
            Node a = map.item(i);
            String n = a.getLocalName() != null ? a.getLocalName() : a.getNodeName();
            if (n.equals(localName)) return a.getNodeValue();
        }
        return null;
    }

}
