package com.hyv.excelviewer.pptx;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.Enumeration;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;
import java.util.zip.ZipOutputStream;

/**
 * Appends one slide to a presentation and saves the result as a new file.
 *
 * <p>The file is never written over the one the reader opened. A presentation is a zip: a half-written zip is not a
 * smaller deck, it is a file nothing can open, so the original must survive any failure here. Everything is built in
 * memory, written to a temporary file beside the destination, and only then moved into place; a failure deletes the
 * temporary file and leaves the original exactly as it was.
 *
 * <p>What a new slide needs, and what this covers: its own part, its own relationship part pointing at the layout, a
 * relationship from the presentation part, an entry in the presentation's slide list, and a content-type override.
 * Missing any of those is a file PowerPoint and WPS answer with a repair prompt.
 */
public final class PptxWriter {

    private PptxWriter() {}

    private static final String SLIDE_TYPE =
            "application/vnd.openxmlformats-officedocument.presentationml.slide+xml";
    private static final String SLIDE_REL =
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
    private static final String LAYOUT_REL =
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout";
    private static final String IMAGE_REL =
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

    /** One layout of the deck: its part, its name, and the placeholder kinds it carries, in file order. */
    public static final class Layout {
        public int index;
        public final String part;
        public final String name;
        /** Placeholder types in the layout, as the file writes them: title, ctrTitle, subTitle, obj, body, pic. */
        public final List<String> placeholders = new ArrayList<>();

        Layout(int index, String part, String name) {
            this.index = index;
            this.part = part;
            this.name = name;
        }

        /** The count of a placeholder kind in this layout. */
        public int count(String type) {
            int n = 0;
            for (String p : placeholders) if (p.equals(type)) n++;
            return n;
        }

        public boolean has(String type) {
            return count(type) > 0;
        }
    }

    /** The deck's own layouts, in the order the master lists them. */
    public static List<Layout> layouts(byte[] pptx) throws IOException {
        Map<String, byte[]> parts = unzip(pptx);
        return layoutsOf(parts);
    }

    private static List<Layout> layoutsOf(Map<String, byte[]> parts) {
        List<Layout> out = new ArrayList<>();
        for (Map.Entry<String, byte[]> e : parts.entrySet()) {
            String name = e.getKey();
            if (!name.startsWith("ppt/slideLayouts/slideLayout") || !name.endsWith(".xml")) continue;
            String xml = new String(e.getValue(), java.nio.charset.StandardCharsets.UTF_8);
            String title = attribute(xml, "<p:cSld", "name");
            Layout layout = new Layout(out.size(), name, title == null ? "" : title);
            // Every placeholder of the layout, in the order the file lists them.
            int at = 0;
            while (true) {
                int ph = xml.indexOf("<p:ph", at);
                if (ph < 0) break;
                int end = xml.indexOf('>', ph);
                String tag = end < 0 ? "" : xml.substring(ph, end);
                String type = attribute(tag, "<p:ph", "type");
                layout.placeholders.add(type == null ? "obj" : type);
                at = end < 0 ? xml.length() : end;
            }
            out.add(layout);
        }
        // File order is not index order when there are more than nine layouts: sort by the number in the part name,
        // then number them in that order, so an index always means the same layout.
        out.sort((a, b) -> numberOf(a.part) - numberOf(b.part));
        for (int i = 0; i < out.size(); i++) out.get(i).index = i;
        return out;
    }


    /** One of his eight cards, and the layout of this deck that would serve it. */
    public static final class Choice {
        public final int card;
        public final String cardName;
        public final int layoutIndex;
        public final String layoutName;
        public final String layoutPart;
        /** True when the deck has a layout that carries exactly the placeholders the card promises. */
        public final boolean exact;
        /** What the deck cannot give this card, in one plain line, or null when it can give all of it. */
        public final String shortfall;

        Choice(int card, String cardName, int layoutIndex, String layoutName, String layoutPart,
               boolean exact, String shortfall) {
            this.card = card;
            this.cardName = cardName;
            this.layoutIndex = layoutIndex;
            this.layoutName = layoutName;
            this.layoutPart = layoutPart;
            this.exact = exact;
            this.shortfall = shortfall;
        }
    }

    /**
     * Maps his eight layout cards onto the layouts this deck actually has, by the placeholders each one carries rather
     * than by name, because a deck's layout names are in whatever language its author used.
     */
    public static List<Choice> mapCards(List<Layout> layouts, String[] cardNames) {
        List<Choice> out = new ArrayList<>();
        for (int card = 0; card < cardNames.length; card++) {
            Layout best = null;
            int bestScore = Integer.MIN_VALUE;
            boolean bestExact = false;
            String bestShortfall = null;
            for (Layout layout : layouts) {
                int score = score(card, layout);
                if (score > bestScore) {
                    bestScore = score;
                    best = layout;
                    bestExact = missing(card, layout) == 0;
                    bestShortfall = shortfall(card, layout);
                }
            }
            if (best == null) {
                out.add(new Choice(card, cardNames[card], -1, null, null, false, "this deck has no layouts"));
                continue;
            }
            out.add(new Choice(card, cardNames[card], best.index, best.name, best.part, bestExact, bestShortfall));
        }
        return out;
    }

    /** How many of a card's promises a layout cannot keep. */
    private static int missing(int card, Layout l) {
        int missing = 0;
        boolean title = l.has("title");
        switch (card) {
            case 0: // شريحة العنوان: a centred title over a subtitle
                if (!l.has("ctrTitle")) missing++;
                if (!l.has("subTitle")) missing++;
                break;
            case 1: // العنوان والمحتوى: a title over one content block
                if (!title) missing++;
                if (content(l) < 1) missing++;
                break;
            case 2: // عنوان القسم: a title over a plain body
                if (!title) missing++;
                if (l.count("body") < 1) missing++;
                break;
            case 3: // محتويان: a title over two content blocks
                if (!title) missing++;
                if (l.count("obj") < 2) missing++;
                break;
            case 4: // العنوان فقط: a title and nothing else
                if (!title) missing++;
                if (content(l) > 0) missing++;
                break;
            case 5: // مقارنة: a title over two headings and two content blocks
                if (!title) missing++;
                if (l.count("obj") < 2) missing++;
                if (l.count("body") < 2) missing++;
                break;
            case 6: // صورة مع نص: a title, a picture and its text
                if (!title) missing++;
                if (!l.has("pic")) missing++;
                if (l.count("body") < 1) missing++;
                break;
            case 7: // مخطط مع نص: a title, a content block for the chart and text beside it
                if (!title) missing++;
                if (l.count("obj") < 1) missing++;
                if (l.count("body") < 1) missing++;
                // No deck we have seen carries a chart placeholder; a chart goes into a content block instead, and
                // the card is reported as not exact rather than quietly pretending the deck can give it.
                if (!l.has("chart")) missing++;
                break;
            default:
                break;
        }
        return missing;
    }

    /** Prefers the layout that keeps every promise, then the one with the fewest spare content blocks. */
    private static int score(int card, Layout l) {
        int missing = missing(card, l);
        int spare = content(l);
        if (card == 4) spare = Math.max(0, spare);
        else if (card == 1) spare = Math.max(0, spare - 1);
        else if (card == 3) spare = Math.max(0, spare - 2);
        else if (card == 5) spare = Math.max(0, spare - 4);
        else if (card == 7) {
            spare = Math.max(0, spare - 2);
            // A content block beside its own text is the closest thing to a chart with text, so it wins the tie.
            if (l.count("obj") >= 1 && l.count("body") >= 1) spare -= 3;
        }
        return -missing * 10 - spare * 2;
    }

    /** The content placeholders of a layout: the ones a slide can put something in. */
    private static int content(Layout l) {
        return l.count("obj") + l.count("body") + l.count("pic") + l.count("tbl") + l.count("chart")
                + l.count("dgm") + l.count("media") + l.count("clipArt");
    }

    private static String shortfall(int card, Layout l) {
        if (missing(card, l) == 0) return null;
        if (card == 7 && content(l) >= 1 && l.count("body") >= 1) {
            return "the deck has no chart placeholder, so the chart would go into a content block";
        }
        return "the deck has no layout with every placeholder this card promises";
    }

    /**
     * Appends one slide that points at the given layout and returns the whole new presentation as bytes. The slide is
     * empty: it carries the layout's placeholders and no text, which is what a new slide is before anything is typed.
     */
    public static byte[] appendSlide(byte[] pptx, String layoutPart) throws IOException {
        Map<String, byte[]> parts = unzip(pptx);
        if (!parts.containsKey(layoutPart)) throw new IOException("no such layout: " + layoutPart);

        int number = 1;
        while (parts.containsKey("ppt/slides/slide" + number + ".xml")) number++;
        String slidePart = "ppt/slides/slide" + number + ".xml";
        String slideRels = "ppt/slides/_rels/slide" + number + ".xml.rels";

        parts.put(slidePart, slideXml(parts.get(layoutPart)).getBytes(java.nio.charset.StandardCharsets.UTF_8));
        parts.put(slideRels, ("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
                + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                + "<Relationship Id=\"rId1\" Type=\"" + LAYOUT_REL + "\" Target=\"../slideLayouts/"
                + layoutPart.substring(layoutPart.lastIndexOf('/') + 1) + "\"/>"
                + "</Relationships>").getBytes(java.nio.charset.StandardCharsets.UTF_8));

        // The presentation part: a relationship to the new slide, and an entry in its slide list.
        String presRels = "ppt/_rels/presentation.xml.rels";
        String rels = text(parts, presRels);
        String relId = nextId(rels, "Id=\"rId");
        rels = rels.replace("</Relationships>", "<Relationship Id=\"" + relId + "\" Type=\"" + SLIDE_REL
                + "\" Target=\"slides/slide" + number + ".xml\"/></Relationships>");
        parts.put(presRels, rels.getBytes(java.nio.charset.StandardCharsets.UTF_8));

        String pres = text(parts, "ppt/presentation.xml");
        String slideId = String.valueOf(nextSlideId(pres));
        pres = pres.replace("</p:sldIdLst>", "<p:sldId id=\"" + slideId + "\" r:id=\"" + relId
                + "\"/></p:sldIdLst>");
        parts.put("ppt/presentation.xml", pres.getBytes(java.nio.charset.StandardCharsets.UTF_8));

        // The content-type override: without it the file is refused outright.
        String types = text(parts, "[Content_Types].xml");
        types = types.replace("</Types>", "<Override PartName=\"/" + slidePart + "\" ContentType=\""
                + SLIDE_TYPE + "\"/></Types>");
        parts.put("[Content_Types].xml", types.getBytes(java.nio.charset.StandardCharsets.UTF_8));

        return zip(parts);
    }

    /**
     * Writes the presentation to a new file beside the destination and only then moves it into place. A failure throws,
     * deletes what it made, and leaves the original file untouched.
     */
    /**
     * Writes text into one placeholder of one slide, and returns the whole presentation. The text goes in as a run with
     * its paragraph right to left, and no face of its own: the layout and the master carry the deck's own font, so the
     * slide inherits it rather than naming one, which is also why no family-name span can come out of here.
     */
    public static byte[] setSlideText(byte[] pptx, int slideIndex, int placeholderIndex, String text)
            throws IOException {
        Map<String, byte[]> parts = unzip(pptx);
        List<String> slides = slideParts(parts);
        if (slideIndex < 0 || slideIndex >= slides.size()) throw new IOException("no such slide");
        String part = slides.get(slideIndex);
        String xml = new String(parts.get(part), java.nio.charset.StandardCharsets.UTF_8);
        int at = 0;
        boolean written = false;
        StringBuilder out = new StringBuilder(xml.length() + 256);
        while (true) {
            int sp = xml.indexOf("<p:sp>", at);
            if (sp < 0) break;
            int end = xml.indexOf("</p:sp>", sp);
            if (end < 0) break;
            String shape = xml.substring(sp, end + "</p:sp>".length());
            int ph = shape.indexOf("<p:ph");
            int phIndex = -1;
            if (ph >= 0) {
                int tagEnd = shape.indexOf('>', ph);
                String tag = shape.substring(ph, tagEnd < 0 ? shape.length() : tagEnd);
                String idx = attribute(tag, "<p:ph", "idx");
                phIndex = idx == null ? 0 : parseInt(idx, 0);
            }
            out.append(xml, at, sp);
            if (phIndex == placeholderIndex && !written) {
                out.append(withText(shape, text));
                written = true;
            } else {
                out.append(shape);
            }
            at = end + "</p:sp>".length();
        }
        if (!written) throw new IOException("no such placeholder on the slide");
        out.append(xml.substring(at));
        parts.put(part, out.toString().getBytes(java.nio.charset.StandardCharsets.UTF_8));
        return zip(parts);
    }

    /** The same shape with its words replaced by one right-to-left paragraph. */
    private static String withText(String shape, String text) {
        int from = shape.indexOf("<p:txBody>");
        int to = shape.indexOf("</p:txBody>");
        // One paragraph per line he typed: a line break in the field is a new paragraph in the slide, which is
        // how every other program writes it, and it is what the box then draws.
        String[] lines = (text == null ? "" : text).split("\n", -1);
        StringBuilder paras = new StringBuilder();
        for (String line : lines) {
            paras.append("<a:p><a:pPr rtl=\"1\" algn=\"r\"/>");
            if (!line.isEmpty()) {
                paras.append("<a:r><a:rPr lang=\"ar-SA\" dirty=\"0\"/><a:t>").append(escape(line))
                        .append("</a:t></a:r>");
            }
            paras.append("<a:endParaRPr lang=\"ar-SA\" dirty=\"0\"/></a:p>");
        }
        String body = "<p:txBody><a:bodyPr/><a:lstStyle/>" + paras + "</p:txBody>";
        if (from < 0 || to < 0) return shape.replace("</p:sp>", body + "</p:sp>");
        return shape.substring(0, from) + body + shape.substring(to + "</p:txBody>".length());
    }

    /** The deck's slide parts in presentation order, which for a file written by a program is their number order. */
    private static List<String> slideParts(Map<String, byte[]> parts) {
        List<String> slides = new ArrayList<>();
        for (String name : parts.keySet()) {
            if (name.startsWith("ppt/slides/slide") && name.endsWith(".xml") && !name.contains("_rels")) {
                slides.add(name);
            }
        }
        slides.sort((a, b) -> numberOf(a, "slide") - numberOf(b, "slide"));
        return slides;
    }

    private static int parseInt(String value, int fallback) {
        try {
            return Integer.parseInt(value.trim());
        } catch (RuntimeException e) {
            return fallback;
        }
    }

    /**
     * Puts a picture into a picture placeholder: the image becomes a media part of the package, the slide gets a
     * relationship to it, and the placeholder becomes a picture shape pointing at that relationship. The image is
     * copied in, never referenced from the phone, so the file stands on its own.
     */
    public static byte[] setSlidePicture(byte[] pptx, int slideIndex, int placeholderIndex, byte[] image, String ext)
            throws IOException {
        Map<String, byte[]> parts = unzip(pptx);
        List<String> slides = slideParts(parts);
        if (slideIndex < 0 || slideIndex >= slides.size()) throw new IOException("no such slide");
        String part = slides.get(slideIndex);
        String relsPart = relsPartOf(part);

        // The image itself, under the next free number in the package.
        int media = 1;
        while (parts.containsKey("ppt/media/image" + media + "." + ext)) media++;
        String mediaPart = "ppt/media/image" + media + "." + ext;
        parts.put(mediaPart, image);
        // A content type for the extension, if the package does not already declare one.
        String types = text(parts, "[Content_Types].xml");
        if (!types.contains("Extension=\"" + ext + "\"")) {
            String mime = "png".equalsIgnoreCase(ext) ? "image/png"
                    : "jpg".equalsIgnoreCase(ext) || "jpeg".equalsIgnoreCase(ext) ? "image/jpeg" : "image/png";
            types = types.replace("</Types>", "<Default Extension=\"" + ext + "\" ContentType=\"" + mime
                    + "\"/></Types>");
            parts.put("[Content_Types].xml", types.getBytes(java.nio.charset.StandardCharsets.UTF_8));
        }

        // The slide's own relationship to the image.
        String rels = parts.containsKey(relsPart) ? text(parts, relsPart)
                : "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
                + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>";
        String imageRel = nextId(rels, "rId");
        rels = rels.replace("</Relationships>", "<Relationship Id=\"" + imageRel + "\" Type=\""
                + IMAGE_REL + "\" Target=\"../media/image" + media + "." + ext + "\"/></Relationships>");
        parts.put(relsPart, rels.getBytes(java.nio.charset.StandardCharsets.UTF_8));

        // The placeholder's own box, taken from the layout, so the picture lands where the layout puts it.
        String xml = new String(parts.get(part), java.nio.charset.StandardCharsets.UTF_8);
        String replaced = withPicture(xml, placeholderIndex, imageRel, layoutBox(parts, part, placeholderIndex));
        if (replaced == null) throw new IOException("no such placeholder on the slide");
        parts.put(part, replaced.getBytes(java.nio.charset.StandardCharsets.UTF_8));
        return zip(parts);
    }

    /**
     * Puts a picture into the shape he pointed at, found by its own box on the slide rather than by a placeholder
     * number. Two shapes on his slides can carry the same placeholder number - a slide that names none gives them all
     * zero - so the box is the only thing that says which shape he meant. Nothing else on the slide is touched.
     */
    public static byte[] setSlidePictureAt(byte[] pptx, int slideIndex, int placeholderIndex, float xPt, float yPt,
                                           float wPt, float hPt, byte[] image, String ext) throws IOException {
        Map<String, byte[]> parts = unzip(pptx);
        List<String> slides = slideParts(parts);
        if (slideIndex < 0 || slideIndex >= slides.size()) throw new IOException("no such slide");
        String part = slides.get(slideIndex);
        String relId = putImage(parts, part, image, ext);
        String xml = text(parts, part);
        String replaced = withPictureAt(xml, placeholderIndex, xPt, yPt, wPt, hPt, relId);
        if (replaced == null) throw new IOException("no shape at that box on the slide");
        parts.put(part, replaced.getBytes(java.nio.charset.StandardCharsets.UTF_8));
        return zip(parts);
    }

    /**
     * The slide with the shape he pointed at turned into a picture. The shape is chosen by its placeholder number and
     * its box together: his slides can give several shapes the same number, so the box breaks the tie, and a shape
     * that carries no box of its own takes the layout's, which is where it is drawn.
     */
    private static String withPictureAt(String xml, int placeholderIndex, float xPt, float yPt, float wPt, float hPt,
                                        String relId) {
        long x = Math.round(xPt * 12700f), y = Math.round(yPt * 12700f);
        long cx = Math.round(wPt * 12700f), cy = Math.round(hPt * 12700f);
        int chosenStart = -1, chosenEnd = -1;
        String chosen = null;
        int fallbackStart = -1, fallbackEnd = -1;
        String fallback = null;
        int at = 0;
        while (true) {
            int sp = xml.indexOf("<p:sp>", at);
            if (sp < 0) break;
            int end = xml.indexOf("</p:sp>", sp);
            if (end < 0) break;
            int stop = end + "</p:sp>".length();
            String shape = xml.substring(sp, stop);
            int ph = shape.indexOf("<p:ph");
            int index = -1;
            String type = null;
            if (ph >= 0) {
                int tagEnd = shape.indexOf('>', ph);
                String tag = shape.substring(ph, tagEnd < 0 ? shape.length() : tagEnd);
                String idx = attribute(tag, "<p:ph", "idx");
                index = idx == null ? 0 : parseInt(idx, 0);
                type = attribute(tag, "<p:ph", "type");
            }
            boolean boxMatch = boxMatches(shape, x, y, cx, cy);
            if (index == placeholderIndex && boxMatch && chosen == null) {
                chosen = shape;
                chosenStart = sp;
                chosenEnd = stop;
            } else if (index == placeholderIndex && "pic".equals(type) && fallback == null) {
                fallback = shape;
                fallbackStart = sp;
                fallbackEnd = stop;
            }
            at = stop;
        }
        String shape = chosen != null ? chosen : fallback;
        int start = chosen != null ? chosenStart : fallbackStart;
        int stop = chosen != null ? chosenEnd : fallbackEnd;
        if (shape == null) return null;
        String name = attribute(shape, "<p:cNvPr", "name");
        String id = attribute(shape, "<p:cNvPr", "id");
        int ph = shape.indexOf("<p:ph");
        String phTag = "";
        if (ph >= 0) {
            int tagEnd = shape.indexOf('>', ph);
            // The whole tag, closing bracket and all: a tag cut short leaves the slide unreadable, which showed up
            // as the slide disappearing from the deck after the picture went in.
            phTag = tagEnd < 0 ? "" : shape.substring(ph, tagEnd + 1);
        }
        String pic = "<p:pic><p:nvPicPr><p:cNvPr id=\"" + (id == null ? "2" : id) + "\" name=\""
                + escape(name == null ? "صورة" : name) + "\"/><p:cNvPicPr><a:picLocks noChangeAspect=\"1\"/>"
                + "</p:cNvPicPr><p:nvPr>" + phTag + "</p:nvPr></p:nvPicPr>"
                + "<p:blipFill><a:blip r:embed=\"" + relId + "\"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>"
                + "<p:spPr><a:xfrm><a:off x=\"" + x + "\" y=\"" + y + "\"/><a:ext cx=\"" + cx + "\" cy=\"" + cy
                + "\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr></p:pic>";
        return xml.substring(0, start) + pic + xml.substring(stop);
    }

    /**
     * Moves the shape at a box to a new place, keeping its size and everything else about it. The shape is found by
     * the box it sits in now, for the same reason a picture is: two shapes on his slides can carry the same number.
     */
    public static byte[] moveSlideShape(byte[] pptx, int slideIndex, float fromX, float fromY, float wPt, float hPt,
                                        float toX, float toY) throws IOException {
        return reshapeAt(pptx, slideIndex, fromX, fromY, wPt, hPt, toX, toY, wPt, hPt, null);
    }

    /** Turns the shape at a box by this many degrees, clockwise, keeping its place and size. */
    public static byte[] rotateSlideShape(byte[] pptx, int slideIndex, float x, float y, float wPt, float hPt,
                                          float degrees) throws IOException {
        return reshapeAt(pptx, slideIndex, x, y, wPt, hPt, x, y, wPt, hPt, degrees);
    }

    /** Resizes the shape at a box, keeping its top-left corner where it is. */
    public static byte[] resizeSlideShape(byte[] pptx, int slideIndex, float x, float y, float wPt, float hPt,
                                          float newWPt, float newHPt) throws IOException {
        return reshapeAt(pptx, slideIndex, x, y, wPt, hPt, x, y, newWPt, newHPt, null);
    }

    /**
     * A corner drag: the object's box becomes the given one, so the corner opposite the one he held stays put.
     */
    public static byte[] resizeSlideShapeTo(byte[] pptx, int slideIndex, float x, float y, float wPt, float hPt,
                                           float toX, float toY, float toW, float toH) throws IOException {
        return reshapeAt(pptx, slideIndex, x, y, wPt, hPt, toX, toY, toW, toH, null);
    }

    /**
     * One road for moving, resizing and turning: find the shape whose box matches, then write its own transform.
     * A rotation of null leaves the shape's rotation as the file had it; a rotation is written in the 60000ths of a
     * degree the format uses.
     */
    private static byte[] reshapeAt(byte[] pptx, int slideIndex, float fromX, float fromY, float fromW, float fromH,
                                    float toX, float toY, float toW, float toH, Float degrees) throws IOException {
        Map<String, byte[]> parts = unzip(pptx);
        List<String> slides = slideParts(parts);
        if (slideIndex < 0 || slideIndex >= slides.size()) throw new IOException("no such slide");
        String part = slides.get(slideIndex);
        String xml = text(parts, part);
        long fx = Math.round(fromX * 12700f), fy = Math.round(fromY * 12700f);
        long fw = Math.round(fromW * 12700f), fh = Math.round(fromH * 12700f);
        long tx = Math.round(toX * 12700f), ty = Math.round(toY * 12700f);
        long tw = Math.round(toW * 12700f), th = Math.round(toH * 12700f);
        String[] tags = {"<p:sp>", "<p:pic>"};
        for (String tag : tags) {
            String close = tag.replace("<", "</");
            int at = 0;
            while (true) {
                int start = xml.indexOf(tag, at);
                if (start < 0) break;
                int end = xml.indexOf(close, start);
                if (end < 0) break;
                int stop = end + close.length();
                String shape = xml.substring(start, stop);
                if (boxMatches(shape, fx, fy, fw, fh) || layoutBoxMatches(parts, part, shape, fx, fy, fw, fh)) {
                    String moved = withXfrm(shape, tx, ty, tw, th, degrees);
                    if (moved == null) throw new IOException("the shape has no transform to change");
                    String updated = xml.substring(0, start) + moved + xml.substring(stop);
                    if (degrees == null && (tx != fx || ty != fy) && tw == fw && th == fh) {
                        String id = attribute(shape, "<p:cNvPr", "id");
                        if (id != null) updated = moveConnectionEnds(updated,id,tx-fx,ty-fy);
                    }
                    parts.put(part,updated.getBytes(java.nio.charset.StandardCharsets.UTF_8));
                    return zip(parts);
                }
                at = stop;
            }
        }
        throw new IOException("no shape at that box on the slide");
    }

    /**
     * True when the shape carries no box of its own but the layout gives it one that matches. A slide written by a
     * program leaves the placeholders without a transform, so the box that is drawn is the layout's.
     */
    private static boolean layoutBoxMatches(Map<String, byte[]> parts, String slidePart, String shape,
                                            long x, long y, long cx, long cy) {
        int ph = shape.indexOf("<p:ph");
        if (ph < 0) return false;
        int tagEnd = shape.indexOf('>', ph);
        String tag = shape.substring(ph, tagEnd < 0 ? shape.length() : tagEnd);
        String idx = attribute(tag, "<p:ph", "idx");
        String[] box = layoutBox(parts, slidePart, idx == null ? 0 : parseInt(idx, 0));
        if (box == null) return false;
        long tolerance = 12700L;
        return Math.abs(parseLong(box[0], -1) - x) <= tolerance && Math.abs(parseLong(box[1], -1) - y) <= tolerance
                && Math.abs(parseLong(box[2], -1) - cx) <= tolerance
                && Math.abs(parseLong(box[3], -1) - cy) <= tolerance;
    }

    /** Moves only endpoints actually attached to the moved object; preserves geometry, attachment IDs and styling. */
    private static String moveConnectionEnds(String xml,String id,long dx,long dy) {
        java.util.regex.Matcher matches=java.util.regex.Pattern.compile("<p:cxnSp(?:\\s[^>]*)?>[\\s\\S]*?</p:cxnSp>").matcher(xml);
        StringBuffer result=new StringBuffer();
        while(matches.find()) {
            String shape=matches.group(), changed=shape;
            boolean start=id.equals(attribute(shape,"<a:stCxn","id")),end=id.equals(attribute(shape,"<a:endCxn","id"));
            if(start||end) {
                long x=parseLong(attribute(shape,"<a:off","x"),Long.MIN_VALUE),y=parseLong(attribute(shape,"<a:off","y"),Long.MIN_VALUE);
                long w=parseLong(attribute(shape,"<a:ext","cx"),0),h=parseLong(attribute(shape,"<a:ext","cy"),0);
                if(x!=Long.MIN_VALUE&&y!=Long.MIN_VALUE) {
                    boolean fh=truthy(attribute(shape,"<a:xfrm","flipH")),fv=truthy(attribute(shape,"<a:xfrm","flipV"));
                    long x1=x+(fh?w:0)+(start?dx:0),y1=y+(fv?h:0)+(start?dy:0);
                    long x2=x+(fh?0:w)+(end?dx:0),y2=y+(fv?0:h)+(end?dy:0);
                    String moved=withXfrm(shape,Math.min(x1,x2),Math.min(y1,y2),Math.abs(x2-x1),Math.abs(y2-y1),null);
                    if(moved!=null) {
                        int mark=moved.indexOf("<a:xfrm"), stop=moved.indexOf('>',mark);
                        String tag=moved.substring(mark,stop).replaceAll("\\sflip[HV]=\"[^\"]*\"", "");
                        changed=moved.substring(0,mark)+tag+(x2<x1?" flipH=\"1\"":"")+(y2<y1?" flipV=\"1\"":"")+moved.substring(stop);
                    }
                }
            }
            matches.appendReplacement(result,java.util.regex.Matcher.quoteReplacement(changed));
        }
        matches.appendTail(result);
        return result.toString();
    }
    private static boolean truthy(String value) { return "1".equals(value)||"true".equals(value); }

    /** The same shape with its position, size and rotation written, or null when it has no transform at all. */
    private static String withXfrm(String shape, long x, long y, long cx, long cy, Float degrees) {
        int xfrm = shape.indexOf("<a:xfrm");
        if (xfrm < 0) {
            // No transform yet: one is added inside the shape's own properties, before anything else in them.
            // A slide written by a program leaves those properties empty and closed on themselves, so both forms
            // are handled: "<p:spPr>" with contents, and "<p:spPr/>" with none.
            String insert = "<a:xfrm" + (degrees == null ? "" : " rot=\"" + Math.round(degrees * 60000f) + "\"")
                    + "><a:off x=\"" + x + "\" y=\"" + y + "\"/><a:ext cx=\"" + cx + "\" cy=\"" + cy
                    + "\"/></a:xfrm>";
            int empty = shape.indexOf("<p:spPr/>");
            if (empty >= 0) {
                return shape.substring(0, empty) + "<p:spPr>" + insert + "</p:spPr>"
                        + shape.substring(empty + "<p:spPr/>".length());
            }
            int props = shape.indexOf("<p:spPr>");
            if (props < 0) return null;
            return shape.substring(0, props + "<p:spPr>".length()) + insert
                    + shape.substring(props + "<p:spPr>".length());
        }
        int openEnd = shape.indexOf('>', xfrm);
        if (openEnd < 0) return null;
        String open = shape.substring(xfrm, openEnd);
        // The rotation is the transform's own attribute, so it is set there rather than inside it.
        String rot = attribute(open, "<a:xfrm", "rot");
        String rotPart = degrees == null
                ? (rot == null ? "" : " rot=\"" + rot + "\"")
                : " rot=\"" + Math.round(degrees * 60000f) + "\"";
        String flipH=attribute(open,"<a:xfrm","flipH"),flipV=attribute(open,"<a:xfrm","flipV");
        String head = "<a:xfrm" + rotPart + (truthy(flipH)?" flipH=\"1\"":"") + (truthy(flipV)?" flipV=\"1\"":"") + ">";
        int closeXfrm = shape.indexOf("</a:xfrm>", openEnd);
        if (closeXfrm < 0) return null;
        String inside = "<a:off x=\"" + x + "\" y=\"" + y + "\"/><a:ext cx=\"" + cx + "\" cy=\"" + cy + "\"/>";
        return shape.substring(0, xfrm) + head + inside + shape.substring(closeXfrm);
    }

    /** True when this shape sits at that box, within a point's worth of rounding. */
    private static boolean boxMatches(String shape, long x, long y, long cx, long cy) {
        String sx = attribute(shape, "<a:off", "x");
        String sy = attribute(shape, "<a:off", "y");
        String scx = attribute(shape, "<a:ext", "cx");
        String scy = attribute(shape, "<a:ext", "cy");
        if (sx == null || sy == null || scx == null || scy == null) return false;
        long tolerance = 12700L;
        return Math.abs(parseLong(sx, -1) - x) <= tolerance && Math.abs(parseLong(sy, -1) - y) <= tolerance
                && Math.abs(parseLong(scx, -1) - cx) <= tolerance && Math.abs(parseLong(scy, -1) - cy) <= tolerance;
    }

    private static long parseLong(String value, long fallback) {
        try {
            return Long.parseLong(value.trim());
        } catch (RuntimeException e) {
            return fallback;
        }
    }

    /**
     * Adds a picture to a slide that has no picture placeholder: the image becomes a media part of the package, the
     * slide gets a relationship to it, and a picture shape is added at the box the caller asks for, in EMU. A deck
     * he is looking at has to be able to take a picture wherever he taps, not only where a layout reserved a place.
     */
    public static byte[] addSlidePicture(byte[] pptx, int slideIndex, byte[] image, String ext,
                                         long x, long y, long cx, long cy) throws IOException {
        Map<String, byte[]> parts = unzip(pptx);
        List<String> slides = slideParts(parts);
        if (slideIndex < 0 || slideIndex >= slides.size()) throw new IOException("no such slide");
        String part = slides.get(slideIndex);
        String relId = putImage(parts, part, image, ext);
        String xml = text(parts, part);
        int id = 2;
        int at = 0;
        while (true) {
            int c = xml.indexOf("<p:cNvPr", at);
            if (c < 0) break;
            int e = xml.indexOf('>', c);
            String one = xml.substring(c, e < 0 ? xml.length() : e);
            int v = parseInt(attribute(one, "<p:cNvPr", "id"), 1);
            if (v >= id) id = v + 1;
            at = e < 0 ? xml.length() : e;
        }
        String pic = "<p:pic><p:nvPicPr><p:cNvPr id=\"" + id + "\" name=\"صورة " + id + "\"/>"
                + "<p:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>"
                + "<p:blipFill><a:blip r:embed=\"" + relId + "\"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>"
                + "<p:spPr><a:xfrm><a:off x=\"" + x + "\" y=\"" + y + "\"/><a:ext cx=\"" + cx + "\" cy=\"" + cy
                + "\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr></p:pic>";
        int close = xml.lastIndexOf("</p:spTree>");
        if (close < 0) throw new IOException("the slide has no shape tree");
        xml = xml.substring(0, close) + pic + xml.substring(close);
        parts.put(part, xml.getBytes(java.nio.charset.StandardCharsets.UTF_8));
        return zip(parts);
    }

    /** Writes the image into the package and points the slide at it; returns the relationship id. */
    private static String putImage(Map<String, byte[]> parts, String part, byte[] image, String ext)
            throws IOException {
        int media = 1;
        while (parts.containsKey("ppt/media/image" + media + "." + ext)) media++;
        parts.put("ppt/media/image" + media + "." + ext, image);
        String types = text(parts, "[Content_Types].xml");
        if (!types.contains("Extension=\"" + ext + "\"")) {
            String mime = "png".equalsIgnoreCase(ext) ? "image/png"
                    : "jpg".equalsIgnoreCase(ext) || "jpeg".equalsIgnoreCase(ext) ? "image/jpeg" : "image/png";
            types = types.replace("</Types>", "<Default Extension=\"" + ext + "\" ContentType=\"" + mime
                    + "\"/></Types>");
            parts.put("[Content_Types].xml", types.getBytes(java.nio.charset.StandardCharsets.UTF_8));
        }
        String relsPart = relsPartOf(part);
        String rels = parts.containsKey(relsPart) ? text(parts, relsPart)
                : "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
                + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>";
        String relId = nextId(rels, "rId");
        rels = rels.replace("</Relationships>", "<Relationship Id=\"" + relId + "\" Type=\"" + IMAGE_REL
                + "\" Target=\"../media/image" + media + "." + ext + "\"/></Relationships>");
        parts.put(relsPart, rels.getBytes(java.nio.charset.StandardCharsets.UTF_8));
        return relId;
    }

    /** The slide part's relationship part, e.g. ppt/slides/slide1.xml -> ppt/slides/_rels/slide1.xml.rels. */
    private static String relsPartOf(String part) {
        int slash = part.lastIndexOf('/');
        return part.substring(0, slash) + "/_rels/" + part.substring(slash + 1) + ".rels";
    }

    /** The box a placeholder has in its layout, as {x, y, w, h} in EMU, or null when the layout does not say. */
    private static String[] layoutBox(Map<String, byte[]> parts, String slidePart, int placeholderIndex) {
        String rels = parts.containsKey(relsPartOf(slidePart)) ? new String(parts.get(relsPartOf(slidePart)),
                java.nio.charset.StandardCharsets.UTF_8) : "";
        String layout = null;
        int at = 0;
        while (true) {
            int tag = rels.indexOf("<Relationship ", at);
            if (tag < 0) break;
            int end = rels.indexOf('>', tag);
            String one = rels.substring(tag, end < 0 ? rels.length() : end);
            if (one.contains("/slideLayout")) {
                String target = attribute(one, "<Relationship", "Target");
                if (target != null) {
                    layout = target.startsWith("/") ? target.substring(1)
                            : "ppt/" + target.replace("../", "");
                }
            }
            at = end < 0 ? rels.length() : end;
        }
        if (layout == null || !parts.containsKey(layout)) return null;
        String xml = new String(parts.get(layout), java.nio.charset.StandardCharsets.UTF_8);
        int sp = 0;
        while (true) {
            int start = xml.indexOf("<p:sp>", sp);
            if (start < 0) break;
            int end = xml.indexOf("</p:sp>", start);
            if (end < 0) break;
            String shape = xml.substring(start, end);
            sp = end + 1;
            int ph = shape.indexOf("<p:ph");
            if (ph < 0) continue;
            int tagEnd = shape.indexOf('>', ph);
            String tag = shape.substring(ph, tagEnd < 0 ? shape.length() : tagEnd);
            String idx = attribute(tag, "<p:ph", "idx");
            int index = idx == null ? 0 : parseInt(idx, 0);
            if (index != placeholderIndex) continue;
            String x = attribute(shape, "<a:off", "x");
            String y = attribute(shape, "<a:off", "y");
            String cx = attribute(shape, "<a:ext", "cx");
            String cy = attribute(shape, "<a:ext", "cy");
            if (x == null || y == null || cx == null || cy == null) return null;
            return new String[]{x, y, cx, cy};
        }
        return null;
    }

    /** The slide with that placeholder turned into a picture pointing at the given relationship, or null. */
    private static String withPicture(String xml, int placeholderIndex, String relId, String[] box) {
        int at = 0;
        StringBuilder out = new StringBuilder(xml.length() + 512);
        while (true) {
            int sp = xml.indexOf("<p:sp>", at);
            if (sp < 0) break;
            int end = xml.indexOf("</p:sp>", sp);
            if (end < 0) break;
            String shape = xml.substring(sp, end + "</p:sp>".length());
            int ph = shape.indexOf("<p:ph");
            int phIndex = -1;
            String phType = "pic";
            if (ph >= 0) {
                int tagEnd = shape.indexOf('>', ph);
                String tag = shape.substring(ph, tagEnd < 0 ? shape.length() : tagEnd);
                String idx = attribute(tag, "<p:ph", "idx");
                phIndex = idx == null ? 0 : parseInt(idx, 0);
                String type = attribute(tag, "<p:ph", "type");
                if (type != null) phType = type;
            }
            out.append(xml, at, sp);
            if (phIndex == placeholderIndex) {
                String name = attribute(shape, "<p:cNvPr", "name");
                String id = attribute(shape, "<p:cNvPr", "id");
                out.append("<p:pic><p:nvPicPr><p:cNvPr id=\"").append(id == null ? "2" : id)
                        .append("\" name=\"").append(escape(name == null ? "Picture" : name))
                        .append("\"/><p:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></p:cNvPicPr><p:nvPr><p:ph type=\"")
                        .append(phType).append("\" idx=\"").append(placeholderIndex).append("\"/></p:nvPr></p:nvPicPr>")
                        .append("<p:blipFill><a:blip r:embed=\"").append(relId)
                        .append("\"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>")
                        .append("<p:spPr>");
                if (box != null) {
                    out.append("<a:xfrm><a:off x=\"").append(box[0]).append("\" y=\"").append(box[1])
                            .append("\"/><a:ext cx=\"").append(box[2]).append("\" cy=\"").append(box[3])
                            .append("\"/></a:xfrm>");
                }
                out.append("</p:spPr></p:pic>");
            } else {
                out.append(shape);
            }
            at = end + "</p:sp>".length();
        }
        out.append(xml.substring(at));
        String result = out.toString();
        return result.contains("<p:pic>") ? result : null;
    }

    public static void saveAsNewCopy(byte[] pptx, File destination) throws IOException {
        // One atomic write, shared with the other surfaces, so no surface can grow its own half-written-file bug.
        com.hyv.excelviewer.AppStore.save(pptx, destination);
    }

    /** The XML of a slide that carries the layout's placeholders, with no text in them. */
    private static String slideXml(byte[] layoutBytes) {
        String layout = new String(layoutBytes, java.nio.charset.StandardCharsets.UTF_8);
        StringBuilder body = new StringBuilder();
        int id = 2;
        int at = 0;
        while (true) {
            int sp = layout.indexOf("<p:sp>", at);
            if (sp < 0) break;
            int end = layout.indexOf("</p:sp>", sp);
            if (end < 0) break;
            String shape = layout.substring(sp, end);
            at = end + 1;
            int ph = shape.indexOf("<p:ph");
            if (ph < 0) continue;
            int phEnd = shape.indexOf('>', ph);
            String tag = shape.substring(ph, phEnd);
            String type = attribute(tag, "<p:ph", "type");
            String idx = attribute(tag, "<p:ph", "idx");
            // A slide does not carry the layout's date, footer or slide number: those come from the master.
            if ("dt".equals(type) || "ftr".equals(type) || "sldNum".equals(type)) continue;
            String name = attribute(shape, "<p:cNvPr", "name");
            body.append("<p:sp><p:nvSpPr><p:cNvPr id=\"").append(id++).append("\" name=\"")
                    .append(escape(name == null ? "Placeholder" : name))
                    .append("\"/><p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr><p:nvPr><p:ph");
            if (type != null) body.append(" type=\"").append(type).append('"');
            if (idx != null) body.append(" idx=\"").append(idx).append('"');
            body.append("/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang=\"ar-SA\"/></a:p></p:txBody></p:sp>");
        }
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
                + "<p:sld xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\""
                + " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\""
                + " xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\">"
                + "<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/>"
                + "</p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/>"
                + "<a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"0\" cy=\"0\"/></a:xfrm></p:grpSpPr>"
                + body
                + "</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>";
    }

    private static int nextSlideId(String presentation) {
        int highest = 255;
        int at = 0;
        while (true) {
            int tag = presentation.indexOf("<p:sldId ", at);
            if (tag < 0) break;
            int end = presentation.indexOf('>', tag);
            String id = attribute(presentation.substring(tag, end), "<p:sldId", "id");
            at = end < 0 ? presentation.length() : end;
            if (id == null) continue;
            try {
                highest = Math.max(highest, Integer.parseInt(id.trim()));
            } catch (NumberFormatException ignored) {
                // A slide id that is not a number is the file's problem, not ours; the next free number still works.
            }
        }
        return highest + 1;
    }

    private static String nextId(String rels, String prefix) {
        int highest = 0;
        int at = 0;
        while (true) {
            int tag = rels.indexOf("<Relationship ", at);
            if (tag < 0) break;
            int end = rels.indexOf('>', tag);
            String id = attribute(rels.substring(tag, end), "<Relationship", "Id");
            at = end < 0 ? rels.length() : end;
            if (id == null || !id.startsWith("rId")) continue;
            try {
                highest = Math.max(highest, Integer.parseInt(id.substring(3).trim()));
            } catch (NumberFormatException ignored) {
                // Same as above: an id we cannot read is skipped, and the next number is still unused.
            }
        }
        return "rId" + (highest + 1);
    }

    /** The value of an attribute in a tag, or null when the tag does not carry it. */
    private static String attribute(String xml, String tagStart, String name) {
        int tag = xml.indexOf(tagStart);
        if (tag < 0) return null;
        int end = xml.indexOf('>', tag);
        if (end < 0) end = xml.length();
        String tagText = xml.substring(tag, end);
        String needle = name + "=\"";
        int at = tagText.indexOf(needle);
        if (at < 0) return null;
        int from = at + needle.length();
        int to = tagText.indexOf('"', from);
        return to < 0 ? null : tagText.substring(from, to);
    }

    private static int numberOf(String part) {
        return numberOf(part, "slideLayout");
    }

    private static int numberOf(String part, String kind) {
        int start = part.lastIndexOf(kind) + kind.length();
        int end = part.lastIndexOf('.');
        try {
            return Integer.parseInt(part.substring(start, end));
        } catch (RuntimeException e) {
            return Integer.MAX_VALUE;
        }
    }

    private static String text(Map<String, byte[]> parts, String name) throws IOException {
        byte[] bytes = parts.get(name);
        if (bytes == null) throw new IOException("missing part: " + name);
        return new String(bytes, java.nio.charset.StandardCharsets.UTF_8);
    }

    private static String escape(String s) {
        return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\"", "&quot;");
    }

    /** Reads every part of the zip, in file order, with the content types first. */
    static Map<String, byte[]> unzip(byte[] bytes) throws IOException {
        Map<String, byte[]> parts = new LinkedHashMap<>();
        File temporary = File.createTempFile("pptx-read", ".zip");
        try {
            try (FileOutputStream out = new FileOutputStream(temporary)) {
                out.write(bytes);
            }
            try (ZipFile zip = new ZipFile(temporary)) {
                Enumeration<? extends ZipEntry> entries = zip.entries();
                while (entries.hasMoreElements()) {
                    ZipEntry entry = entries.nextElement();
                    if (entry.isDirectory()) continue;
                    try (InputStream in = zip.getInputStream(entry)) {
                        ByteArrayOutputStream buffer = new ByteArrayOutputStream();
                        byte[] chunk = new byte[8192];
                        int read;
                        while ((read = in.read(chunk)) > 0) buffer.write(chunk, 0, read);
                        parts.put(entry.getName(), buffer.toByteArray());
                    }
                }
            }
        } finally {
            //noinspection ResultOfMethodCallIgnored
            temporary.delete();
        }
        return parts;
    }

    /** Writes every part back out, the content types first so a reader finds them without searching. */
    private static byte[] zip(Map<String, byte[]> parts) throws IOException {
        ByteArrayOutputStream buffer = new ByteArrayOutputStream();
        try (ZipOutputStream out = new ZipOutputStream(buffer)) {
            byte[] types = parts.get("[Content_Types].xml");
            if (types != null) {
                out.putNextEntry(new ZipEntry("[Content_Types].xml"));
                out.write(types);
                out.closeEntry();
            }
            for (Map.Entry<String, byte[]> e : parts.entrySet()) {
                if (e.getKey().equals("[Content_Types].xml")) continue;
                out.putNextEntry(new ZipEntry(e.getKey()));
                out.write(e.getValue());
                out.closeEntry();
            }
        }
        return buffer.toByteArray();
    }
}
