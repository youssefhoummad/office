package com.hyv.excelviewer.pptx;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;
import javax.xml.parsers.DocumentBuilder;
import javax.xml.parsers.DocumentBuilderFactory;
import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.Node;
import org.w3c.dom.NodeList;

/**
 * A PowerPoint file, read for the reading screen: its slides in the order the presentation part lists them, each slide
 * at the size the presentation gives it, with its boxes, its words and its pictures.
 *
 * <p>Everything comes from the file: the slide size and order from ppt/presentation.xml, the words and their sizes,
 * colours and alignment from each slide's own shapes, and the theme's colours and fonts from ppt/theme/theme1.xml. No
 * preset size and no default deck geometry is used, so a 4:3 deck and a 16:9 deck each come out at their own size.
 *
 * <p>Pure reading: it holds no Android type, so it is checked on the host JVM.
 */
public final class PptxReader {

    private static final double EMU_PER_PT = 12700.0;

    /** One slide of the deck: its own size, its background and its shapes in drawing order. */
    public static final class Slide {
        /**
         * The slide layout part this slide points at, kept rather than thrown away: the background and the placeholder
         * positions are read through it, and a writer needs to know it to add a slide that points at a real layout.
         * Null only for a slide whose part carries no layout relationship.
         */
        public String layoutPart;
        public String background;
        /** The far end of a gradient background, when the file gives one; the near end is in background. */
        public String background2;
        /** The gradient's direction in degrees, clockwise from the x axis, as the file writes it. */
        public float backgroundAngle = 90;
        /** A gradient that runs out from a centre rather than along a line, which is how a theme background fades. */
        public boolean backgroundRadial;
        /** Where a radial background starts, as a fraction of the slide; the file can put it outside the slide. */
        public float backgroundCentreX = 0.5f, backgroundCentreY = 0.5f;
        /** Every stop of a gradient background, in order, with its position from 0 to 1. */
        public final List<String> backgroundStops = new ArrayList<>();
        public final List<Float> backgroundStopPositions = new ArrayList<>();
        /** A picture the slide's own background, or its layout's or master's, carries. */
        public byte[] backgroundImage;
        public final List<Box> boxes = new ArrayList<>();
    }

    /** The deck: the slide size from the presentation part, and the slides in the presentation's own order. */
    public static final class Deck {
        public float widthPt = 720;
        public float heightPt = 540;
        public final List<Slide> slides = new ArrayList<>();
        /** The theme's colours by slot, used where a shape names a slot instead of a colour. */
        public final Map<String, String> colours = new HashMap<>();
        /** The theme's fonts: minor and major, latin and complex script. */
        public String minorFont;
        public String majorFont;
        /** The same two font sets for complex script and East Asian text, which are separate slots in the theme. */
        public String minorCsFont, majorCsFont, minorEaFont, majorEaFont;
        /** The theme's own fill styles, in the order p:bgRef and a:fillRef number them. */
        public final List<Element> themeFills = new ArrayList<>();
        public final List<Element> themeBgFills = new ArrayList<>();
        /** The theme's own line styles, in the order a:lnRef numbers them: the first is the thinnest line. */
        public final List<Element> themeLines = new ArrayList<>();
        /** The theme's own effect styles, in the order a:effectRef numbers them: the first is usually no effect. */
        public final List<Element> themeEffects = new ArrayList<>();
        /** The colour a theme fill takes where it writes phClr, while that fill is being read. */
        String phClr;
    }

    /** One shape on a slide: its box in points, its fill and outline, its words, or its picture. */
    /** Spreadsheet anchor and drawing content. Points for fixed extents, sheet cells for moving edges. */
    public static final class GridDrawing {
        public final List<Box> boxes = new ArrayList<>();
        public int col=-1,row=-1,toCol=-1,toRow=-1;
        public float x,y,toX,toY,w,h,baseX,baseY,baseW,baseH;
    }

    /** The same DrawingML shapes as a presentation, with the worksheet's own anchor information. */
    public static List<GridDrawing> worksheetDrawings(Map<String,byte[]> parts,String path,int limit) {
        return worksheetDrawings(parts, path, limit, null);
    }

    /** The drawings of a worksheet, with the workbook's own cells behind any chart that carries no values of its own. */
    public static List<GridDrawing> worksheetDrawings(Map<String,byte[]> parts,String path,int limit,
                                                      com.hyv.excelviewer.chart.ChartReader.Values values) {
        Element root=xml(parts.get(path));
        List<GridDrawing> out=new ArrayList<>();
        if(root==null)return out;
        Deck theme=new Deck();
        readTheme(parts,theme,"xl/theme/theme1.xml");
        Map<String,String> rel=rels(parts,path);
        int count=0;
        for(Element anchor:kids(root)) {
            if(count>=limit)break;
            String type=anchor.getLocalName();
            if(!"twoCellAnchor".equals(type)&&!"oneCellAnchor".equals(type)&&!"absoluteAnchor".equals(type))continue;
            GridDrawing item=new GridDrawing();
            Element from=direct(anchor,"from"),to=direct(anchor,"to"),pos=direct(anchor,"pos"),ext=direct(anchor,"ext");
            if(from!=null) {
                item.col=index(from,"col",16383);item.row=index(from,"row",1048575);
                if(item.col<0||item.row<0)continue;
                item.x=childPoint(from,"colOff");item.y=childPoint(from,"rowOff");
            } else if(pos!=null) {item.x=point(pos,"x");item.y=point(pos,"y");}
            else continue;
            if(to!=null) {
                item.toCol=index(to,"col",16383);item.toRow=index(to,"row",1048575);
                if(item.toCol<item.col||item.toRow<item.row)continue;
                item.toX=childPoint(to,"colOff");item.toY=childPoint(to,"rowOff");
            } else if(ext!=null) { item.w=point(ext,"cx");item.h=point(ext,"cy"); }
            for(Element child:kids(anchor)) {
                String kind=child.getLocalName();
                if ("graphicFrame".equals(kind)) {
                    Element diagramIds = first(first(child, "graphicData"), "relIds");
                    if (diagramIds != null) {
                        // A SmartArt diagram anchored on a sheet: the same parts as on a slide, and the same shapes
                        // Office saved for it, read by the one diagram reader.
                        readDiagram(child, diagramIds, item.boxes, parts, rel, theme, 1f, 1f, 0f, 0f);
                        continue;
                    }
                    Element ref = first(child, "chart");
                    String rid = ref == null ? null : relAttr(ref, "id");
                    String target = rid == null ? null : rel.get(rid);
                    byte[] data = target == null ? null : parts.get(target);
                    Element chartRoot = data == null ? null : xml(data);
                    if (chartRoot == null) continue;
                    Box frameBox = new Box();
                    Element xf = first(child, "xfrm");
                    Element off = xf == null ? null : first(xf, "off");
                    Element frameExt = xf == null ? null : first(xf, "ext");
                    if (off != null) {
                        frameBox.xPt = (float) (num(off.getAttribute("x")) / EMU_PER_PT);
                        frameBox.yPt = (float) (num(off.getAttribute("y")) / EMU_PER_PT);
                    }
                    if (frameExt != null) {
                        frameBox.wPt = (float) (num(frameExt.getAttribute("cx")) / EMU_PER_PT);
                        frameBox.hPt = (float) (num(frameExt.getAttribute("cy")) / EMU_PER_PT);
                    }
                    frameBox.chart = com.hyv.excelviewer.chart.ChartReader.read(chartRoot, theme.colours, values);
                    item.boxes.add(frameBox);
                    continue;
                }
                // A picture anchored on a sheet is drawn with the sheet: the drawing part holds it as a pic, and
                // before this only the shapes and the charts of a drawing were read, so a sheet's pictures never
                // appeared on the grid at all.
                if("pic".equals(kind)) {
                    readShape(child,item.boxes,parts,rel,theme,java.util.Collections.emptyMap(),1,1,0,0,0,path);
                    continue;
                }
                if(!"sp".equals(kind)&&!"cxnSp".equals(kind)&&!"grpSp".equals(kind))continue;
                readShape(child,item.boxes,parts,rel,theme,java.util.Collections.emptyMap(),1,1,0,0,0,path);
            }
            if(item.boxes.isEmpty()||item.boxes.size()>limit-count)continue;
            float left=Float.POSITIVE_INFINITY,top=left,right=Float.NEGATIVE_INFINITY,bottom=right;
            for(Box b:item.boxes) {
                left=Math.min(left,b.xPt);top=Math.min(top,b.yPt);
                right=Math.max(right,b.xPt+b.wPt);bottom=Math.max(bottom,b.yPt+b.hPt);
            }
            item.baseX=left;item.baseY=top;item.baseW=Math.max(1,right-left);item.baseH=Math.max(1,bottom-top);
            count+=item.boxes.size();out.add(item);
        }
        return out;
    }
    private static int index(Element e,String tag,int max) {
        Element n=direct(e,tag);
        if(n!=null)try {int i=Integer.parseInt(n.getTextContent().trim());if(i>=0&&i<=max)return i;}catch(NumberFormatException ignored){}
        return -1;
    }
    private static float childPoint(Element e,String tag) {
        Element n=direct(e,tag);return n==null?0:(float)(num(n.getTextContent())/EMU_PER_PT);
    }
    private static float point(Element e,String attr) {return (float)(num(e.getAttribute(attr))/EMU_PER_PT);}

    private static boolean truth(String value) { return "1".equals(value) || "true".equals(value); }

    /** External relationship targets of one part, keyed by id: the addresses a shape may open. */
    private static Map<String, String> externalLinks(Map<String, byte[]> parts, String part) {
        Map<String, String> out = new HashMap<>();
        if (part == null) return out;
        int slash = part.lastIndexOf('/');
        byte[] data = parts.get(part.substring(0, slash + 1) + "_rels/" + part.substring(slash + 1) + ".rels");
        Element root = xml(data);
        if (root == null) return out;
        for (Element r : kids(root, "Relationship")) {
            if (!"External".equalsIgnoreCase(r.getAttribute("TargetMode"))) continue;
            String target = r.getAttribute("Target");
            if (target.startsWith("http://") || target.startsWith("https://") || target.startsWith("mailto:")) {
                out.put(r.getAttribute("Id"), target);
            }
        }
        return out;
    }

    public static final class Box {
        public String kind = "rect";
        public float xPt, yPt, wPt, hPt;
        public String fill;
        /** The second colour of a gradient fill, when the file gives one; the first is in fill. */
        public String fill2;
        /** The shape's own rotation in degrees, clockwise, as the file gives it. */
        public float rot;
        /** The part of the picture the file shows, 0..1 cut from each side. */
        public float cropL, cropR, cropT, cropB;
        /** What the file does to the picture's colour: brightness and contrast in -1..1, greyscale, a black and white
         *  threshold in 0..1 (0 when the file asks for none), and a two-colour map when both are set. */
        public float picBright, picContrast, picBilevel, picAlpha = 1f;
        /** A picture's shape effects, in points: an outer shadow with its distance and direction, a glow radius, a soft
         *  edge radius, and a colour change that can turn one colour transparent. */
        public int shdwColour, glowColour, clrFrom, clrTo;
        public float shdwBlurPt, shdwDistPt, shdwDirDeg, glowRadPt, softEdgePt;
        public boolean clrToTransparent;
        /** A reflection under the picture: how far it runs as a share of the picture height, and the alpha it
         *  starts at. Zero when the file asks for none. */
        public float reflEndPos, reflStartAlpha;
        public boolean picGrey;
        public int picDuoDark, picDuoLight;
        public String stroke;
        public float strokePt = 1;
        public boolean line, flipH, flipV;
        public float fillAlpha = 1, gradientAngle = 45, fontScale = 1;
        public boolean radial, noWrap;
        /** The text box grows to hold its words (a:spAutoFit), as PowerPoint does instead of clipping the last line. */
        public boolean autoFit;
        public int vertical;
        public String pattern, patternBackground, dash, head, tail, cap, join, compound;
        public String altText, name;
        /** The address a click on this shape opens, or null. Read from a:hlinkClick, never opened here. */
        public String link;
        public String shapeId, fromId, toId;
        public float shadowBlur, shadowX, shadowY, glowBlur, softBlur;
        public float reflectionExtent, reflectionDistance, reflectionStartAlpha, reflectionEndAlpha;
        public String shadow, glow;
        public int shadowAlpha=255, glowAlpha=255;
        public org.w3c.dom.Element customElement;
        public java.util.Map<String,String> adjustments = java.util.Collections.emptyMap();
        /** The placeholder this shape fills, as the file writes it (title, ctrTitle, subTitle, obj, body, pic...). */
        public String phType;
        /** The placeholder's index in its layout, which is how a writer finds the shape again; -1 when it has none. */
        public int phIdx = -1;
        public byte[] picture;
        /** The vector copy of a picture, when the file carries one: drawn as shapes instead of the coarse PNG. */
        public byte[] pictureSvg;
        /** One line the frame draws in place of content this app cannot show, such as a SmartArt it cannot lay out. */
        public String note;
        /** The chart this box holds, read by the one shared chart reader; null for a shape that is not a chart. */
        public com.hyv.excelviewer.chart.ChartModel chart;
        /** A chart's kind (bar, line, pie), its title, its categories and one series of values per entry. */
        public String chartType;
        public String chartTitle;
        public final List<String> chartCats = new ArrayList<>();
        public final List<String> chartNames = new ArrayList<>();
        public final List<float[]> chartValues = new ArrayList<>();
        /** One colour per series, and one per pie slice, taken from the chart's own parts and the deck's theme. */
        public final List<String> chartSeriesColours = new ArrayList<>();
        public final List<String> chartPointColours = new ArrayList<>();
        /** The fill of the chart area around the plot and of the plot area itself, when the chart names one. */
        public String chartAreaFill;
        public String plotAreaFill;
        /** The deck's own accent colours in order: what a pie's slices and a chart's series fall back to. */
        public final List<String> chartPalette = new ArrayList<>();
        /** The words of the shape, one entry per paragraph; empty for a picture or a plain box. */
        public final List<Para> paras = new ArrayList<>();
        public float insetL = 7.2f, insetT = 3.6f, insetR = 7.2f, insetB = 3.6f;
        /** The size, colour and weight a placeholder takes from its layout when a run names none of its own. */
        public float defaultSizePt;
        public String defaultColour;
        public boolean defaultBold;
        /** The bullet the layout gives this box's first level, or null. */
        public String defaultBullet;
        public int anchor;
        public boolean rtl;
    }

    /** Where a placeholder goes and what its words look like when the slide itself says nothing. */
    public static final class Placeholder {
        public float x, y, w, h;
        public float sizePt;
        public String colour;
        public boolean bold;
        /** The master's body style: what a content placeholder with no kind of its own takes, and its bullet. */
        public float bodySizePt;
        public String bodyColour;
        public String bodyBullet;
    }

    /** One paragraph of a text shape. */
    public static final class Para {
        public int align = -1;
        public boolean rtl, rtlExplicit;
        public int level;
        public float marginLeftPt, indentPt;
        public String bullet;
        public final List<Run> runs = new ArrayList<>();
    }

    /** One run of words: its own size, weight, colour and face. */
    public static final class Run {
        public String text = "";
        public float sizePt = 18;
        public boolean bold, italic, underline;
        /** The kind of line under the words the file asks for: sng, dbl, wavy and the rest, or null. */
        public String underlineStyle;
        public String colour;
        public String font;
        public boolean rtl;
        /** The line through the words: 1 single, 2 double. */
        public int strike;
        /** cap="all" raises every letter, cap="small" gives small capitals. */
        public boolean capsAll, capsSmall;
        /** Extra space between letters, in points, as the file asks for it. */
        public float spacingPt;
        /** Raised above the line, or lowered below it. */
        public int baseline;
        /**
         * The equation this run stands for, when the file puts one here. PowerPoint writes it as a14:m, whose
         * m:oMath child is the same markup a Word document carries, so the same engine draws it.
         */
        public com.hyv.excelviewer.math.Omml.Node math;
    }

    /** True when the bytes look like a PowerPoint package: a zip, or an old binary .ppt. */
    public static boolean isPptx(byte[] bytes) {
        if (bytes == null || bytes.length < 4) return false;
        if (isOle(bytes)) return true;
        if (!(bytes[0] == 'P' && bytes[1] == 'K')) return false;
        Map<String, byte[]> parts = unzip(bytes);
        if (parts.isEmpty()) return false;
        byte[] types = parts.get("[Content_Types].xml");
        if (types != null) {
            String s = new String(types, java.nio.charset.StandardCharsets.UTF_8);
            if (s.contains("presentationml.presentation")) return true;
        }
        for (String name : parts.keySet()) {
            if (name.startsWith("ppt/")) return true;
        }
        return false;
    }

    /** True for the old binary Office format, which is not a zip and which this app does not open. */
    public static boolean isOle(byte[] bytes) {
        return bytes != null && bytes.length >= 8 && (bytes[0] & 0xFF) == 0xD0 && (bytes[1] & 0xFF) == 0xCF
                && (bytes[2] & 0xFF) == 0x11 && (bytes[3] & 0xFF) == 0xE0;
    }

    /**
     * What happened when a deck was opened: the deck itself when it worked, and when it did not, the stage it stopped
     * at and a short line naming the reason. The reading screen shows that line, so a file that does not open says why
     * instead of one sentence for every cause.
     */
    public static final class Report {
        public Deck deck;
        public String stage = "";
        public String reason = "";
        public int slidesRead;
        public int slidesFailed;

        /** True when there is at least one slide to show. */
        public boolean ok() {
            return deck != null && !deck.slides.isEmpty();
        }

        /** The line the screen shows: the reason, and the count when some slides could not be read. */
        public String line() {
            if (ok() && slidesFailed == 0) return reason.isEmpty() ? "تم" : reason;
            if (ok()) return reason + " (" + slidesRead + "/" + (slidesRead + slidesFailed) + ")";
            return reason;
        }
    }

    /** Reads the deck and reports what happened, stage by stage, so a file that fails says which stage it failed at. */
    public static Report open(byte[] bytes) {
        try {
            return openInner(bytes);
        } catch (Throwable e) {
            // Nothing leaves this method as an uncaught throw: a deck that fails says which stage and what was thrown,
            // and the phone never shows a message that tells the reader nothing.
            Report report = new Report();
            report.stage = "throw";
            report.reason = "خطأ في القراءة: " + e.getClass().getSimpleName()
                    + (e.getMessage() == null ? "" : ": " + e.getMessage());
            return report;
        }
    }

    /** The reading itself, with every stage named. */
    private static Report openInner(byte[] bytes) {
        Report report = new Report();
        if (bytes == null || bytes.length == 0) {
            report.stage = "empty";
            report.reason = "الملف فارغ";
            return report;
        }
        if (isOle(bytes)) {
            report.stage = "legacy";
            report.reason = "الملف ليس ملف pptx عادياً: إما أنه بصيغة ppt القديمة أو محمي بكلمة سر";
            return report;
        }
        boolean[] broken = new boolean[1];
        Map<String, byte[]> parts;
        try {
            parts = unzip(bytes, broken);
        } catch (Throwable e) {
            report.stage = "zip";
            report.reason = "ما قدرتش نفتح الملف كأرشيف: " + e;
            return report;
        }
        boolean zipSignature = (bytes[0] & 0xFF) == 0x50 && (bytes[1] & 0xFF) == 0x4B;
        if (parts.isEmpty()) {
            report.stage = "zip";
            report.reason = !zipSignature ? "الملف ليس ملف PowerPoint (ليس أرشيف zip)"
                    : broken[0] ? "الملف ناقص أو تالف (لم يُنزَّل كاملاً)"
                    : "تعذّر فتح الملف كأرشيف";
            return report;
        }
        if (broken[0]) {
            // A cut archive still opens as far as it goes, and says so, instead of failing as if it were not a deck.
            report.reason = "الملف ناقص أو تالف (لم يُنزَّل كاملاً)";
        }
        String pres = presentationPart(parts);
        if (pres == null) {
            report.stage = "presentation";
            report.reason = "لم يُعثر على جزء العرض في الملف";
            return report;
        }
        Deck deck = new Deck();
        Element root = xml(parts.get(pres));
        if (root == null) {
            report.stage = "presentation-xml";
            report.reason = "تعذّر قراءة جزء العرض";
            return report;
        }
        readTheme(parts, deck, themePart(parts, pres));
        Element size = first(root, "sldSz");
        if (size != null) {
            double cx = num(size.getAttribute("cx")), cy = num(size.getAttribute("cy"));
            if (cx > 0 && cy > 0) {
                deck.widthPt = (float) (cx / EMU_PER_PT);
                deck.heightPt = (float) (cy / EMU_PER_PT);
            }
        }
        List<String> order = slideParts(parts, pres, root);
        if (order.isEmpty()) {
            // A deck that carries no slide at all is not a failure: it is a presentation with nothing in it yet.
            report.stage = "empty-deck";
            report.reason = "هذا العرض لا يحتوي على أي شريحة";
            report.deck = deck;
            return report;
        }
        for (String part : order) {
            byte[] data = parts.get(part);
            if (data == null) {
                report.slidesFailed++;
                continue;
            }
            Slide slide = null;
            try {
                slide = readSlide(data, parts, part, deck);
            } catch (RuntimeException | StackOverflowError | OutOfMemoryError e) {
                // One slide the reader cannot follow is one slide lost, not the whole deck.
                slide = null;
            }
            if (slide == null) {
                report.slidesFailed++;
                continue;
            }
            deck.slides.add(slide);
            report.slidesRead++;
        }
        report.deck = deck;
        if (deck.slides.isEmpty()) {
            report.stage = "slides-read";
            report.reason = "لم تُقرأ الشرائح";
        } else if (report.slidesFailed > 0) {
            report.reason = "بعض الشرائح لم تُقرأ";
        }
        return report;
    }

    /** The presentation part, found the way the package itself names it rather than by a fixed path. */
    private static String presentationPart(Map<String, byte[]> parts) {
        Map<String, String[]> typed = relsTyped(parts, "");
        for (String[] rel : typed.values()) {
            if (rel[0] != null && rel[0].endsWith("/officeDocument") && parts.containsKey(rel[1])) return rel[1];
        }
        byte[] types = parts.get("[Content_Types].xml");
        if (types != null) {
            Element ct = xml(types);
            for (Element o : kids(ct, "Override")) {
                String type = o.getAttribute("ContentType");
                String name = o.getAttribute("PartName");
                if (type == null || name == null) continue;
                if (!type.contains("presentationml.presentation")) continue;
                String clean = normalize(name);
                if (parts.containsKey(clean)) return clean;
            }
        }
        if (parts.containsKey("ppt/presentation.xml")) return "ppt/presentation.xml";
        for (String name : parts.keySet()) {
            if (!name.endsWith(".xml")) continue;
            Element root = xml(parts.get(name));
            if (root != null && "presentation".equals(root.getLocalName())) return name;
        }
        return null;
    }

    /** The slides in the presentation's own order, falling back to the package's own slide parts. */
    private static List<String> slideParts(Map<String, byte[]> parts, String pres, Element root) {
        Map<String, String[]> typed = relsTyped(parts, pres);
        List<String> out = new ArrayList<>();
        Element list = first(root, "sldIdLst");
        if (list != null) {
            for (Element id : kids(list, "sldId")) {
                String rid = relAttr(id, "id");
                if (rid == null) rid = attr(id, "id");
                String[] rel = rid == null ? null : typed.get(rid);
                if (rel != null && parts.containsKey(rel[1]) && !out.contains(rel[1])) out.add(rel[1]);
            }
        }
        if (out.isEmpty()) {
            // No order part, or an order that names nothing: every slide relationship the presentation holds, in order.
            for (String[] rel : typed.values()) {
                if (rel[0] != null && rel[0].endsWith("/slide") && parts.containsKey(rel[1]) && !out.contains(rel[1])) {
                    out.add(rel[1]);
                }
            }
        }
        if (out.isEmpty()) {
            for (String name : parts.keySet()) {
                if (!name.endsWith(".xml")) continue;
                Element slideRoot = xml(parts.get(name));
                if (slideRoot != null && "sld".equals(slideRoot.getLocalName())) out.add(name);
            }
            java.util.Collections.sort(out, (a, b) -> slideNumber(a) - slideNumber(b));
        }
        return out;
    }

    /** The theme part the presentation names, or the first theme in the package, or none. */
    private static String themePart(Map<String, byte[]> parts, String pres) {
        Map<String, String[]> typed = relsTyped(parts, pres);
        for (String[] rel : typed.values()) {
            if (rel[0] != null && rel[0].endsWith("/theme") && parts.containsKey(rel[1])) return rel[1];
        }
        if (parts.containsKey("ppt/theme/theme1.xml")) return "ppt/theme/theme1.xml";
        for (String name : parts.keySet()) {
            if (name.startsWith("ppt/theme/") && name.endsWith(".xml")) return name;
        }
        return null;
    }

    /** The relationships of a part, with their type: id to {type, target}. */
    private static Map<String, String[]> relsTyped(Map<String, byte[]> parts, String part) {
        Map<String, String[]> out = new HashMap<>();
        String base;
        String name;
        int slash = part.lastIndexOf('/');
        if (part.isEmpty()) {
            base = "";
            name = "";
        } else {
            base = part.substring(0, slash + 1);
            name = part.substring(slash + 1);
        }
        byte[] data = parts.get(base + "_rels/" + name + ".rels");
        if (data == null) return out;
        Element root = xml(data);
        if (root == null) return out;
        for (Element r : kids(root, "Relationship")) {
            String id = r.getAttribute("Id");
            String target = r.getAttribute("Target");
            String type = r.getAttribute("Type");
            if (id == null || target == null || target.isEmpty()) continue;
            if (target.startsWith("http")) continue;
            String full;
            if (target.startsWith("/")) full = normalize(target.substring(1));
            else full = normalize(base + target);
            out.put(id, new String[] {type, full});
        }
        return out;
    }

    /** Reads the deck, or null when the file is not a presentation this reader can follow. */
    public static Deck read(byte[] bytes) {
        return open(bytes).deck;
    }

    private static int slideNumber(String name) {
        int i = name.lastIndexOf("slide");
        StringBuilder sb = new StringBuilder();
        for (int k = i + 5; k < name.length() && Character.isDigit(name.charAt(k)); k++) sb.append(name.charAt(k));
        try {
            return sb.length() == 0 ? 0 : Integer.parseInt(sb.toString());
        } catch (NumberFormatException e) {
            return 0;
        }
    }

    private static void readTheme(Map<String, byte[]> parts, Deck deck, String themePart) {
        if (themePart == null) return;
        byte[] theme = parts.get(themePart);
        if (theme == null) return;
        Element root = xml(theme);
        if (root == null) return;
        Element scheme = first(root, "clrScheme");
        if (scheme != null) {
            for (Element slot : kids(scheme)) {
                String name = slot.getLocalName();
                Element value = kids(slot).isEmpty() ? null : kids(slot).get(0);
                if (name == null || value == null) continue;
                String hex = value.getAttribute("val");
                String local = value.getLocalName();
                if ("srgbClr".equals(local) && hex != null && !hex.isEmpty()) deck.colours.put(name, hex);
                else if ("sysClr".equals(local)) {
                    String last = value.getAttribute("lastClr");
                    if (last != null && !last.isEmpty()) deck.colours.put(name, last);
                }
            }
        }
        // A theme also carries its fill styles, which a background or a shape can point at by index instead of naming
        // a colour: p:bgRef idx="1002" is the theme's own gradient, and that is what PowerPoint's background panel writes.
        Element fmt = first(root, "fmtScheme");
        if (fmt != null) {
            Element fills = first(fmt, "fillStyleLst");
            if (fills != null) for (Element f : kids(fills)) deck.themeFills.add(f);
            Element bgFills = first(fmt, "bgFillStyleLst");
            if (bgFills != null) for (Element f : kids(bgFills)) deck.themeBgFills.add(f);
            Element lines = first(fmt, "lnStyleLst");
            if (lines != null) for (Element f : kids(lines)) deck.themeLines.add(f);
            Element effectStyles = first(fmt, "effectStyleLst");
            if (effectStyles != null) for (Element f : kids(effectStyles)) deck.themeEffects.add(f);
        }
        // The colours are also named by role: bg1, tx1, bg2 and tx2 are the master's colour map pointing at the theme's
        // own slots, and a dark deck maps bg1 to dk1. Without the map a slide whose background says bg1 finds nothing
        // and draws white, which reads as the colour not appearing at all.
        Map<String, String> map = clrMap(parts, themePart);
        if (map != null) {
            for (Map.Entry<String, String> entry : map.entrySet()) {
                String hex = deck.colours.get(entry.getValue());
                if (hex != null && !deck.colours.containsKey(entry.getKey())) deck.colours.put(entry.getKey(), hex);
            }
        }
        Element fontScheme = first(root, "fontScheme");
        if (fontScheme != null) {
            for (Element which : kids(fontScheme)) {
                String name = which.getLocalName();
                boolean major = "majorFont".equals(name);
                if (!major && !"minorFont".equals(name)) continue;
                String latin = faceOf(which, "latin"), cs = faceOf(which, "cs"), ea = faceOf(which, "ea");
                // The latin slot is what a reader without the other two needs, so it is the one that can stand in.
                if (major) {
                    if (latin != null) deck.majorFont = latin;
                    deck.majorCsFont = cs != null ? cs : latin;
                    deck.majorEaFont = ea != null ? ea : latin;
                } else {
                    if (latin != null) deck.minorFont = latin;
                    deck.minorCsFont = cs != null ? cs : latin;
                    deck.minorEaFont = ea != null ? ea : latin;
                }
            }
        }
    }

    /**
     * Joins runs that look the same, because a file splits a word across runs for its own reasons and each run is
     * shaped on its own: an Arabic letter at the end of one run cannot join the letter that starts the next, so a word
     * like "تفاعلية" comes out as "تفاع" and "لية" with a gap after the ع. Nothing visible changes when the split is
     * joined, and an equation run is never merged.
     */
    /** Diagnostic only: a harness can render the file with the run join switched off to show the defect it fixes. */
    private static final boolean noRunMerge = System.getProperty("eq.nomerge") != null;

    private static void mergeRuns(List<Run> runs) {
        int i = 1;
        while (i < runs.size()) {
            Run prev = runs.get(i - 1), next = runs.get(i);
            if (prev.math == null && next.math == null && sameLook(prev, next)
                    && prev.text != null && next.text != null && !prev.text.endsWith("\n")) {
                prev.text = prev.text + next.text;
                runs.remove(i);
                continue;
            }
            i++;
        }
    }

    /** Whether two runs are drawn with the same look, so their words can be shaped as one. */
    private static boolean sameLook(Run a, Run b) {
        return a.sizePt == b.sizePt && a.bold == b.bold && a.italic == b.italic
                && a.underline == b.underline && a.strike == b.strike && a.baseline == b.baseline
                && a.capsAll == b.capsAll && a.capsSmall == b.capsSmall && a.spacingPt == b.spacingPt
                && a.rtl == b.rtl
                && (a.colour == null ? b.colour == null : a.colour.equals(b.colour))
                && (a.font == null ? b.font == null : a.font.equals(b.font));
    }

    /**
     * A shape list with mc:AlternateContent opened: PowerPoint writes a shape only newer readers can show inside
     * mc:Choice, and an equation (a14:m) is always one of those. The Choice branch is the modern one and is what is
     * read; the Fallback is used only when the file has no Choice at all.
     */
    private static List<Element> expand(List<Element> kids) {
        List<Element> out = new ArrayList<>();
        for (Element k : kids) {
            if ("AlternateContent".equals(k.getLocalName())) {
                Element branch = first(k, "Choice");
                if (branch == null) branch = first(k, "Fallback");
                if (branch != null) out.addAll(expand(kids(branch)));
                continue;
            }
            out.add(k);
        }
        return out;
    }

    private static Slide readSlide(byte[] data, Map<String, byte[]> parts, String part, Deck deck) {
        Element root = xml(data);
        if (root == null) return null;
        Slide slide = new Slide();
        Element tree = first(root, "spTree");
        if (tree == null) return slide;
        Map<String, String> rels = rels(parts, part);
        slide.layoutPart = relatedPart(parts, part, "/slideLayout");
        Element bg = first(root, "bg");
        if (bg != null) readBackground(bg, parts, rels, deck, slide);
        if (slide.background == null && slide.background2 == null && slide.backgroundImage == null) {
            // A slide with no background of its own shows the one its layout, or the master under it, carries. A deck
            // whose master is coloured would otherwise draw its words on white and read as an empty slide.
            String layout = slide.layoutPart;
            boolean found = layout != null && backgroundOf(parts, layout, deck, slide);
            if (!found) {
                String master = layout == null ? null : relatedPart(parts, layout, "/slideMaster");
                if (master != null) backgroundOf(parts, master, deck, slide);
            }
        }
        // A placeholder on a slide usually carries no position of its own: the layout, and under it the master, say where
        // it goes. Without them every titled slide draws its title at 0,0 with no size, which is a blank slide.
        Map<String, Placeholder> placeholders = placeholders(parts, part, deck);
        List<Element> shapes = expand(kids(tree));
        for (Element shape : shapes) {
            try {
                readShape(shape, slide.boxes, parts, rels, deck, placeholders, 1f, 1f, 0, 0, 0, part);
            } catch (RuntimeException e) {
                // A shape the reader cannot follow is one shape missing from the slide, not a slide lost.
            }
        }
        return slide;
    }

    /**
     * One shape of a slide, added to the slide's list. A group's children are placed through the group's own
     * coordinate space, so a group that scales its children lands where the file puts them.
     */
    private static void readShape(Element shape, List<Box> out, Map<String, byte[]> parts,
            Map<String, String> rels, Deck deck, Map<String, Placeholder> placeholders,
            float sx, float sy, float dx, float dy, int depth) {
        readShape(shape, out, parts, rels, deck, placeholders, sx, sy, dx, dy, depth, null);
    }

    private static void readShape(Element shape, List<Box> out, Map<String, byte[]> parts,
            Map<String, String> rels, Deck deck, Map<String, Placeholder> placeholders,
            float sx, float sy, float dx, float dy, int depth, String shapePart) {
        readShape(shape, out, parts, rels, deck, placeholders, sx, sy, dx, dy, depth, shapePart, false, false);
    }

    /** sx/sy may be negative: a group that flips its children mirrors their space, so the scale carries the sign. */
    private static void readShape(Element shape, List<Box> out, Map<String, byte[]> parts,
            Map<String, String> rels, Deck deck, Map<String, Placeholder> placeholders,
            float sx, float sy, float dx, float dy, int depth, String shapePart, boolean flipH, boolean flipV) {
        if (shape == null || depth > 4) return;
        String n = shape.getLocalName();
        if (n == null) return;
        if ("grpSp".equals(n)) {
            Element xfrm = first(first(shape, "grpSpPr"), "xfrm");
            float gx = 0, gy = 0, gw = 0, gh = 0, chx = 0, chy = 0, chw = 0, chh = 0;
            if (xfrm != null) {
                Element off = first(xfrm, "off");
                Element ext = first(xfrm, "ext");
                Element chOff = first(xfrm, "chOff");
                Element chExt = first(xfrm, "chExt");
                if (off != null) {
                    gx = (float) (num(off.getAttribute("x")) / EMU_PER_PT);
                    gy = (float) (num(off.getAttribute("y")) / EMU_PER_PT);
                }
                if (ext != null) {
                    gw = (float) (num(ext.getAttribute("cx")) / EMU_PER_PT);
                    gh = (float) (num(ext.getAttribute("cy")) / EMU_PER_PT);
                }
                if (chOff != null) {
                    chx = (float) (num(chOff.getAttribute("x")) / EMU_PER_PT);
                    chy = (float) (num(chOff.getAttribute("y")) / EMU_PER_PT);
                }
                if (chExt != null) {
                    chw = (float) (num(chExt.getAttribute("cx")) / EMU_PER_PT);
                    chh = (float) (num(chExt.getAttribute("cy")) / EMU_PER_PT);
                }
            }
            // A group whose child space has no size cannot scale anything: its children are taken as they are.
            float kx = chw > 0 && gw > 0 ? gw / chw : 1, ky = chh > 0 && gh > 0 ? gh / chh : 1;
            // A flipped group mirrors the space its children are placed in: PowerPoint turns the geometry over and
            // keeps the words upright, so the mirror belongs in the placement, not in the glyphs.
            boolean gFlipH = xfrm != null && truth(xfrm.getAttribute("flipH"));
            boolean gFlipV = xfrm != null && truth(xfrm.getAttribute("flipV"));
            float kxStep = gFlipH ? -kx : kx, kyStep = gFlipV ? -ky : ky;
            float dxStep = gFlipH ? dx + (chx * kx + gx + gw) * sx : dx + gx - chx * kx * sx;
            float dyStep = gFlipV ? dy + (chy * ky + gy + gh) * sy : dy + gy - chy * ky * sy;
            for (Element child : expand(kids(shape))) {
                readShape(child, out, parts, rels, deck, placeholders, sx * kxStep, sy * kyStep,
                        dxStep, dyStep, depth + 1, shapePart, flipH ^ gFlipH, flipV ^ gFlipV);
            }
            return;
        }
        if ("graphicFrame".equals(n)) {
            Element chartRef = first(shape, "chart");
            Element relIds = first(first(shape, "graphicData"), "relIds");
            if (chartRef != null) {
                readChart(shape, chartRef, out, parts, rels, deck, sx, sy, dx, dy);
            } else if (relIds != null) {
                readDiagram(shape, relIds, out, parts, rels, deck, sx, sy, dx, dy);
            } else {
                readTable(shape, out, deck, sx, sy, dx, dy);
            }
            return;
        }
        boolean pic = "pic".equals(n);
        if (!pic && !"sp".equals(n) && !"cxnSp".equals(n)) return;
        Element spPr = first(shape, "spPr");
        Element xfrm = spPr == null ? null : first(spPr, "xfrm");
        Box box = new Box();
        Element meta = first(shape,"cNvPr");
        if (meta != null) {
            box.shapeId = meta.getAttribute("id");
            box.name = meta.getAttribute("name");
            box.altText = meta.getAttribute("descr");
            Element click = first(meta, "hlinkClick");
            String rid = click == null ? null : relAttr(click, "id");
            if (rid != null) box.link = externalLinks(parts, shapePart).get(rid);
        }
        if ("cxnSp".equals(n)) {
            Element start=first(shape,"stCxn"),end=first(shape,"endCxn");
            if(start!=null)box.fromId=start.getAttribute("id");
            if(end!=null)box.toId=end.getAttribute("id");
        }
        if (xfrm != null) {
            Element off = first(xfrm, "off");
            Element ext = first(xfrm, "ext");
            if (off != null) {
                box.xPt = (float) (num(off.getAttribute("x")) / EMU_PER_PT);
                box.yPt = (float) (num(off.getAttribute("y")) / EMU_PER_PT);
            }
            if (ext != null) {
                box.wPt = (float) (num(ext.getAttribute("cx")) / EMU_PER_PT);
                box.hPt = (float) (num(ext.getAttribute("cy")) / EMU_PER_PT);
            }
        }
        Element nvShape = first(shape, "nvSpPr");
        Element phShape = nvShape == null ? null : first(nvShape, "ph");
        if (phShape != null) {
            String own = phShape.getAttribute("type");
            box.phType = own == null || own.isEmpty() ? "obj" : own;
            String idx = phShape.getAttribute("idx");
            box.phIdx = idx == null || idx.isEmpty() ? 0 : parseIndex(idx);
        }
        Placeholder inherited = placeholderFor(phShape, placeholders);
        if (inherited != null) {
            // The slide left the box, and usually the words' size too, to its layout.
            if (box.wPt <= 0 || box.hPt <= 0) {
                box.xPt = inherited.x;
                box.yPt = inherited.y;
                box.wPt = inherited.w;
                box.hPt = inherited.h;
            }
            box.defaultSizePt = inherited.sizePt;
            box.defaultColour = inherited.colour;
            String kind = phShape.getAttribute("type");
            if (kind == null || kind.isEmpty() || "obj".equals(kind) || "body".equals(kind)) {
                // A content placeholder follows the body style, not the title's, and its first level is bulleted.
                if (inherited.bodySizePt > 0) box.defaultSizePt = inherited.bodySizePt;
                if (inherited.bodyColour != null) box.defaultColour = inherited.bodyColour;
                box.defaultBullet = inherited.bodyBullet == null ? "•" : inherited.bodyBullet;
            }
        }
        box.xPt = box.xPt * sx + dx;
        box.yPt = box.yPt * sy + dy;
        box.wPt *= sx;
        box.hPt *= sy;
        if (box.wPt < 0) { box.xPt += box.wPt; box.wPt = -box.wPt; }
        if (box.hPt < 0) { box.yPt += box.hPt; box.hPt = -box.hPt; }
        if (xfrm != null) {
            String rot = xfrm.getAttribute("rot");
            if (rot != null && !rot.isEmpty()) {
                try {
                    box.rot = Float.parseFloat(rot) / 60000f;
                } catch (NumberFormatException ignored) {
                    box.rot = 0;
                }
            }
        }
        Element geom = spPr == null ? null : first(spPr, "prstGeom");
        if (geom != null) {
            String prst = geom.getAttribute("prst");
            if (!prst.isEmpty()) box.kind = prst;
            box.adjustments = com.hyv.excelviewer.DrawingGeometry.adjustments(geom);
        }
        box.customElement = spPr == null ? null : first(spPr, "custGeom");
        if (xfrm != null) {
            box.flipH = truth(xfrm.getAttribute("flipH")) ^ flipH;
            box.flipV = truth(xfrm.getAttribute("flipV")) ^ flipV;
        }
        box.line = "line".equals(box.kind) || "lineInv".equals(box.kind);
        if (box.line && box.hPt <= 0.5f) box.hPt = 0.5f;
        if (spPr != null) {
            Element solid = direct(spPr,"solidFill"), opacity = first(solid,"alpha");
            box.fill = colour(solid,deck);
            if (opacity != null) box.fillAlpha = pct(opacity.getAttribute("val"));
            Element effects=direct(spPr,"effectLst");
            readEffects(effects, box, deck);
            Element reflection=direct(effects,"reflection");
            if (reflection!=null && (reflection.getAttribute("dir").isEmpty() || "5400000".equals(reflection.getAttribute("dir")))) {
                box.reflectionExtent=reflection.hasAttribute("endPos")?pct(reflection.getAttribute("endPos")):1;
                box.reflectionDistance=effectLength(reflection,"dist");
                box.reflectionStartAlpha=reflection.hasAttribute("stA")?pct(reflection.getAttribute("stA")):1;
                box.reflectionEndAlpha=pct(reflection.getAttribute("endA"));
            }
            Element pattern = direct(spPr,"pattFill");
            if (pattern != null) {
                box.pattern = pattern.getAttribute("prst");
                box.fill = colour(direct(pattern,"fgClr"),deck);
                box.patternBackground = colour(direct(pattern,"bgClr"),deck);
            }
            Element grad = direct(spPr, "gradFill");
            if (grad != null) {
                Element lin = direct(grad,"lin"), path = direct(grad,"path");
                if (lin != null) box.gradientAngle = (float)(num(lin.getAttribute("ang"))/60000);
                box.radial = path != null && "circle".equals(path.getAttribute("path"));
                // A gradient is drawn as the two colours it runs between; the shading between them is the view's.
                java.util.List<Element> stops = new ArrayList<>();
                Element list = first(grad, "gsLst");
                if (list != null) stops = kids(list, "gs");
                if (stops.size() >= 2) {
                    box.fill = colour(stops.get(0), deck);
                    box.fill2 = colour(stops.get(stops.size() - 1), deck);
                } else if (stops.size() == 1) {
                    box.fill = colour(stops.get(0), deck);
                }
            }
            Element ln = direct(spPr, "ln");
            if (ln != null) {
                Element lnFill = first(ln, "solidFill");
                box.dash = property(ln,"prstDash","val");
                box.head = property(ln,"headEnd","type"); box.tail = property(ln,"tailEnd","type");
                box.cap = ln.getAttribute("cap"); box.compound = ln.getAttribute("cmpd");
                box.join = direct(ln,"miter") != null ? "miter" : direct(ln,"bevel") != null ? "bevel" : "round";
                box.stroke = colour(lnFill, deck);
                double w = num(ln.getAttribute("w"));
                if (w > 0) box.strokePt = (float) Math.max(0.25, Math.min(20, w / EMU_PER_PT));
            }
        }
        // Most shapes take their fill, outline and shadow from the theme by reference, not from their own properties:
        // a:fillRef idx="3" with accent1 is the shape's blue, a:lnRef idx="2" is a 3pt line, a:effectRef idx="1" is the
        // theme's shadow. Each reference names the colour its style takes where the style writes phClr.
        Element style = first(shape, "style");
        if (style != null) {
            if (box.defaultColour == null && !box.line) box.defaultColour = colour(direct(style, "fontRef"), deck);
            if (box.fill == null && direct(spPr, "noFill") == null && direct(spPr, "pattFill") == null) {
                Element fillRef = first(style, "fillRef");
                int idx = refIndex(fillRef);
                if (idx > 0) {
                    Element themeFillEl = themeFill(deck, idx);
                    String previous = deck.phClr;
                    deck.phClr = colour(fillRef, deck);
                    if (themeFillEl != null) {
                        String[] colours = fillColours(themeFillEl, deck);
                        if (colours != null && colours[0] != null) {
                            box.fill = colours[0];
                            box.fill2 = colours[1];
                            Element grad = "gradFill".equals(themeFillEl.getLocalName())
                                    ? themeFillEl : first(themeFillEl, "gradFill");
                            if (grad != null) {
                                Element lin = direct(grad, "lin"), path = direct(grad, "path");
                                if (lin != null) box.gradientAngle = (float) (num(lin.getAttribute("ang")) / 60000);
                                box.radial = path != null && "circle".equals(path.getAttribute("path"));
                            }
                        }
                    }
                    // A theme fill the reader cannot follow still gives the shape the reference's own colour.
                    if (box.fill == null) box.fill = colour(fillRef, deck);
                    deck.phClr = previous;
                }
            }
            Element ownLn = direct(spPr, "ln");
            if (box.stroke == null && first(ownLn, "noFill") == null) {
                Element lnRef = first(style, "lnRef");
                int idx = refIndex(lnRef);
                Element themeLn = idx > 0 && idx <= deck.themeLines.size() ? deck.themeLines.get(idx - 1) : null;
                String previous = deck.phClr;
                deck.phClr = colour(lnRef, deck);
                if (themeLn != null && direct(themeLn, "noFill") == null) {
                    Element solidLn = first(themeLn, "solidFill");
                    String lineColour = colour(solidLn, deck);
                    if (lineColour == null) {
                        Element gradLn = first(themeLn, "gradFill");
                        Element firstStop = gradLn == null ? null : first(first(gradLn, "gsLst"), "gs");
                        lineColour = colour(firstStop, deck);
                    }
                    if (lineColour != null) box.stroke = lineColour;
                    // A shape that writes its own width keeps it: the theme's 3pt line is not what a 1pt line asks for.
                    if (num(ownLn == null ? "" : ownLn.getAttribute("w")) <= 0) {
                        double w = num(themeLn.getAttribute("w"));
                        if (w > 0) box.strokePt = (float) Math.max(0.25, Math.min(20, w / EMU_PER_PT));
                    }
                    if (box.dash == null) box.dash = property(themeLn, "prstDash", "val");
                } else if (box.stroke == null) {
                    box.stroke = colour(lnRef, deck);
                }
                deck.phClr = previous;
            }
            // A shape with an effect list of its own says what it wants, even when that is nothing at all.
            if (direct(spPr, "effectLst") == null && box.shadow == null && box.glow == null) {
                Element effectRef = first(style, "effectRef");
                int idx = refIndex(effectRef);
                if (idx > 0 && idx <= deck.themeEffects.size()) {
                    String previous = deck.phClr;
                    deck.phClr = colour(effectRef, deck);
                    readEffects(direct(deck.themeEffects.get(idx - 1), "effectLst"), box, deck);
                    deck.phClr = previous;
                }
            }
        }
        // A shape can carry a picture as its fill, not only a p:pic: PowerPoint puts an image inside an ellipse or a
        // rounded rectangle that way, with a white outline around it. Without this the geometry is painted with the
        // outline's colour and the picture never appears, which reads as a plain white disc.
        Element shapeBlipFill = spPr == null ? null : direct(spPr, "blipFill");
        if (!pic && shapeBlipFill != null) {
            Element shapeBlip = direct(shapeBlipFill, "blip");
            String shapeRid = shapeBlip == null ? null : relAttr(shapeBlip, "embed");
            String shapeTarget = shapeRid == null ? null : rels.get(shapeRid);
            if (shapeTarget != null && parts.get(shapeTarget) != null) {
                box.picture = parts.get(shapeTarget);
                box.fill = null;
                box.pictureSvg = svgCopy(shapeBlip, rels, parts);
                readPictureColour(shapeBlip, box);
                readPictureEffects(spPr, box);
                Element srcRect = direct(shapeBlipFill, "srcRect");
                if (srcRect != null) {
                    box.cropL = pct(srcRect.getAttribute("l"));
                    box.cropR = pct(srcRect.getAttribute("r"));
                    box.cropT = pct(srcRect.getAttribute("t"));
                    box.cropB = pct(srcRect.getAttribute("b"));
                }
            }
        }
        if (pic) {
            Element blipFill = first(shape, "blipFill");
            Element blip = blipFill == null ? null : first(blipFill, "blip");
            String rid = blip == null ? null : relAttr(blip, "embed");
            if (rid == null && blip != null) rid = attr(blip, "r:embed");
            String target = rid == null ? null : rels.get(rid);
            if (target != null) box.picture = parts.get(target);
            box.pictureSvg = svgCopy(blip, rels, parts);
            Element srcRect = blipFill == null ? null : first(blipFill, "srcRect");
            if (srcRect != null) {
                box.cropL = pct(srcRect.getAttribute("l"));
                box.cropR = pct(srcRect.getAttribute("r"));
                box.cropT = pct(srcRect.getAttribute("t"));
                box.cropB = pct(srcRect.getAttribute("b"));
            }
            if (box.picture != null) {
                box.fill = null;
                // The picture's own outline stays: a picture with a red 6 pt border is a picture with a border, and
                // clearing it here is what made every bordered picture draw without its frame.
                readPictureColour(blip, box);
                readPictureEffects(spPr, box);
            }
        }
        Element txBody = first(shape, "txBody");
        if (txBody != null) readText(txBody, box, deck);
        out.add(box);
    }

    /**
     * A table on a slide, as one box per cell: the frame's own position, the column widths and row heights the table
     * gives, and each cell's words in the cell. A table is drawn as the grid it is, so its rows line up with the file.
     */
    private static void readTable(Element frame, List<Box> out, Deck deck, float sx, float sy, float dx, float dy) {
        Element tbl = first(frame, "tbl");
        if (tbl == null) return;
        Element xfrm = first(frame, "xfrm");
        float x = 0, y = 0;
        if (xfrm != null) {
            Element off = first(xfrm, "off");
            if (off != null) {
                x = (float) (num(off.getAttribute("x")) / EMU_PER_PT);
                y = (float) (num(off.getAttribute("y")) / EMU_PER_PT);
            }
        }
        x = x * sx + dx;
        y = y * sy + dy;
        Element grid = first(tbl, "tblGrid");
        List<Float> widths = new ArrayList<>();
        if (grid != null) {
            for (Element col : kids(grid, "gridCol")) {
                widths.add((float) (num(col.getAttribute("w")) / EMU_PER_PT * sx));
            }
        }
        if (widths.isEmpty()) return;
        // A table's first row is a header when the table says so: it takes the theme's accent as its fill and white words,
        // which is what the built-in table styles draw. The style's own id is not resolved beyond this.
        Element tblPr = first(tbl, "tblPr");
        boolean headerRow = tblPr != null && "1".equals(tblPr.getAttribute("firstRow"));
        boolean bandRow = tblPr != null && "1".equals(tblPr.getAttribute("bandRow"));
        String accent = deck.colours.get("accent1");
        int rowIndex = 0;
        float rowTop = y;
        for (Element tr : kids(tbl, "tr")) {
            float rowHeight = (float) (num(tr.getAttribute("h")) / EMU_PER_PT * sy);
            float cellLeft = x;
            int col = 0;
            for (Element tc : kids(tr, "tc")) {
                if (col >= widths.size()) break;
                float w = widths.get(col);
                Box cell = new Box();
                cell.xPt = cellLeft;
                cell.yPt = rowTop;
                cell.wPt = w;
                cell.hPt = Math.max(1, rowHeight);
                cell.stroke = "BFBFBF";
                cell.strokePt = 0.75f;
                cell.insetL = 3.6f;
                cell.insetR = 3.6f;
                cell.insetT = 1.8f;
                cell.insetB = 1.8f;
                Element tcPr = first(tc, "tcPr");
                // A cell's fill lives in the cell's own properties. The words inside the cell carry a solidFill too, and
                // they come first in the file, so reading the first fill in the cell paints the text colour as the cell.
                Element cellFill = tcPr == null ? null : first(tcPr, "solidFill");
                if (cellFill != null) cell.fill = colour(cellFill, deck);
                if (cell.fill == null && headerRow && rowIndex == 0 && accent != null) {
                    cell.fill = accent;
                    cell.defaultColour = "FFFFFF";
                }
                // The default table style stripes the body: the theme's accent at 40% and then 20% tint, which is what
                // PowerPoint's Medium Style 2 - Accent 1 draws. The tints are mixed in linear light, not on the bytes.
                if (cell.fill == null && bandRow && accent != null && (!headerRow || rowIndex > 0)) {
                    int band = headerRow ? rowIndex - 1 : rowIndex;
                    cell.fill = tintLinear(accent, band % 2 == 0 ? 0.40 : 0.20);
                }
                Element txBody = first(tc, "txBody");
                if (txBody != null) readText(txBody, cell, deck);
                out.add(cell);
                cellLeft += w;
                col++;
            }
            rowTop += rowHeight;
            rowIndex++;
        }
    }

    /** The picture a background element carries, if it carries one. */
    private static byte[] backgroundPicture(Element bg, Map<String, byte[]> parts, Map<String, String> rels) {
        Element blipFill = bg == null ? null : first(bg, "blipFill");
        Element blip = blipFill == null ? null : first(blipFill, "blip");
        String rid = blip == null ? null : relAttr(blip, "embed");
        String target = rid == null ? null : rels.get(rid);
        return target == null ? null : parts.get(target);
    }

    /**
     * One background element: a colour, the two ends of a gradient, a picture, or a theme fill the element points at by
     * index. PowerPoint's own background panel writes the last form, p:bgRef, so a slide coloured from that panel carries
     * no colour of its own at all, and reading only a direct solidFill leaves it white.
     */
    private static void readBackground(Element bg, Map<String, byte[]> parts, Map<String, String> rels,
            Deck deck, Slide slide) {
        if (bg == null) return;
        Element ref = first(bg, "bgRef");
        if (ref != null) {
            int idx = 0;
            String raw = ref.getAttribute("idx");
            if (raw != null && !raw.isEmpty()) {
                try {
                    idx = Integer.parseInt(raw.trim());
                } catch (NumberFormatException ignored) {
                    idx = 0;
                }
            }
            Element fill = themeFill(deck, idx);
            if (fill != null) {
                String previous = deck.phClr;
                // The reference names the colour the theme fill takes where it writes phClr.
                deck.phClr = colour(ref, deck);
                paintBackground(fill, deck, slide);
                deck.phClr = previous;
                return;
            }
        }
        paintBackground(bg, deck, slide);
        slide.backgroundImage = backgroundPicture(bg, parts, rels);
    }

    /**
     * A colour mixed towards white by the tint value in linear light, which is how a table style's tinted band comes
     * out: the bytes are gamma-encoded, so mixing them directly gives a band that is visibly too dark.
     */
    private static String tintLinear(String hex, double tint) {
        if (hex == null || hex.length() < 6) return null;
        StringBuilder out = new StringBuilder(6);
        for (int i = 0; i < 3; i++) {
            double c = Integer.parseInt(hex.substring(i * 2, i * 2 + 2), 16) / 255.0;
            double linear = c <= 0.04045 ? c / 12.92 : Math.pow((c + 0.055) / 1.055, 2.4);
            double mixed = linear * tint + (1 - tint);
            double encoded = mixed <= 0.0031308 ? mixed * 12.92 : 1.055 * Math.pow(mixed, 1 / 2.4) - 0.055;
            int v = (int) Math.round(encoded * 255);
            out.append(String.format(Locale.ROOT, "%02X", Math.max(0, Math.min(255, v))));
        }
        return out.toString();
    }

    /** The index a style reference points at, or 0 when it points nowhere. */
    private static int refIndex(Element ref) {
        if (ref == null) return 0;
        String raw = ref.getAttribute("idx");
        if (raw == null || raw.isEmpty()) return 0;
        try {
            return Integer.parseInt(raw.trim());
        } catch (NumberFormatException e) {
            return 0;
        }
    }

    /**
     * The shadow, glow and soft edge an effect list asks for. The list is either the shape's own effectLst or the one
     * inside a theme effect style, which is where a:effectRef sends it, and both write phClr the same way.
     */
    private static void readEffects(Element effects, Box box, Deck deck) {
        if (effects == null) return;
        Element shadow = direct(effects, "outerShdw"), glow = direct(effects, "glow"), soft = direct(effects, "softEdge");
        if (shadow != null) {
            box.shadow = colour(shadow, deck);
            box.shadowBlur = effectLength(shadow, "blurRad");
            float d = effectLength(shadow, "dist");
            double theta = Math.toRadians(num(shadow.getAttribute("dir")) / 60000);
            box.shadowX = (float) (Math.cos(theta) * d);
            box.shadowY = (float) (Math.sin(theta) * d);
            box.shadowAlpha = effectAlpha(shadow);
        }
        if (glow != null) {
            box.glow = colour(glow, deck);
            box.glowBlur = effectLength(glow, "rad");
            box.glowAlpha = effectAlpha(glow);
        }
        if (soft != null) box.softBlur = effectLength(soft, "rad");
    }

    /** The theme's fill at an index, as p:bgRef and a:fillRef count them: 1..999 the fill styles, 1001 up the backgrounds. */
    private static Element themeFill(Deck deck, int idx) {
        if (idx >= 1001) {
            int i = idx - 1001;
            return i >= 0 && i < deck.themeBgFills.size() ? deck.themeBgFills.get(i) : null;
        }
        int i = idx - 1;
        return i >= 0 && i < deck.themeFills.size() ? deck.themeFills.get(i) : null;
    }

    /**
     * The colours a fill draws with: one for a solid fill, the two ends for a gradient, none for a picture or nothing.
     * A gradient with more than two stops is drawn between its first and last, which is the run the eye sees.
     */
    private static String[] fillColours(Element fill, Deck deck) {
        if (fill == null) return null;
        // The element handed in can itself be the fill, which is how the theme hands one over, so its own name counts.
        String name = fill.getLocalName();
        Element grad = "gradFill".equals(name) ? fill : first(fill, "gradFill");
        if (grad != null) {
            Element list = first(grad, "gsLst");
            List<Element> stops = list == null ? new ArrayList<Element>() : kids(list, "gs");
            if (stops.size() >= 2) {
                String from = colour(stops.get(0), deck);
                String to = colour(stops.get(stops.size() - 1), deck);
                return from == null && to == null ? null : new String[] { from, to };
            }
            if (stops.size() == 1) {
                String only = colour(stops.get(0), deck);
                return only == null ? null : new String[] { only, null };
            }
            return null;
        }
        Element solidFill = "solidFill".equals(name) ? fill : first(fill, "solidFill");
        String solid = colour(solidFill, deck);
        return solid == null ? null : new String[] { solid, null };
    }

    /** Puts a fill's colours, and a gradient's direction, on a slide's background. */
    private static void paintBackground(Element fill, Deck deck, Slide slide) {
        String[] colours = fillColours(fill, deck);
        if (colours == null) return;
        slide.background = colours[0];
        slide.background2 = colours[1];
        // A gradient with three or more stops is drawn from all of them, so a three-colour band keeps its middle.
        Element stopsGrad = "gradFill".equals(fill.getLocalName()) ? fill : first(fill, "gradFill");
        Element stopList = stopsGrad == null ? null : first(stopsGrad, "gsLst");
        List<Element> stops = stopList == null ? new ArrayList<Element>() : kids(stopList, "gs");
        if (stops.size() >= 2) {
            List<String> hexes = new ArrayList<>();
            List<Float> positions = new ArrayList<>();
            for (Element stop : stops) {
                String hex = colour(stop, deck);
                if (hex == null) {
                    hexes.clear();
                    break;
                }
                String pos = stop.getAttribute("pos");
                float at = 0;
                if (pos != null && !pos.isEmpty()) at = (float) (num(pos) / 100000.0);
                hexes.add(hex);
                positions.add(at);
            }
            if (hexes.size() >= 2) {
                slide.backgroundStops.clear();
                slide.backgroundStops.addAll(hexes);
                slide.backgroundStopPositions.clear();
                slide.backgroundStopPositions.addAll(positions);
            }
        }
        Element grad = "gradFill".equals(fill.getLocalName()) ? fill : first(fill, "gradFill");
        Element path = grad == null ? null : direct(grad, "path");
        slide.backgroundRadial = path != null;
        Element toRect = path == null ? null : first(path, "fillToRect");
        if (toRect != null) {
            // The rectangle a gradient fills into: its middle is where a radial one starts, and the theme puts that
            // rectangle outside the slide for its spotlight backgrounds.
            double left = num(toRect.getAttribute("l")) / 100000.0;
            double top = num(toRect.getAttribute("t")) / 100000.0;
            double right = 1 - num(toRect.getAttribute("r")) / 100000.0;
            double bottom = 1 - num(toRect.getAttribute("b")) / 100000.0;
            // A centre the file puts outside the slide is pulled to its edge: the fade still reads as a fade instead of
            // flattening the whole slide into one shade.
            slide.backgroundCentreX = (float) Math.max(0, Math.min(1, (left + right) / 2));
            slide.backgroundCentreY = (float) Math.max(0, Math.min(1, (top + bottom) / 2));
        }
        Element lin = grad == null ? null : first(grad, "lin");
        if (lin != null) {
            String ang = lin.getAttribute("ang");
            if (ang != null && !ang.isEmpty()) slide.backgroundAngle = (float) (num(ang) / 60000.0);
        }
    }

    /** The background a layout or master part carries, painted onto the slide; false when the part carries none. */
    private static boolean backgroundOf(Map<String, byte[]> parts, String part, Deck deck, Slide slide) {
        byte[] data = parts.get(part);
        if (data == null) return false;
        Element root = xml(data);
        Element bg = root == null ? null : first(root, "bg");
        if (bg == null) return false;
        readBackground(bg, parts, rels(parts, part), deck, slide);
        return slide.background != null || slide.background2 != null || slide.backgroundImage != null;
    }

    /**
     * A chart on a slide: its frame, its kind, its title and the values the chart part caches. The cached values are what
     * the file itself carries for a reader that will not open the embedded workbook, so a chart draws without one.
     */
        /**
     * One chart on a slide: its box from the graphic frame, its content from the chart part the frame names.
     * The reading is the shared chart reader's, so a chart here, in a page and in a sheet is the same chart.
     */
    /**
     * A SmartArt frame. The frame names four parts (data, layout, quick style, colours), and the data part names a
     * fifth: the drawing Office saved with the last layout it made, as ordinary shapes. Those shapes are drawn here,
     * inside the frame, from its own corner; that is what Office itself shows, not a layout guessed by this app.
     * A frame whose file carries no such drawing says so in one line instead of leaving an empty box.
     */
    private static void readDiagram(Element frame, Element relIds, List<Box> out, Map<String, byte[]> parts,
            Map<String, String> rels, Deck deck, float sx, float sy, float dx, float dy) {
        float fx = 0f, fy = 0f, fw = 0f, fh = 0f;
        Element xfrm = first(frame, "xfrm");
        if (xfrm != null) {
            Element off = first(xfrm, "off");
            Element ext = first(xfrm, "ext");
            if (off != null) {
                fx = (float) (num(off.getAttribute("x")) / EMU_PER_PT);
                fy = (float) (num(off.getAttribute("y")) / EMU_PER_PT);
            }
            if (ext != null) {
                fw = (float) (num(ext.getAttribute("cx")) / EMU_PER_PT);
                fh = (float) (num(ext.getAttribute("cy")) / EMU_PER_PT);
            }
        }
        String drawingPart = diagramDrawingPart(relIds, rels, parts);
        Element root = drawingPart == null ? null : xml(parts.get(drawingPart));
        Element tree = root == null ? null : first(root, "spTree");
        List<Element> shapes = tree == null ? new ArrayList<Element>() : kids(tree);
        if (shapes.isEmpty()) {
            Box note = new Box();
            note.xPt = fx * sx + dx;
            note.yPt = fy * sy + dy;
            note.wPt = fw * sx;
            note.hPt = fh * sy;
            note.note = com.hyv.excelviewer.pptx.SlideView.MSG_DIAGRAM_UNREADABLE;
            out.add(note);
            return;
        }
        Map<String, String> drawingRels = drawingPart == null ? rels : rels(parts, drawingPart);
        for (Element child : shapes) {
            String local = child.getLocalName();
            if (!"sp".equals(local) && !"grpSp".equals(local) && !"cxnSp".equals(local)) continue;
            readShape(child, out, parts, drawingRels, deck, java.util.Collections.<String, Placeholder>emptyMap(),
                    sx, sy, dx + fx * sx, dy + fy * sy, 1, drawingPart);
        }
    }

    /**
     * The drawing part a diagram's data part names. The frame's relIds name the data part; that part's own extension
     * list carries the relationship id of the drawing, resolved against the part that holds the frame.
     */
    private static String diagramDrawingPart(Element relIds, Map<String, String> rels, Map<String, byte[]> parts) {
        String dmRid = relAttr(relIds, "dm");
        if (dmRid == null) dmRid = attr(relIds, "r:dm");
        String dataPart = dmRid == null ? null : rels.get(dmRid);
        if (dataPart == null) return null;
        Element data = xml(parts.get(dataPart));
        Element ext = data == null ? null : first(data, "dataModelExt");
        String rid = ext == null ? null : relAttr(ext, "relId");
        if (rid == null && ext != null) rid = attr(ext, "relId");
        String drawing = rid == null ? null : rels.get(rid);
        return drawing != null && parts.containsKey(drawing) ? drawing : null;
    }

    private static void readChart(Element frame, Element chartRef, List<Box> out, Map<String, byte[]> parts,
            Map<String, String> rels, Deck deck, float sx, float sy, float dx, float dy) {
        String rid = relAttr(chartRef, "id");
        String target = rid == null ? null : rels.get(rid);
        byte[] data = target == null ? null : parts.get(target);
        if (data == null) return;
        Element root = xml(data);
        if (root == null) return;
        Box box = new Box();
        box.chart = com.hyv.excelviewer.chart.ChartReader.read(root, deck.colours);
        Element xfrm = first(frame, "xfrm");
        if (xfrm != null) {
            Element off = first(xfrm, "off");
            Element ext = first(xfrm, "ext");
            if (off != null) {
                box.xPt = (float) (num(off.getAttribute("x")) / EMU_PER_PT);
                box.yPt = (float) (num(off.getAttribute("y")) / EMU_PER_PT);
            }
            if (ext != null) {
                box.wPt = (float) (num(ext.getAttribute("cx")) / EMU_PER_PT);
                box.hPt = (float) (num(ext.getAttribute("cy")) / EMU_PER_PT);
            }
        }
        box.xPt = box.xPt * sx + dx;
        box.yPt = box.yPt * sy + dy;
        box.wPt *= sx;
        box.hPt *= sy;
        if (box.wPt <= 0 || box.hPt <= 0) return;
        out.add(box);
    }

    /** The boxes a slide's layout and master give its placeholders, by placeholder index and by placeholder kind. */
    private static Map<String, Placeholder> placeholders(Map<String, byte[]> parts, String slidePart, Deck deck) {
        Map<String, Placeholder> out = new HashMap<>();
        String layout = relatedPart(parts, slidePart, "/slideLayout");
        if (layout != null) {
            String master = relatedPart(parts, layout, "/slideMaster");
            Map<String, float[]> sizes = new HashMap<>();
            Map<String, String> colours = new HashMap<>();
            Map<String, String> bullets = new HashMap<>();
            byte[] masterData = null;
            if (master != null) {
                masterData = parts.get(master);
                readTxStyles(masterData == null ? null : xml(masterData), sizes, colours, bullets, deck);
            }
            // The layout first: it is the part that decides where a placeholder goes. The master comes second and only
            // fills in what the layout left out, because a master's own placeholder sits somewhere else on the page.
            byte[] data = parts.get(layout);
            Element root = data == null ? null : xml(data);
            if (root != null) {
                Element tree = first(root, "spTree");
                if (tree != null) collectFrom(tree, out, sizes, colours, bullets, deck);
            }
            Element masterRoot = masterData == null ? null : xml(masterData);
            if (masterRoot != null) {
                Element tree = first(masterRoot, "spTree");
                if (tree != null) collectFrom(tree, out, sizes, colours, bullets, deck);
            }
        }
        return out;
    }

    /** Adds every placeholder box of one layout or master part, with the sizes its master's styles give. */
    private static void collectFrom(Element tree, Map<String, Placeholder> out, Map<String, float[]> styleSizes,
            Map<String, String> styleColours, Deck deck) {
        collectFrom(tree, out, styleSizes, styleColours, new HashMap<>(), deck);
    }

    private static void collectFrom(Element tree, Map<String, Placeholder> out, Map<String, float[]> styleSizes,
            Map<String, String> styleColours, Map<String, String> bullets, Deck deck) {
        for (Element sp : kids(tree)) {
            if (!"sp".equals(sp.getLocalName())) continue;
            Element nv = first(sp, "nvSpPr");
            Element ph = nv == null ? null : first(nv, "ph");
            if (ph == null) continue;
            Element spPr = first(sp, "spPr");
            Element xfrm = spPr == null ? null : first(spPr, "xfrm");
            Placeholder found = new Placeholder();
            if (xfrm != null) {
                Element off = first(xfrm, "off");
                Element ext = first(xfrm, "ext");
                if (off != null && ext != null) {
                    found.x = (float) (num(off.getAttribute("x")) / EMU_PER_PT);
                    found.y = (float) (num(off.getAttribute("y")) / EMU_PER_PT);
                    found.w = (float) (num(ext.getAttribute("cx")) / EMU_PER_PT);
                    found.h = (float) (num(ext.getAttribute("cy")) / EMU_PER_PT);
                }
            }
            String type = ph.getAttribute("type");
            String style = styleKey(type);
            if (styleSizes.containsKey(style)) found.sizePt = styleSizes.get(style)[0];
            if (styleColours.containsKey(style)) found.colour = styleColours.get(style);
            if (styleSizes.containsKey("body")) found.bodySizePt = styleSizes.get("body")[0];
            if (styleColours.containsKey("body")) found.bodyColour = styleColours.get("body");
            if (bullets.containsKey("body")) found.bodyBullet = bullets.get("body");
            Element lst = first(sp, "lstStyle");
            if (lst != null) ownStyle(lst, found, deck);
            String idx = ph.getAttribute("idx");
            if (idx == null || idx.isEmpty()) idx = "0";
            merge(out, "idx:" + idx, found);
            if (type != null && !type.isEmpty()) merge(out, "type:" + type, found);
        }
    }

    /** Keeps what a nearer part already gave, and fills in what it left out. */
    private static void merge(Map<String, Placeholder> out, String key, Placeholder found) {
        Placeholder existing = out.get(key);
        if (existing == null) {
            out.put(key, found);
            return;
        }
        if (existing.w <= 0 || existing.h <= 0) {
            existing.x = found.x;
            existing.y = found.y;
            existing.w = found.w;
            existing.h = found.h;
        }
        if (existing.sizePt <= 0) existing.sizePt = found.sizePt;
        if (existing.colour == null) existing.colour = found.colour;
        if (existing.bodySizePt <= 0) existing.bodySizePt = found.bodySizePt;
        if (existing.bodyColour == null) existing.bodyColour = found.bodyColour;
        if (existing.bodyBullet == null) existing.bodyBullet = found.bodyBullet;
    }

    /** The style a placeholder kind takes its defaults from: title, body, or the master's other style. */
    private static String styleKey(String type) {
        if (type == null || type.isEmpty() || "title".equals(type) || "ctrTitle".equals(type)) return "title";
        if ("body".equals(type) || "subTitle".equals(type) || "obj".equals(type)) return "body";
        return "other";
    }

    /** The sizes and colours a master's p:txStyles give its placeholders' first level. */
    private static void readTxStyles(Element root, Map<String, float[]> sizes, Map<String, String> colours,
            Deck deck) {
        readTxStyles(root, sizes, colours, new HashMap<>(), deck);
    }

    private static void readTxStyles(Element root, Map<String, float[]> sizes, Map<String, String> colours,
            Map<String, String> bullets, Deck deck) {
        Element styles = root == null ? null : first(root, "txStyles");
        if (styles == null) return;
        for (Element which : kids(styles)) {
            String name = which.getLocalName();
            String key = "titleStyle".equals(name) ? "title" : "bodyStyle".equals(name) ? "body" : "other";
            Element lvl = first(which, "lvl1pPr");
            Element def = lvl == null ? null : first(lvl, "defRPr");
            if (def == null) continue;
            String sz = def.getAttribute("sz");
            if (sz != null && !sz.isEmpty()) {
                try {
                    sizes.put(key, new float[] {Float.parseFloat(sz) / 100f});
                } catch (NumberFormatException ignored) {
                    // A size the file writes badly keeps the default.
                }
            }
            Element fill = first(def, "solidFill");
            // A master's styles name their colour by theme slot, tx1 being the usual one, so the slot has to go through
            // the master's colour map like every other colour: on a dark deck tx1 is white and the text must be white.
            String textColour = colour(fill, deck);
            if (textColour != null) colours.put(key, textColour);
            Element buChar = first(lvl, "buChar");
            if (buChar != null && "body".equals(key)) bullets.put(key, buChar.getAttribute("char"));
        }
    }

    /** A placeholder's own list style: its first level's size and colour, when it names them. */
    private static void ownStyle(Element lst, Placeholder found, Deck deck) {
        Element lvl = first(lst, "lvl1pPr");
        Element def = lvl == null ? null : first(lvl, "defRPr");
        if (def == null) return;
        String sz = def.getAttribute("sz");
        if (sz != null && !sz.isEmpty()) {
            try {
                found.sizePt = Float.parseFloat(sz) / 100f;
            } catch (NumberFormatException ignored) {
                // Keeps what the master gave.
            }
        }
        Element fill = first(def, "solidFill");
        String textColour = colour(fill, deck);
        if (textColour != null) found.colour = textColour;
    }

    /** The placeholder a shape stands for: its own index first, then its kind, then the title. */
    /** A placeholder index, or -1 when the file writes something that is not a number. */
    private static int parseIndex(String value) {
        try {
            return Integer.parseInt(value.trim());
        } catch (RuntimeException e) {
            return -1;
        }
    }

    private static Placeholder placeholderFor(Element ph, Map<String, Placeholder> placeholders) {
        if (ph == null || placeholders == null || placeholders.isEmpty()) return null;
        String idx = ph.getAttribute("idx");
        if (idx != null && !idx.isEmpty()) {
            Placeholder found = placeholders.get("idx:" + idx);
            if (found != null) return found;
        }
        String type = ph.getAttribute("type");
        if (type != null && !type.isEmpty()) {
            Placeholder found = placeholders.get("type:" + type);
            if (found != null) return found;
        }
        // A placeholder that names no kind is a content placeholder, which is a body before it is a title.
        Placeholder body = placeholders.get("type:body");
        if (body != null && body.w > 0) return body;
        Placeholder title = placeholders.get("type:title");
        return title != null && title.w > 0 ? title : null;
    }

    /** The part a relationship of the given kind points at, or null. */
    private static String relatedPart(Map<String, byte[]> parts, String part, String typeEnding) {
        for (String[] rel : relsTyped(parts, part).values()) {
            if (rel[0] != null && rel[0].endsWith(typeEnding) && parts.containsKey(rel[1])) return rel[1];
        }
        return null;
    }

    private static float effectLength(Element e,String attr) {
        return (float)Math.max(0,Math.min(48,num(e.getAttribute(attr))/EMU_PER_PT));
    }
    private static int effectAlpha(Element e) {
        Element alpha=first(e,"alpha");return alpha==null?255:Math.round(pct(alpha.getAttribute("val"))*255);
    }

    private static String property(Element e,String tag,String key) {
        Element node=direct(e,tag); return node==null?null:node.getAttribute(key);
    }

    private static void readText(Element txBody, Box box, Deck deck) {
        Element bodyPr = first(txBody, "bodyPr");
        if (bodyPr != null) {
            String anchor = bodyPr.getAttribute("anchor");
            box.anchor = "ctr".equals(anchor) ? 1 : "b".equals(anchor) ? 2 : 0;
            box.insetL = inset(bodyPr, "lIns", box.insetL);
            box.insetT = inset(bodyPr, "tIns", box.insetT);
            box.insetR = inset(bodyPr, "rIns", box.insetR);
            box.insetB = inset(bodyPr, "bIns", box.insetB);
            box.rtl = "1".equals(bodyPr.getAttribute("rtlCol"));
            String vert = bodyPr.getAttribute("vert");
            box.vertical = "vert".equals(vert) ? 90 : "vert270".equals(vert) ? -90 : 0;
            box.noWrap = "none".equals(bodyPr.getAttribute("wrap"));
            box.autoFit = direct(bodyPr,"spAutoFit") != null;
            Element fit = direct(bodyPr,"normAutofit");
            if (fit != null && fit.hasAttribute("fontScale")) box.fontScale = (float)Math.max(.05,Math.min(1,num(fit.getAttribute("fontScale"))/100000));
        }
        for (Element p : kids(txBody, "p")) {
            Para para = new Para();
            Element pPr = first(p, "pPr");
            if (pPr != null) {
                para.marginLeftPt = point(pPr,"marL");
                para.indentPt = point(pPr,"indent");
                String algn = pPr.getAttribute("algn");
                para.align = "ctr".equals(algn) ? 1 : "r".equals(algn) ? 2 : "just".equals(algn) ? 3
                        : "l".equals(algn) ? 0 : -1;
                String lvl = pPr.getAttribute("lvl");
                if (!lvl.isEmpty()) {
                    try {
                        para.level = Integer.parseInt(lvl);
                    } catch (NumberFormatException ignored) {
                        para.level = 0;
                    }
                }
                Element buChar = first(pPr, "buChar");
                if (buChar != null) {
                    String ch = buChar.getAttribute("char");
                    if (ch != null && !ch.isEmpty()) para.bullet = ch;
                } else if (first(pPr, "buAutoNum") != null) {
                    para.bullet = "•";
                }
                para.rtlExplicit = pPr.hasAttribute("rtl");
                String direction = pPr.getAttribute("rtl");
                para.rtl = "1".equals(direction) || "true".equals(direction);
            }
            for (Element r : kids(p)) {
                String rn = r.getLocalName();
                if ("r".equals(rn) || "fld".equals(rn)) {
                    Element t = first(r, "t");
                    String text = t == null ? "" : t.getTextContent();
                    if (text == null || text.isEmpty()) continue;
                    Run run = new Run();
                    run.text = text;
                    Element rPr = first(r, "rPr");
                    boolean sizeGiven = rPr != null && !rPr.getAttribute("sz").isEmpty();
                    if (rPr != null) readRun(rPr, run, deck);
                    // The slide's own run wins; otherwise the size and colour its layout gives this placeholder.
                    if (!sizeGiven && box.defaultSizePt > 0) run.sizePt = box.defaultSizePt;
                    run.sizePt *= box.fontScale;
                    if (run.colour == null && box.defaultColour != null) run.colour = box.defaultColour;
                    // A placeholder that names no face of its own takes the theme's font through the master's text
                    // styles: the title the major face, everything else the minor one.
                    if (run.font == null && box.phType != null) {
                        boolean title = "title".equals(box.phType) || "ctrTitle".equals(box.phType);
                        run.font = title ? deck.majorFont : deck.minorFont;
                    }
                    // A symbol-font character (Wingdings and its family write their bullets as private-use codes) is
                    // drawn from the named face alone. When this phone has no such face the character came out as an
                    // empty box, so it becomes a plain bullet in the run's own colour and size instead.
                    String safe = symbolSafe(run.font, run.text);
                    if (safe != run.text) {
                        run.text = safe;
                        run.font = null;
                    }
                    para.runs.add(run);
                } else if ("m".equals(rn)) {
                    // a14:m holds the equation. Its m:oMathPara wraps an m:oMath, and some writers put m:oMath
                    // straight inside, so both are looked for; a file whose markup this engine cannot read keeps its
                    // characters rather than losing the words.
                    Element omath = first(r, "oMath");
                    if (omath == null) {
                        Element holder = first(r, "oMathPara");
                        if (holder != null) omath = first(holder, "oMath");
                    }
                    if (omath == null) continue;
                    com.hyv.excelviewer.math.Omml.Node tree =
                            com.hyv.excelviewer.math.Omml.math(omath);
                    String flat = com.hyv.excelviewer.math.Omml.flat(tree);
                    if (flat.isEmpty()) continue;
                    Run run = new Run();
                    run.text = flat;
                    run.math = tree;
                    if (box.defaultSizePt > 0) run.sizePt = box.defaultSizePt * box.fontScale;
                    if (box.defaultColour != null) run.colour = box.defaultColour;
                    if (box.phType != null) {
                        boolean title = "title".equals(box.phType) || "ctrTitle".equals(box.phType);
                        run.font = title ? deck.majorFont : deck.minorFont;
                    }
                    para.runs.add(run);
                } else if ("br".equals(rn)) {
                    Run run = new Run();
                    run.text = "\n";
                    para.runs.add(run);
                }
            }
            if (para.runs.isEmpty()) continue;
            // A word the file splits across runs ("قصص تفاع" + "لية") is one word to the shaper: joining the runs that
            // look the same before layout is what keeps the ع in its medial form instead of a joined-up break.
            if (!noRunMerge) mergeRuns(para.runs);
            if (para.bullet == null && box.defaultBullet != null && para.level == 0) para.bullet = box.defaultBullet;
            box.paras.add(para);
        }
        // The shape's column order is not the paragraph's direction: a box made in an Arabic Office says rtlCol="1"
        // and still holds a Latin title that reads left to right. Each paragraph keeps the direction the file gives it,
        // and the view falls back to the paragraph's own letters when the file gives none.
    }

    private static void readRun(Element rPr, Run run, Deck deck) {
        String sz = rPr.getAttribute("sz");
        if (!sz.isEmpty()) {
            try {
                run.sizePt = Math.max(4, Math.min(400, Float.parseFloat(sz) / 100f));
            } catch (NumberFormatException ignored) {
                run.sizePt = 18;
            }
        }
        run.bold = "1".equals(rPr.getAttribute("b")) || "true".equals(rPr.getAttribute("b"));
        run.italic = "1".equals(rPr.getAttribute("i")) || "true".equals(rPr.getAttribute("i"));
        String u = rPr.getAttribute("u");
        run.underline = u != null && !u.isEmpty() && !"none".equals(u);
        if (run.underline) run.underlineStyle = u;
        run.rtl = "1".equals(rPr.getAttribute("rtl"));
        String strike = rPr.getAttribute("strike");
        if ("sngStrike".equals(strike)) run.strike = 1;
        else if ("dblStrike".equals(strike)) run.strike = 2;
        String cap = rPr.getAttribute("cap");
        if ("all".equals(cap)) run.capsAll = true;
        else if ("small".equals(cap)) run.capsSmall = true;
        String spc = rPr.getAttribute("spc");
        if (spc != null && !spc.isEmpty()) {
            try {
                run.spacingPt = Float.parseFloat(spc) / 100f;
            } catch (NumberFormatException ignored) {
                run.spacingPt = 0;
            }
        }
        String baseline = rPr.getAttribute("baseline");
        if (baseline != null && !baseline.isEmpty()) {
            try {
                int b = Integer.parseInt(baseline);
                run.baseline = b > 0 ? 1 : b < 0 ? -1 : 0;
            } catch (NumberFormatException ignored) {
                run.baseline = 0;
            }
        }
        run.colour = colour(first(rPr, "solidFill"), deck);
        // A run that carries a hyperlink but no colour of its own takes the theme's hyperlink colour and a single
        // underline, which is what the theme's hlink slot and the hlink style mean. The visited colour (folHlink) is for
        // after a visit, and a rendered slide has not been visited.
        if (direct(rPr, "hlinkClick") != null) {
            if (run.colour == null) {
                String link = deck.colours.get("hlink");
                if (link != null && !link.isEmpty()) run.colour = link;
            }
            if (!run.underline) {
                run.underline = true;
                run.underlineStyle = "sng";
            }
        }
        // A run can name a face for latin, for complex script and for East Asian text at once, and they are different
        // slots in the theme: a run of Arabic that only names the complex script slot must not be given the latin face.
        String latinFace = faceOf(rPr, "latin"), csFace = faceOf(rPr, "cs"), eaFace = faceOf(rPr, "ea");
        String face = null;
        if (complexScript(run.text) && csFace != null) face = csFace;
        else if (latinFace != null) face = latinFace;
        else if (csFace != null) face = csFace;
        else if (eaFace != null) face = eaFace;
        if (face != null) run.font = themeFace(face, deck);
    }

    /**
     * A theme colour with the tint, shade or luminance the file puts on it: a gradient between two stops of the same
     * accent reads as two different colours only when this is applied.
     */
    private static final android.graphics.Paint glyphPaint = new android.graphics.Paint();

    /**
     * The run's words with any private-use character this phone cannot draw replaced by a bullet. A private-use code
     * means whatever the face it names says it means, and with no such face there is nothing to draw: an empty box in
     * the middle of the line reads as a broken file.
     */
    private static String symbolSafe(String face, String text) {
        if (face == null || text == null || text.isEmpty()) return text;
        boolean pua = false;
        for (int i = 0; i < text.length() && !pua; i++) {
            char c = text.charAt(i);
            pua = c >= 0xE000 && c <= 0xF8FF;
        }
        if (!pua) return text;
        glyphPaint.setTypeface(android.graphics.Typeface.create(face, android.graphics.Typeface.NORMAL));
        StringBuilder out = new StringBuilder(text.length());
        for (int i = 0; i < text.length(); i++) {
            char c = text.charAt(i);
            if (c >= 0xE000 && c <= 0xF8FF && !glyphPaint.hasGlyph(text.substring(i, i + 1))) out.append('\u2022');
            else out.append(c);
        }
        return out.toString();
    }

    /** The typeface a run or a theme font set names in one slot, or null when it names none. */
    private static String faceOf(Element parent, String slot) {
        Element face = parent == null ? null : first(parent, slot);
        if (face == null) return null;
        String name = face.getAttribute("typeface");
        return name == null || name.isEmpty() ? null : name;
    }

    /** Whether the words are written in a script that uses the complex script font slot. */
    private static boolean complexScript(String text) {
        if (text == null) return false;
        for (int i = 0; i < text.length(); i++) {
            char c = text.charAt(i);
            if ((c >= 0x0590 && c <= 0x08FF) || (c >= 0xFB1D && c <= 0xFDFF) || (c >= 0xFE70 && c <= 0xFEFF)) return true;
        }
        return false;
    }

    /** The face a theme font reference stands for: +mj-lt, +mn-cs, +mj-ea and the rest. */
    private static String themeFace(String face, Deck deck) {
        if (!face.startsWith("+")) return face;
        boolean major = face.startsWith("+mj");
        if (face.endsWith("-cs")) return major ? deck.majorCsFont : deck.minorCsFont;
        if (face.endsWith("-ea")) return major ? deck.majorEaFont : deck.minorEaFont;
        return major ? deck.majorFont : deck.minorFont;
    }

    private static String shade(String hex, Element scheme) {
        int[] rgb = new int[3];
        try {
            for (int i = 0; i < 3; i++) rgb[i] = Integer.parseInt(hex.substring(i * 2, i * 2 + 2), 16);
        } catch (RuntimeException e) {
            return hex;
        }
        double[] hsl = toHsl(rgb);
        // The modifiers apply in the order the file writes them, and they live in two spaces: a tint or a shade mixes
        // the bytes, while lumMod, lumOff, satMod and hueMod work on luminance, saturation and hue. Scaling the bytes
        // for lumMod is what made his darker shades drift: accent3 at -25% came out 38 channels off its own value.
        for (Element mod : kids(scheme)) {
            String name = mod.getLocalName();
            if (name == null) continue;
            double v = num(mod.getAttribute("val")) / 100000.0;
            if ("tint".equals(name)) {
                for (int i = 0; i < 3; i++) rgb[i] = (int) Math.round(rgb[i] + (255 - rgb[i]) * (1 - v));
                hsl = toHsl(rgb);
            } else if ("shade".equals(name)) {
                for (int i = 0; i < 3; i++) rgb[i] = (int) Math.round(rgb[i] * v);
                hsl = toHsl(rgb);
            } else if ("lumMod".equals(name)) {
                hsl[2] = hsl[2] * v;
                rgb = fromHsl(hsl);
            } else if ("lumOff".equals(name)) {
                hsl[2] = hsl[2] + v;
                rgb = fromHsl(hsl);
            } else if ("satMod".equals(name)) {
                hsl[1] = hsl[1] * v;
                rgb = fromHsl(hsl);
            } else if ("hueMod".equals(name)) {
                hsl[0] = (hsl[0] * v) % 360;
                rgb = fromHsl(hsl);
            }
        }
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < 3; i++) {
            sb.append(String.format(Locale.ROOT, "%02X", Math.max(0, Math.min(255, rgb[i]))));
        }
        return sb.toString();
    }

    /** A colour as hue in degrees, saturation and luminance from 0 to 1. */
    private static double[] toHsl(int[] rgb) {
        double r = rgb[0] / 255.0, g = rgb[1] / 255.0, b = rgb[2] / 255.0;
        double max = Math.max(r, Math.max(g, b)), min = Math.min(r, Math.min(g, b));
        double l = (max + min) / 2, h = 0, s = 0;
        double d = max - min;
        if (d > 0) {
            s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
            if (max == r) h = ((g - b) / d + (g < b ? 6 : 0)) * 60;
            else if (max == g) h = ((b - r) / d + 2) * 60;
            else h = ((r - g) / d + 4) * 60;
        }
        return new double[] { h, s, l };
    }

    /** The bytes of a colour given as hue in degrees, saturation and luminance from 0 to 1. */
    private static int[] fromHsl(double[] hsl) {
        double h = ((hsl[0] % 360) + 360) % 360 / 360.0;
        double s = Math.max(0, Math.min(1, hsl[1]));
        double l = Math.max(0, Math.min(1, hsl[2]));
        double m2 = l <= 0.5 ? l * (1 + s) : l + s - l * s;
        double m1 = 2 * l - m2;
        double[] out = new double[3];
        for (int i = 0; i < 3; i++) {
            double hue = h + (1 - i) / 3.0;
            double v;
            if (hue < 0) hue += 1;
            if (hue > 1) hue -= 1;
            if (hue * 6 < 1) v = m1 + (m2 - m1) * hue * 6;
            else if (hue * 2 < 1) v = m2;
            else if (hue * 3 < 2) v = m1 + (m2 - m1) * (2.0 / 3 - hue) * 6;
            else v = m1;
            out[i] = Math.round(v * 255);
        }
        return new int[] { (int) out[0], (int) out[1], (int) out[2] };
    }

    /** A crop or offset the file writes in thousandths of a percent. */
    /** A per-mille attribute kept signed, for brightness and contrast, which the file states as -100000 to 100000. */

    /**
     * The vector copy of a picture. A picture can carry two files: the PNG a reader without vector support shows, and
     * the SVG the file prefers, named in an svgBlip extension. Reading the extension is what lets a slide draw the real
     * icon instead of the coarse copy; when there is no extension this is null and the PNG is drawn as before.
     */
    private static byte[] svgCopy(Element blip, java.util.Map<String, String> rels,
                                  java.util.Map<String, byte[]> parts) {
        Element svgBlip = first(blip, "svgBlip");
        if (svgBlip == null) return null;
        String rid = relAttr(svgBlip, "embed");
        if (rid == null) rid = attr(svgBlip, "r:embed");
        String target = rid == null ? null : rels.get(rid);
        return target == null ? null : parts.get(target);
    }

    /**
     * What the file does to a picture's colour, read from its blip: brightness and contrast (a:lum), greyscale
     * (a:grayscl), a black and white threshold (a:biLevel), a two-colour map (a:duotone) and transparency
     * (a:alphaModFix). Read here, drawn by the view, so the three views share one reading of the file.
     */

    /**
     * A picture's shape effects, read from its effect list: an outer shadow (blur, distance, direction and colour), a
     * glow (radius and colour) and a soft edge (radius). Points, so the view scales them with the slide.
     */
    private static void readPictureEffects(Element spPr, Box box) {
        if (spPr == null) return;
        Element list = direct(spPr, "effectLst");
        if (list == null) return;
        Element shdw = direct(list, "outerShdw");
        if (shdw != null) {
            box.shdwBlurPt = emuPt(shdw.getAttribute("blurRad"));
            box.shdwDistPt = emuPt(shdw.getAttribute("dist"));
            box.shdwDirDeg = angle(shdw.getAttribute("dir"));
            int c = firstColour(shdw);
            box.shdwColour = c == 0 ? 0x66000000 : c;
        }
        Element glow = direct(list, "glow");
        if (glow != null) {
            box.glowRadPt = emuPt(glow.getAttribute("rad"));
            int c = firstColour(glow);
            box.glowColour = c == 0 ? 0xFFFFC000 : c;
        }
        Element refl = direct(list, "reflection");
        if (refl != null) {
            box.reflEndPos = permille(refl.getAttribute("endPos"));
            box.reflStartAlpha = permille(refl.getAttribute("stA"));
        }
        Element soft = direct(list, "softEdge");
        if (soft != null) box.softEdgePt = emuPt(soft.getAttribute("rad"));
    }

    /** The first colour a shadow or glow states, as ARGB, keeping its own alpha. */
    private static int firstColour(Element parent) {
        for (Element c : kids(parent)) {
            String name = c.getLocalName();
            if (!"srgbClr".equals(name) && !"schemeClr".equals(name)) continue;
            int v = srgb(c.getAttribute("val"));
            if (v == 0) continue;
            Element alpha = first(c, "alpha");
            if (alpha != null) {
                int a = Math.round(Math.max(0f, Math.min(1f, permille(alpha.getAttribute("val")))) * 255f);
                v = (a << 24) | (v & 0x00FFFFFF);
            }
            return v;
        }
        return 0;
    }

    /** A length in EMU as points. */
    private static float emuPt(String v) {
        if (v == null || v.isEmpty()) return 0f;
        try {
            return Math.abs(Float.parseFloat(v)) / 12700f;
        } catch (NumberFormatException e) {
            return 0f;
        }
    }

    /** A direction in 60000ths of a degree as degrees. */
    private static float angle(String v) {
        if (v == null || v.isEmpty()) return 0f;
        try {
            return Float.parseFloat(v) / 60000f;
        } catch (NumberFormatException e) {
            return 0f;
        }
    }

    private static void readPictureColour(Element blip, Box box) {
        if (blip == null) return;
        Element lum = first(blip, "lum");
        if (lum != null) {
            box.picBright = permille(lum.getAttribute("bright"));
            box.picContrast = permille(lum.getAttribute("contrast"));
        }
        if (first(blip, "grayscl") != null) box.picGrey = true;
        Element bilevel = first(blip, "biLevel");
        if (bilevel != null) box.picBilevel = permille(bilevel.getAttribute("thresh"));
        Element duo = first(blip, "duotone");
        if (duo != null) {
            // The map is two colours in order: the dark end first, the light end second. Reading only the first one, as
            // this did, left the map half-read and the picture drawn in its own colours.
            int n = 0;
            for (Element c : kids(duo)) {
                if (n >= 2) break;
                String name = c.getLocalName();
                int v = 0;
                if ("srgbClr".equals(name)) v = srgb(c.getAttribute("val"));
                else if ("schemeClr".equals(name)) v = 0; // a theme colour: left to the view's palette
                if (v == 0) continue;
                if (n == 0) box.picDuoDark = v; else box.picDuoLight = v;
                n++;
            }
        }
        Element change = first(blip, "clrChange");
        if (change != null) {
            // A colour change that ends in full transparency is the file saying "this colour is the background": the
            // white behind a JPEG face becomes see-through, so what is behind the picture shows around the face.
            Element from = first(change, "clrFrom"), to = first(change, "clrTo");
            Element fromClr = from == null ? null : first(from, "srgbClr");
            Element toClr = to == null ? null : first(to, "srgbClr");
            Element toAlpha = toClr == null ? null : first(toClr, "alpha");
            if (fromClr != null && toClr != null && toAlpha != null
                    && permille(toAlpha.getAttribute("val")) <= 0f) {
                box.clrFrom = srgb(fromClr.getAttribute("val"));
                box.clrToTransparent = box.clrFrom != 0;
            }
        }
        Element alpha = first(blip, "alphaModFix");
        if (alpha != null) box.picAlpha = Math.max(0f, Math.min(1f, permille(alpha.getAttribute("amt"))));
    }

    /** A colour written as RRGGBB, or 0 when the file does not give one. */
    private static int srgb(String v) {
        if (v == null || v.length() < 6) return 0;
        try {
            return 0xFF000000 | Integer.parseInt(v.substring(0, 6), 16);
        } catch (NumberFormatException e) {
            return 0;
        }
    }

    private static float permille(String v) {
        if (v == null || v.isEmpty()) return 0;
        try {
            return Math.max(-1f, Math.min(1f, Float.parseFloat(v) / 100000f));
        } catch (NumberFormatException e) {
            return 0;
        }
    }

    private static float pct(String v) {
        if (v == null || v.isEmpty()) return 0;
        try {
            return Math.max(0, Math.min(90, Float.parseFloat(v) / 100000f));
        } catch (NumberFormatException e) {
            return 0;
        }
    }

    private static float inset(Element bodyPr, String name, float fallback) {
        String v = bodyPr.getAttribute(name);
        if (v == null || v.isEmpty()) return fallback;
        try {
            return (float) (Double.parseDouble(v) / EMU_PER_PT);
        } catch (NumberFormatException e) {
            return fallback;
        }
    }

    /** A colour the file writes as a hex value or names by theme slot. */
    private static String colour(Element fill, Deck deck) {
        if (fill == null) return null;
        Element srgb = first(fill, "srgbClr");
        if (srgb != null) {
            String v = srgb.getAttribute("val");
            return v == null || v.isEmpty() ? null : v.toUpperCase(Locale.ROOT);
        }
        Element scheme = first(fill, "schemeClr");
        if (scheme != null) {
            String slot = scheme.getAttribute("val");
            String hex = slot == null ? null : "phClr".equals(slot) ? deck.phClr : deck.colours.get(slot);
            if (hex == null) return null;
            return shade(hex, scheme);
        }
        Element sys = first(fill, "sysClr");
        if (sys != null) {
            String last = sys.getAttribute("lastClr");
            return last == null || last.isEmpty() ? null : last.toUpperCase(Locale.ROOT);
        }
        return null;
    }

    /** The first child element with this local name, without looking inside the children. */
    private static Element direct(Element parent, String local) {
        for (Element e : kids(parent)) if (local.equals(e.getLocalName())) return e;
        return null;
    }

    /**
     * The colour map of the master that owns a theme: which theme slot each of bg1, tx1, bg2, tx2, accent1..6, hlink and
     * folHlink stands for. A dark deck maps bg1 to dk1, so the same slide markup reads black where a light deck reads white.
     */
    private static Map<String, String> clrMap(Map<String, byte[]> parts, String themePart) {
        List<String> masters = new ArrayList<>();
        for (String name : parts.keySet()) {
            if (name.startsWith("ppt/slideMasters/slideMaster") && name.endsWith(".xml") && !name.contains("_rels")) {
                masters.add(name);
            }
        }
        java.util.Collections.sort(masters);
        Map<String, String> fallback = null;
        for (String master : masters) {
            byte[] data = parts.get(master);
            Element root = data == null ? null : xml(data);
            Element map = root == null ? null : first(root, "clrMap");
            if (map == null) continue;
            boolean mine = false;
            for (String target : rels(parts, master).values()) {
                if (themePart != null && themePart.equals(target)) mine = true;
            }
            Map<String, String> found = new HashMap<>();
            for (int i = 0; i < map.getAttributes().getLength(); i++) {
                Node attribute = map.getAttributes().item(i);
                if (attribute.getLocalName() == null || attribute.getNodeValue() == null) continue;
                found.put(attribute.getLocalName(), attribute.getNodeValue());
            }
            if (mine) return found;
            if (fallback == null) fallback = found;
        }
        if (fallback != null) return fallback;
        // No master states a map: the roles keep the meaning the format gives them, bg1 to the light slot and tx1 to
        // the dark one, so a slide written against the plain scheme still resolves.
        Map<String, String> standard = new HashMap<>();
        standard.put("bg1", "lt1");
        standard.put("tx1", "dk1");
        standard.put("bg2", "lt2");
        standard.put("tx2", "dk2");
        return standard;
    }

    private static Map<String, String> rels(Map<String, byte[]> parts, String part) {
        Map<String, String> out = new HashMap<>();
        int slash = part.lastIndexOf('/');
        String base = part.substring(0, slash + 1);
        String name = part.substring(slash + 1);
        byte[] data = parts.get(base + "_rels/" + name + ".rels");
        if (data == null) return out;
        Element root = xml(data);
        if (root == null) return out;
        for (Element r : kids(root, "Relationship")) {
            String id = r.getAttribute("Id");
            String target = r.getAttribute("Target");
            if (id == null || target == null || target.isEmpty()) continue;
            if (target.startsWith("http")) continue;
            if (target.startsWith("/")) target = target.substring(1);
            else if (!target.startsWith(base)) target = base + target;
            out.put(id, normalize(target));
        }
        return out;
    }

    /** A part path with its ".." steps resolved, so a relationship written that way still finds its part. */
    private static String normalize(String path) {
        List<String> out = new ArrayList<>();
        for (String piece : path.split("/")) {
            if (piece.isEmpty() || ".".equals(piece)) continue;
            if ("..".equals(piece)) {
                if (!out.isEmpty()) out.remove(out.size() - 1);
                continue;
            }
            out.add(piece);
        }
        return String.join("/", out);
    }

    private static Map<String, byte[]> unzip(byte[] bytes) {
        return unzip(bytes, new boolean[1]);
    }

    /**
     * Every part of the package. broken[0] is set when the archive itself is damaged, which is what a file cut short by
     * a download looks like: the parts before the cut are there, the rest are gone.
     */
    private static final int MAX_PART_BYTES = 100 * 1024 * 1024;
    private static final long MAX_TOTAL_BYTES = 150L * 1024 * 1024;
    private static final int MAX_PARTS = 5000;

    private static Map<String, byte[]> unzip(byte[] bytes, boolean[] broken) {
        Map<String, byte[]> out = new HashMap<>();
        // A file cut short still yields the parts that made it, so the archive is checked for its own end record: a
        // download that stopped halfway looks exactly like this, and reading it as a short deck would be a lie.
        if (!looksComplete(bytes)) broken[0] = true;
        try (ZipInputStream in = new ZipInputStream(new ByteArrayInputStream(bytes))) {
            ZipEntry entry;
            byte[] buf = new byte[16384];
            long total = 0;
            int parts = 0;
            while ((entry = in.getNextEntry()) != null) {
                if (entry.isDirectory()) continue;
                // A small file can unpack to gigabytes: the parts, each part and the whole are capped.
                if (++parts > MAX_PARTS) throw new IOException("too many parts");
                ByteArrayOutputStream bo = new ByteArrayOutputStream();
                int r;
                while ((r = in.read(buf)) > 0) {
                    if (bo.size() + r > MAX_PART_BYTES || total + bo.size() + r > MAX_TOTAL_BYTES) {
                        throw new IOException("part too big");
                    }
                    bo.write(buf, 0, r);
                }
                total += bo.size();
                out.put(entry.getName(), bo.toByteArray());
            }
        } catch (IOException e) {
            broken[0] = true;
            return out;
        }
        return out;
    }

    /** True when the bytes carry the archive's end-of-central-directory record, which a cut file does not. */
    private static boolean looksComplete(byte[] bytes) {
        int last = bytes.length - 22;
        int from = Math.max(0, bytes.length - 65557);
        for (int i = last; i >= from; i--) {
            if ((bytes[i] & 0xFF) == 0x50 && (bytes[i + 1] & 0xFF) == 0x4B
                    && (bytes[i + 2] & 0xFF) == 0x05 && (bytes[i + 3] & 0xFF) == 0x06) return true;
        }
        return false;
    }

    /**
     * Parses a part after asking the parser for a feature it may not know, for the harness: a rejected feature has to
     * leave a working parse behind, which is the failure that made every deck unreadable on a phone.
     */
    public static Element parseWithFeature(byte[] data, String feature) {
        try {
            DocumentBuilderFactory f = DocumentBuilderFactory.newInstance();
            f.setNamespaceAware(true);
            try {
                f.setFeature(feature, true);
            } catch (Throwable ignored) {
                // Exactly the case that has to survive: the parser does not know this feature.
            }
            return f.newDocumentBuilder().parse(new ByteArrayInputStream(data)).getDocumentElement();
        } catch (Throwable e) {
            return null;
        }
    }

    private static Element xml(byte[] data) {
        if (data == null) return null;
        try {
            String text = new String(data, java.nio.charset.StandardCharsets.UTF_8);
            if (com.hyv.excelviewer.FileGuard.declaresDtd(text)
                    || com.hyv.excelviewer.FileGuard.declaresDtd(new String(data,java.nio.charset.StandardCharsets.UTF_16LE))
                    || com.hyv.excelviewer.FileGuard.declaresDtd(new String(data,java.nio.charset.StandardCharsets.UTF_16BE))) return null;
            DocumentBuilderFactory f = DocumentBuilderFactory.newInstance();
            f.setNamespaceAware(true);
            f.setExpandEntityReferences(false);
            // Only features every JAXP implementation is required to know are asked for, and each one is optional: a
            // parser that refuses a hardening switch must still parse. Android's own parser rejected a Xerces-only URI
            // here, which turned every deck into "presentation-xml: unreadable" on a phone while the harness was fine.
            try {
                f.setFeature(javax.xml.XMLConstants.FEATURE_SECURE_PROCESSING, true);
            } catch (Exception ignored) {
                // Not supported here: the DTD check above already refuses the risky files.
            }
            DocumentBuilder b = f.newDocumentBuilder();
            b.setErrorHandler(new org.xml.sax.helpers.DefaultHandler());
            Document d = b.parse(new ByteArrayInputStream(data));
            return d.getDocumentElement();
        } catch (Throwable e) {
            return null;
        }
    }

    private static List<Element> kids(Element parent) {
        List<Element> out = new ArrayList<>();
        if (parent == null) return out;
        NodeList list = parent.getChildNodes();
        for (int i = 0; i < list.getLength(); i++) {
            Node n = list.item(i);
            if (n instanceof Element) out.add((Element) n);
        }
        return out;
    }

    private static List<Element> kids(Element parent, String local) {
        List<Element> out = new ArrayList<>();
        for (Element e : kids(parent)) if (local.equals(e.getLocalName())) out.add(e);
        return out;
    }

    private static Element first(Element parent, String local) {
        if (parent == null) return null;
        NodeList all = parent.getElementsByTagNameNS("*", local);
        for (int i = 0; i < all.getLength(); i++) {
            Node n = all.item(i);
            if (n instanceof Element) return (Element) n;
        }
        return null;
    }

    /** The relationships namespace: an r:id may be written with any prefix, so it is found by namespace. */
    private static final String REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /** An attribute of a relationship, found by its namespace and local name however the file spells the prefix. */
    private static String relAttr(Element e, String local) {
        if (e == null) return null;
        for (int i = 0; i < e.getAttributes().getLength(); i++) {
            Node a = e.getAttributes().item(i);
            if (local.equals(a.getLocalName()) && REL_NS.equals(a.getNamespaceURI())) return a.getNodeValue();
        }
        String prefixed = e.getAttribute("r:" + local);
        return prefixed == null || prefixed.isEmpty() ? null : prefixed;
    }

    private static String attr(Element e, String name) {
        if (e == null) return null;
        String v = e.getAttribute(name);
        if (v != null && !v.isEmpty()) return v;
        for (int i = 0; i < e.getAttributes().getLength(); i++) {
            Node a = e.getAttributes().item(i);
            if (name.equals(a.getLocalName())) return a.getNodeValue();
        }
        return null;
    }

    private static double num(String v) {
        if (v == null || v.isEmpty()) return 0;
        try {
            return Double.parseDouble(v.trim());
        } catch (NumberFormatException e) {
            return 0;
        }
    }

    private PptxReader() {
    }
}
