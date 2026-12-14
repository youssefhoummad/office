package com.hyv.excelviewer.docx;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.EOFException;
import java.io.IOException;
import java.util.ArrayDeque;
import java.util.ArrayList;
import java.util.Collections;
import java.util.Deque;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.zip.ZipEntry;
import java.util.zip.ZipException;
import java.util.zip.ZipInputStream;
import java.util.zip.ZipOutputStream;
import javax.xml.transform.OutputKeys;
import javax.xml.transform.Transformer;
import javax.xml.transform.TransformerFactory;
import javax.xml.transform.dom.DOMSource;
import javax.xml.transform.stream.StreamResult;
import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.Node;

/**
 * A working copy of a docx file that can be edited in memory. The original bytes are never written: toBytes gives
 * a new docx file where only word/document.xml differs. Every other zip part is written with the same content.
 *
 * Blocks are numbered the way DocxReader numbers them: each body paragraph (also inside content controls) and each
 * table with at least one row is one block.
 */
public final class DocxEdit {
    static final String W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static final String XML_NS = "http://www.w3.org/XML/1998/namespace";
    private static final String SETTINGS_PART = "word/settings.xml";
    private static final String SIGNATURE_PREFIX = "_xmlsignatures/";
    public static final int UNDO_LIMIT = 100;

    public static final String MSG_PROTECTED = "هذا الملف محمي من التعديل، لا يمكن تعديله هنا.";
    public static final String MSG_READ_ONLY = "هذا الملف مفتوح للقراءة فقط، لا يمكن تعديله هنا.";
    public static final String MSG_SIGNED = "هذا الملف عليه توقيع رقمي، والتعديل يُلغيه، لذلك لا يُعدَّل هنا.";
    public static final String MSG_NO_EDIT_HERE = "لا يمكن تعديل هذا العنصر هنا.";
    public static final String MSG_PICTURE = "هذه الفقرة أو الخلية فيها صورة أو شكل، لا يمكن تعديل نصها هنا.";
    public static final String MSG_SPECIAL = "هذه الفقرة أو الخلية فيها رابط أو حقل أو تعديل متتبع، لا يمكن تعديل نصها هنا.";
    public static final String MSG_SECTION = "هذه الفقرة تنهي قسما في المستند، لا يمكن حذفها هنا.";
    public static final String MSG_MERGED = "هذا الصف فيه خلايا مدمجة عموديا، لا يمكن تغيير صفوف هذا الجدول هنا.";
    public static final String MSG_LAST_ROW = "لا يمكن حذف آخر صف في الجدول.";

    /** Elements that a plain text edit would lose: a paragraph or cell that holds one of these is not edited. */
    private static final Set<String> SPECIAL = new HashSet<>(java.util.Arrays.asList(
            "ins", "del", "moveFrom", "moveTo", "fldChar", "fldSimple", "hyperlink", "sdt", "tbl",
            "footnoteReference", "endnoteReference"));

    /** A refused change, with a plain Arabic reason that can be shown as it is. */
    public static final class EditException extends IOException {
        public EditException(String message) {
            super(message);
        }
    }

    private final List<String> names;
    private final Map<String, byte[]> parts;
    /** The note id labels, rebuilt when the relationships or the notes parts change (by byte identity). */
    private byte[] relsSrc;
    private String footName;
    private String endName;
    private byte[] footSrc;
    private byte[] endSrc;
    private Map<String, String> footLabels = Collections.emptyMap();
    private Map<String, String> endLabels = Collections.emptyMap();
    private String commentName;
    private byte[] commentSrc;
    private Map<String, String> commentLabels = Collections.emptyMap();
    private final Document doc;
    private final Element body;
    private final String prefix;
    private final List<Element> blocks = new ArrayList<>();
    private final Deque<Runnable> undoSteps = new ArrayDeque<>();
    /** The document as it was before each undo, so redo can put it back. Cleared by any new edit. */
    private final Deque<byte[]> redoBodies = new ArrayDeque<>();
    private long pushes;

    private DocxEdit(List<String> names, Map<String, byte[]> parts, Document doc, Element body) {
        this.names = names;
        this.parts = parts;
        this.doc = doc;
        this.body = body;
        this.prefix = body.getPrefix() != null ? body.getPrefix() : "w";
    }

    /**
     * Opens a working copy. Throws an IOException whose message is a plain Arabic sentence when the file cannot be
     * edited: unreadable, too big, protected, read-only or signed.
     */
    public static DocxEdit open(byte[] data) throws IOException {
        DocxReader.Content content = DocxReader.read(data);
        if (content.truncated) throw new IOException(DocxReader.MSG_TOO_BIG);
        List<String> names = new ArrayList<>();
        Map<String, byte[]> parts = readParts(data, names);
        for (String name : names) {
            if (name.startsWith(SIGNATURE_PREFIX)) throw new IOException(MSG_SIGNED);
        }
        byte[] settings = parts.get(SETTINGS_PART);
        if (settings != null) {
            String lock = lockIn(DocxReader.parseXml(settings).getDocumentElement());
            if (lock != null) throw new IOException(lock);
        }
        Document doc = DocxReader.parseXml(parts.get(DocxReader.DOCUMENT_PART));
        Element body = childNamedIn(doc.getDocumentElement(), "body");
        if (body == null) throw new IOException(DocxReader.MSG_BROKEN);
        DocxEdit edit = new DocxEdit(names, parts, doc, body);
        edit.rebuildBlocks();
        if (edit.blocks.size() != content.blocks.size()) throw new IOException(DocxReader.MSG_BROKEN);
        for (int i = 0; i < content.blocks.size(); i++) {
            if (content.blocks.get(i).isTable() != edit.isTable(i)) throw new IOException(DocxReader.MSG_BROKEN);
        }
        return edit;
    }

    private static Map<String, byte[]> readParts(byte[] data, List<String> names) throws IOException {
        Map<String, byte[]> parts = new LinkedHashMap<>();
        long total = 0;
        int count = 0;
        try (ZipInputStream zin = new ZipInputStream(new ByteArrayInputStream(data))) {
            ZipEntry e;
            while ((e = zin.getNextEntry()) != null) {
                if (++count > DocxReader.MAX_PARTS) throw new IOException(DocxReader.MSG_TOO_BIG);
                if (e.isDirectory()) continue;
                ByteArrayOutputStream bo = new ByteArrayOutputStream();
                byte[] buf = new byte[8192];
                int n;
                while ((n = zin.read(buf)) > 0) {
                    if (bo.size() + n > DocxReader.MAX_PART_BYTES
                            || total + bo.size() + n > DocxReader.MAX_TOTAL_BYTES) {
                        throw new IOException(DocxReader.MSG_TOO_BIG);
                    }
                    bo.write(buf, 0, n);
                }
                total += bo.size();
                String name = e.getName();
                if (parts.containsKey(name)) throw new IOException(DocxReader.MSG_BROKEN);
                names.add(name);
                parts.put(name, bo.toByteArray());
            }
        } catch (ZipException | EOFException ex) {
            throw new IOException(DocxReader.MSG_NOT_WORD, ex);
        }
        return parts;
    }

    /** The plain sentence for a protected or read-only document, or null when the settings allow editing. */
    private static String lockIn(Element e) {
        String n = e.getLocalName();
        if ("writeProtection".equals(n)) return MSG_READ_ONLY;
        if ("documentProtection".equals(n)) {
            String enforced = e.getAttributeNS(W_NS, "enforcement");
            if ("1".equals(enforced) || "true".equals(enforced) || "on".equals(enforced)) return MSG_PROTECTED;
        }
        for (Element c : DocxTree.children(e)) {
            String r = lockIn(c);
            if (r != null) return r;
        }
        return null;
    }

    // ---- Blocks ------------------------------------------------------------------------------------------

    private void rebuildBlocks() {
        blocks.clear();
        collectBlocks(body, blocks);
    }

    private static void collectBlocks(Element container, List<Element> out) {
        for (Element c : DocxTree.children(container)) {
            String n = c.getLocalName();
            if ("p".equals(n)) {
                out.add(c);
            } else if ("tbl".equals(n)) {
                if (!childrenNamed(c, "tr").isEmpty()) out.add(c);
            } else if ("sdt".equals(n)) {
                Element content = childNamedIn(c, "sdtContent");
                if (content != null) collectBlocks(content, out);
            }
        }
    }

    public int blockCount() {
        return blocks.size();
    }

    public boolean isTable(int i) {
        return i >= 0 && i < blocks.size() && "tbl".equals(blocks.get(i).getLocalName());
    }

    public String paragraphText(int i) throws EditException {
        noteLabels();
        return textOf(paragraph(i), footLabels, endLabels, commentLabels);
    }

    /** The cell texts of a table block, row by row. Paragraphs inside a cell are joined with a line break. */
    public List<List<String>> tableRows(int i) throws EditException {
        Element tbl = table(i);
        noteLabels();
        List<List<String>> rows = new ArrayList<>();
        for (Element tr : childrenNamed(tbl, "tr")) {
            List<String> cells = new ArrayList<>();
            for (Element tc : childrenNamed(tr, "tc")) {
                List<String> parts = new ArrayList<>();
                cellParts(tc, parts, footLabels, endLabels, commentLabels);
                StringBuilder joined = new StringBuilder();
                for (int k = 0; k < parts.size(); k++) {
                    if (k > 0) joined.append('\n');
                    joined.append(parts.get(k));
                }
                cells.add(joined.toString());
            }
            rows.add(cells);
        }
        return rows;
    }

    private static void cellParts(Element container, List<String> out, Map<String, String> footLabels,
            Map<String, String> endLabels, Map<String, String> commentLabels) {
        for (Element c : DocxTree.children(container)) {
            String n = c.getLocalName();
            if ("p".equals(n)) {
                out.add(textOf(c, footLabels, endLabels, commentLabels));
            } else if ("tbl".equals(n)) {
                for (Element tr : childrenNamed(c, "tr")) {
                    for (Element tc : childrenNamed(tr, "tc")) cellParts(tc, out, footLabels, endLabels, commentLabels);
                }
            } else if ("sdt".equals(n)) {
                Element content = childNamedIn(c, "sdtContent");
                if (content != null) cellParts(content, out, footLabels, endLabels, commentLabels);
            }
        }
    }

    /** The label each footnote or endnote id shows, from the notes parts as they are now. */
    private void noteLabels() {
        byte[] relsNow = parts.get(REL_PART);
        if (relsNow != relsSrc) {
            relsSrc = relsNow;
            try {
                footName = relatedPart(null, FOOTNOTES_REL);
                endName = relatedPart(null, ENDNOTES_REL);
                commentName = relatedPart(null, COMMENTS_REL);
            } catch (IOException ex) {
                // Damaged relationships only lose the note numbers.
                footName = null;
                endName = null;
                commentName = null;
            }
            footSrc = null;
            endSrc = null;
        }
        byte[] fn = footName == null ? null : parts.get(footName);
        if (fn != footSrc) {
            footSrc = fn;
            footLabels = fn == null ? Collections.<String, String>emptyMap() : DocxReader.notesPart(fn).labels;
        }
        byte[] en = endName == null ? null : parts.get(endName);
        if (en != endSrc) {
            endSrc = en;
            endLabels = en == null ? Collections.<String, String>emptyMap() : DocxReader.notesPart(en).labels;
        }
        byte[] cm = commentName == null ? null : parts.get(commentName);
        if (cm != commentSrc) {
            commentSrc = cm;
            commentLabels = cm == null ? Collections.<String, String>emptyMap() : commentLabelsOf(cm);
        }
    }

    /** The label each comment id shows; empty when the comments part cannot be read. */
    private static Map<String, String> commentLabelsOf(byte[] part) {
        try {
            return DocxReader.Notes.parse(part, "comment").labels;
        } catch (java.io.IOException | RuntimeException ex) {
            return Collections.emptyMap();
        }
    }

    // ---- Edits -------------------------------------------------------------------------------------------

    /**
     * Replaces the text of a paragraph. The paragraph style and the formatting of its first run are kept. Other runs
     * in the paragraph are replaced by this text, so the formatting of later runs is not kept.
     */
    public void setParagraphText(int i, String text) throws EditException {
        Element p = paragraph(i);
        String why = blockedIn(p);
        if (why != null) throw new EditException(why);
        Element pPr = childNamedIn(p, "pPr");
        Element rPr = firstRunPr(p);
        List<Node> old = takeChildren(p);
        fillParagraph(p, pPr, rPr, sanitize(text));
        push(() -> {
            takeChildren(p);
            putChildren(p, old);
        });
        rebuildBlocks();
    }

    /** Replaces the text of one cell. Line breaks in the text become line breaks inside one paragraph. */
    public void setCellText(int t, int row, int col, String text) throws EditException {
        Element tc = cell(t, row, col);
        String why = blockedIn(tc);
        if (why != null) throw new EditException(why);
        Element firstP = childNamedIn(tc, "p");
        Element pPr = firstP == null ? null : childNamedIn(firstP, "pPr");
        Element rPr = firstP == null ? null : firstRunPr(firstP);
        Element tcPr = childNamedIn(tc, "tcPr");
        List<Node> old = takeChildren(tc);
        if (tcPr != null) tc.appendChild(tcPr.cloneNode(true));
        Element np = element("p");
        fillParagraph(np, pPr, rPr, sanitize(text));
        tc.appendChild(np);
        push(() -> {
            takeChildren(tc);
            putChildren(tc, old);
        });
        rebuildBlocks();
    }

    /** Adds an empty paragraph right after the paragraph at block i. Returns the block number of the new paragraph. */
    public int addParagraphAfter(int i) throws EditException {
        Element p = paragraph(i);
        Element np = element("p");
        fillParagraph(np, childNamedIn(p, "pPr"), null, "");
        Element npPr = childNamedIn(np, "pPr");
        if (npPr != null) removeChildrenNamed(npPr, "sectPr");
        Node parent = p.getParentNode();
        parent.insertBefore(np, p.getNextSibling());
        push(() -> parent.removeChild(np));
        rebuildBlocks();
        return i + 1;
    }

    /** Deletes a plain paragraph: one without a picture, a field, a link or a section break. */
    public void deleteParagraph(int i) throws EditException {
        Element p = paragraph(i);
        if (childNamedIn(p, "pPr") != null && childNamedIn(childNamedIn(p, "pPr"), "sectPr") != null) {
            throw new EditException(MSG_SECTION);
        }
        String why = blockedIn(p);
        if (why != null) throw new EditException(why);
        Node parent = p.getParentNode();
        Node next = p.getNextSibling();
        parent.removeChild(p);
        push(() -> parent.insertBefore(p, next));
        rebuildBlocks();
    }

    /** Adds an empty row right after row r of the table at block t. Returns the index of the new row. */
    public int addRowAfter(int t, int r) throws EditException {
        Element tbl = table(t);
        Element tr = row(tbl, r);
        if (containsNamed(tr, "vMerge")) throw new EditException(MSG_MERGED);
        Element nr = (Element) tr.cloneNode(true);
        for (Element tc : childrenNamed(nr, "tc")) resetCell(tc);
        Node parent = tr.getParentNode();
        parent.insertBefore(nr, tr.getNextSibling());
        push(() -> parent.removeChild(nr));
        rebuildBlocks();
        return r + 1;
    }

    /** Deletes row r of the table at block t. A table keeps at least one row. */
    public void deleteRow(int t, int r) throws EditException {
        Element tbl = table(t);
        List<Element> rows = childrenNamed(tbl, "tr");
        if (rows.size() <= 1) throw new EditException(MSG_LAST_ROW);
        Element tr = row(tbl, r);
        if (containsNamed(tr, "vMerge")) throw new EditException(MSG_MERGED);
        Node parent = tr.getParentNode();
        Node next = tr.getNextSibling();
        parent.removeChild(tr);
        push(() -> parent.insertBefore(tr, next));
        rebuildBlocks();
    }

    /** The formatting the Home tab applies to a paragraph or a cell: bold, italic, underline or one alignment. */
    public enum Format { BOLD, ITALIC, UNDERLINE, ALIGN_LEFT, ALIGN_CENTER, ALIGN_RIGHT, ALIGN_JUSTIFY, DIR_LTR, DIR_RTL }

    /** A run mark a Home-tab pick sets: strike-through (switched on or off), text colour, highlight or font name. */
    public enum Mark { STRIKE, COLOUR, HIGHLIGHT, FONT, VERT }

    public static final int MAX_TABLE_ROWS = 50;
    public static final int MAX_TABLE_COLS = 10;
    public static final String MSG_TABLE_SIZE = "عدد صفوف الجدول أو أعمدته أكبر من المسموح به.";
    /** The width of a new table in twips (a twentieth of a point), shared between its columns. */
    private static final int TABLE_WIDTH = 9000;

    /**
     * Inserts an empty table of rows by cols right after block i, with a paragraph after it so the file stays valid.
     * Returns the block number of the table.
     */
    public int addTableAfter(int i, int rows, int cols) throws EditException {
        if (rows < 1 || cols < 1 || rows > MAX_TABLE_ROWS || cols > MAX_TABLE_COLS) throw new EditException(MSG_TABLE_SIZE);
        Element anchor = block(i);
        Element tbl = element("tbl");
        Element tblPr = element("tblPr");
        Element tblW = element("tblW");
        tblW.setAttributeNS(W_NS, prefix + ":w", "0");
        tblW.setAttributeNS(W_NS, prefix + ":type", "auto");
        tblPr.appendChild(tblW);
        Element borders = element("tblBorders");
        for (String side : new String[]{"top", "left", "bottom", "right", "insideH", "insideV"}) {
            Element b = element(side);
            b.setAttributeNS(W_NS, prefix + ":val", "single");
            b.setAttributeNS(W_NS, prefix + ":sz", "4");
            b.setAttributeNS(W_NS, prefix + ":space", "0");
            b.setAttributeNS(W_NS, prefix + ":color", "auto");
            borders.appendChild(b);
        }
        tblPr.appendChild(borders);
        tbl.appendChild(tblPr);
        int colWidth = TABLE_WIDTH / cols;
        Element grid = element("tblGrid");
        for (int c = 0; c < cols; c++) {
            Element gc = element("gridCol");
            gc.setAttributeNS(W_NS, prefix + ":w", String.valueOf(colWidth));
            grid.appendChild(gc);
        }
        tbl.appendChild(grid);
        for (int r = 0; r < rows; r++) {
            Element tr = element("tr");
            for (int c = 0; c < cols; c++) {
                Element tc = element("tc");
                Element tcPr = element("tcPr");
                Element tcW = element("tcW");
                tcW.setAttributeNS(W_NS, prefix + ":w", String.valueOf(colWidth));
                tcW.setAttributeNS(W_NS, prefix + ":type", "dxa");
                tcPr.appendChild(tcW);
                tc.appendChild(tcPr);
                tc.appendChild(element("p"));
                tr.appendChild(tc);
            }
            tbl.appendChild(tr);
        }
        Element after = element("p");
        Node parent = anchor.getParentNode();
        parent.insertBefore(tbl, anchor.getNextSibling());
        parent.insertBefore(after, tbl.getNextSibling());
        push(() -> {
            parent.removeChild(after);
            parent.removeChild(tbl);
        });
        rebuildBlocks();
        return i + 1;
    }

    /** Inserts a page break in its own paragraph right after block i. Returns the block number of that paragraph. */
    public int addPageBreakAfter(int i) throws EditException {
        Element anchor = block(i);
        Element brk = breakParagraph();
        Node parent = anchor.getParentNode();
        parent.insertBefore(brk, anchor.getNextSibling());
        push(() -> parent.removeChild(brk));
        rebuildBlocks();
        return i + 1;
    }

    /**
     * Inserts a blank page right after block i: a page break, an empty paragraph (the blank page), then a page break,
     * so the text that follows starts on the page after it. Returns the block number of the empty paragraph.
     */
    public int addBlankPageAfter(int i) throws EditException {
        Element anchor = block(i);
        Element first = breakParagraph();
        Element blank = element("p");
        Element second = breakParagraph();
        Node parent = anchor.getParentNode();
        parent.insertBefore(first, anchor.getNextSibling());
        parent.insertBefore(blank, first.getNextSibling());
        parent.insertBefore(second, blank.getNextSibling());
        push(() -> {
            parent.removeChild(second);
            parent.removeChild(blank);
            parent.removeChild(first);
        });
        rebuildBlocks();
        return i + 2;
    }

    /** A paragraph that holds one page break. */
    private Element breakParagraph() {
        Element p = element("p");
        Element run = element("r");
        Element br = element("br");
        br.setAttributeNS(W_NS, prefix + ":type", "page");
        run.appendChild(br);
        p.appendChild(run);
        return p;
    }

    // ---- Notes, boxes, shapes, sections and page parts ----------------------------------------------------

    private static final String HEADER_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header";
    private static final String FOOTER_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer";
    private static final String FOOTNOTES_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes";
    private static final String ENDNOTES_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes";
    private static final String COMMENTS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
    private static final String HEADER_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
    private static final String FOOTER_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml";
    private static final String FOOTNOTES_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml";
    private static final String ENDNOTES_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml";
    private static final String VML_NS = "urn:schemas-microsoft-com:vml";
    private static final String MSG_PAGE_PART = "تعذر تغيير الرأس أو التذييل في هذا الملف.";
    private static final String MSG_NOTE = "تعذر إضافة الحاشية في هذا الموضع.";
    private static final String MSG_SECTION_HERE = "تعذر إضافة فاصل القسم في هذا الموضع.";

    /** The order of the children of a section's properties; a child is put in front of the first one that comes after it. */
    private static final List<String> SECT_ORDER = java.util.Arrays.asList("headerReference", "footerReference",
            "footnotePr", "endnotePr", "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols",
            "formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings",
            "sectPrChange");

    private static int sectRank(String local) {
        if ("footerReference".equals(local)) return 0;
        int r = SECT_ORDER.indexOf(local);
        return r < 0 ? SECT_ORDER.size() : r;
    }

    private static void insertSectChild(Element sect, Element child) {
        int rank = sectRank(child.getLocalName());
        for (Element c : DocxTree.children(sect)) {
            if (sectRank(c.getLocalName()) > rank) {
                sect.insertBefore(child, c);
                return;
            }
        }
        sect.appendChild(child);
    }

    /** An element in the Word namespace, with the given prefix, in the given document. */
    private static Element el(Document d, String pfx, String local) {
        return d.createElementNS(W_NS, pfx + ":" + local);
    }

    /** Text as runs in paragraph p; a line break in the text becomes a line break in the paragraph. */
    private static void appendTextRuns(Document d, String pfx, Element p, String text) {
        if (text == null || text.isEmpty()) return;
        String[] lines = sanitize(text).split("\n", -1);
        for (int k = 0; k < lines.length; k++) {
            if (k > 0) {
                Element br = el(d, pfx, "r");
                br.appendChild(el(d, pfx, "br"));
                p.appendChild(br);
            }
            if (lines[k].isEmpty()) continue;
            Element r = el(d, pfx, "r");
            Element t = el(d, pfx, "t");
            t.setAttributeNS(XML_NS, "xml:space", "preserve");
            t.setTextContent(lines[k]);
            r.appendChild(t);
            p.appendChild(r);
        }
    }

    /** A run property that makes the run a small raised mark, as a note reference is. */
    private static Element superscriptRPr(Document d, String pfx) {
        Element rPr = el(d, pfx, "rPr");
        Element va = el(d, pfx, "vertAlign");
        va.setAttributeNS(W_NS, pfx + ":val", "superscript");
        rPr.appendChild(va);
        return rPr;
    }

    /** Every section properties element in the document: the one of the body and one in each paragraph that ends a section. */
    private List<Element> sectionElements() {
        List<Element> out = new ArrayList<>();
        org.w3c.dom.NodeList list = body.getElementsByTagNameNS(W_NS, "sectPr");
        for (int k = 0; k < list.getLength(); k++) out.add((Element) list.item(k));
        return out;
    }

    /**
     * Everything a page-level change can touch: the names, the parts, and the children of every section's properties.
     * The returned step puts them all back. Section elements keep their place, so older steps still find them.
     */
    private Runnable snapshot() {
        List<String> oldNames = new ArrayList<>(names);
        Map<String, byte[]> oldParts = new LinkedHashMap<>(parts);
        List<Element> sections = sectionElements();
        List<List<Node>> saved = new ArrayList<>();
        for (Element s : sections) {
            List<Node> kids = new ArrayList<>();
            for (Node c = s.getFirstChild(); c != null; c = c.getNextSibling()) kids.add(c.cloneNode(true));
            saved.add(kids);
        }
        return () -> {
            names.clear();
            names.addAll(oldNames);
            parts.clear();
            parts.putAll(oldParts);
            for (int k = 0; k < sections.size(); k++) {
                Element s = sections.get(k);
                while (s.getFirstChild() != null) s.removeChild(s.getFirstChild());
                for (Node c : saved.get(k)) s.appendChild(c);
            }
        };
    }

    /** The relationships part, or a new empty one when the document has none. */
    private Document relsDoc() throws IOException {
        byte[] b = parts.get(REL_PART);
        if (b != null) return DocxReader.parseXml(b);
        return DocxReader.parseXml(bytesOf(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"" + REL_NS + "\"/>"));
    }

    private static String addRelationship(Document rels, String type, String target) {
        String id = freeRelId(rels.getDocumentElement());
        Element rel = rels.createElementNS(REL_NS, "Relationship");
        rel.setAttribute("Id", id);
        rel.setAttribute("Type", type);
        rel.setAttribute("Target", target);
        rels.getDocumentElement().appendChild(rel);
        return id;
    }

    /** Adds the content type of a new part, so Word knows what kind of part it is. */
    private void addOverride(String partName, String ctype) throws IOException {
        byte[] b = parts.get(TYPES_PART);
        if (b == null) throw new IOException("no content types");
        Document types = DocxReader.parseXml(b);
        Element o = types.createElementNS(TYPES_NS, "Override");
        o.setAttribute("PartName", "/" + partName);
        o.setAttribute("ContentType", ctype);
        types.getDocumentElement().appendChild(o);
        parts.put(TYPES_PART, serializeXml(types));
    }

    /** The part a relationship points to, by its id, or by its type when id is null; null when there is none. */
    private String relatedPart(String id, String type) throws IOException {
        byte[] b = parts.get(REL_PART);
        if (b == null) return null;
        for (Element r : childrenNamed(DocxReader.parseXml(b).getDocumentElement(), "Relationship")) {
            boolean hit = id != null ? id.equals(r.getAttribute("Id")) : type.equals(r.getAttribute("Type"));
            if (hit) {
                String t = r.getAttribute("Target");
                return t.startsWith("/") ? t.substring(1) : "word/" + t;
            }
        }
        return null;
    }

    /**
     * Changes the default header or footer of every section. A section that has none gets its own part first, with its
     * relationship and content type. The edit receives the part's document; a part left without a paragraph gets an empty one.
     * Undoable as one step.
     */
    private void editPageParts(boolean footer, java.util.function.Consumer<Document> edit) throws EditException {
        String refName = footer ? "footerReference" : "headerReference";
        String rootName = footer ? "ftr" : "hdr";
        String stem = footer ? "footer" : "header";
        String relType = footer ? FOOTER_REL : HEADER_REL;
        String ctype = footer ? FOOTER_CT : HEADER_CT;
        Runnable undo = snapshot();
        try {
            Set<String> done = new HashSet<>();
            for (Element s : sectionElements()) {
                Element ref = null;
                for (Element c : DocxTree.children(s)) {
                    if (refName.equals(c.getLocalName()) && "default".equals(c.getAttributeNS(W_NS, "type"))) {
                        ref = c;
                        break;
                    }
                }
                String partName;
                if (ref == null) {
                    int k = 1;
                    while (names.contains("word/" + stem + k + ".xml")) k++;
                    partName = "word/" + stem + k + ".xml";
                    Document rels = relsDoc();
                    String rid = addRelationship(rels, relType, stem + k + ".xml");
                    parts.put(REL_PART, serializeXml(rels));
                    if (!names.contains(REL_PART)) names.add(REL_PART);
                    addOverride(partName, ctype);
                    names.add(partName);
                    parts.put(partName, bytesOf("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:" + rootName
                            + " xmlns:w=\"" + W_NS + "\" xmlns:r=\"" + R_NS + "\"/>"));
                    Document frag = DocxReader.parseXml(bytesOf("<w:" + refName + " xmlns:w=\"" + W_NS + "\" xmlns:r=\"" + R_NS
                            + "\" w:type=\"default\" r:id=\"" + rid + "\"/>"));
                    s.insertBefore(doc.importNode(frag.getDocumentElement(), true), s.getFirstChild());
                } else {
                    partName = relatedPart(ref.getAttributeNS(R_NS, "id"), null);
                    if (partName == null) throw new EditException(MSG_PAGE_PART);
                }
                if (!done.add(partName)) continue;
                byte[] old = parts.get(partName);
                if (old == null) throw new EditException(MSG_PAGE_PART);
                Document pd = DocxReader.parseXml(old);
                edit.accept(pd);
                if (childrenNamed(pd.getDocumentElement(), "p").isEmpty()) {
                    pd.getDocumentElement().appendChild(el(pd, "w", "p"));
                }
                parts.put(partName, serializeXml(pd));
            }
            push(undo);
        } catch (EditException e) {
            undo.run();
            throw e;
        } catch (IOException e) {
            undo.run();
            throw new EditException(MSG_PAGE_PART);
        }
        rebuildBlocks();
    }

    /** Replaces the header text of every section with the given text (lines are kept). Undoable. */
    public void setHeaderText(String text) throws EditException {
        editPageParts(false, d -> replaceWithText(d, text));
    }

    /** Replaces the footer text of every section with the given text (lines are kept). Undoable. */
    public void setFooterText(String text) throws EditException {
        editPageParts(true, d -> replaceWithText(d, text));
    }

    /** Adds a centred page number (a PAGE field) to the footer of every section. Undoable. */
    public void addPageNumber() throws EditException {
        editPageParts(true, d -> {
            d.getDocumentElement().appendChild(pageNumberParagraph(d, "w"));
        });
    }

    private static void replaceWithText(Document d, String text) {
        Element root = d.getDocumentElement();
        while (root.getFirstChild() != null) root.removeChild(root.getFirstChild());
        Element p = el(d, "w", "p");
        appendTextRuns(d, "w", p, text);
        root.appendChild(p);
    }

    private static Element pageNumberParagraph(Document d, String pfx) {
        Element p = el(d, pfx, "p");
        Element pPr = el(d, pfx, "pPr");
        Element jc = el(d, pfx, "jc");
        jc.setAttributeNS(W_NS, pfx + ":val", "center");
        pPr.appendChild(jc);
        p.appendChild(pPr);
        p.appendChild(fieldChar(d, pfx, "begin"));
        Element instr = el(d, pfx, "instrText");
        instr.setAttributeNS(XML_NS, "xml:space", "preserve");
        instr.setTextContent(" PAGE ");
        Element ir = el(d, pfx, "r");
        ir.appendChild(instr);
        p.appendChild(ir);
        p.appendChild(fieldChar(d, pfx, "separate"));
        Element shown = el(d, pfx, "r");
        Element t = el(d, pfx, "t");
        t.setTextContent("1");
        shown.appendChild(t);
        p.appendChild(shown);
        p.appendChild(fieldChar(d, pfx, "end"));
        return p;
    }

    private static Element fieldChar(Document d, String pfx, String type) {
        Element r = el(d, pfx, "r");
        Element f = el(d, pfx, "fldChar");
        f.setAttributeNS(W_NS, pfx + ":fldCharType", type);
        r.appendChild(f);
        return r;
    }

    /**
     * Adds a footnote (or an endnote when endnote is true) at the end of paragraph i: a raised reference mark in the
     * paragraph, and the note text in the notes part, which Word numbers. Undo removes both.
     */
    public void addNoteReference(int i, boolean endnote, String text) throws EditException {
        Element p = paragraph(i);
        String kind = endnote ? "endnote" : "footnote";
        String relType = endnote ? ENDNOTES_REL : FOOTNOTES_REL;
        String ctype = endnote ? ENDNOTES_CT : FOOTNOTES_CT;
        String refName = endnote ? "endnoteReference" : "footnoteReference";
        Runnable undo = snapshot();
        int id = 0;
        try {
            String name = relatedPart(null, relType);
            if (name == null) {
                int k = 1;
                while (names.contains("word/" + kind + "s" + k + ".xml")) k++;
                name = "word/" + kind + "s" + k + ".xml";
                Document rels = relsDoc();
                addRelationship(rels, relType, kind + "s" + k + ".xml");
                parts.put(REL_PART, serializeXml(rels));
                if (!names.contains(REL_PART)) names.add(REL_PART);
                addOverride(name, ctype);
                names.add(name);
                parts.put(name, bytesOf(notesSkeleton(endnote)));
            }
            byte[] old = parts.get(name);
            if (old == null) throw new EditException(MSG_NOTE);
            Document nd = DocxReader.parseXml(old);
            Element root = nd.getDocumentElement();
            int max = 0;
            for (Element n : childrenNamed(root, kind)) {
                try {
                    max = Math.max(max, Integer.parseInt(n.getAttributeNS(W_NS, "id")));
                } catch (NumberFormatException ignored) {
                    // A note without a number does not count.
                }
            }
            id = max + 1;
            Element note = el(nd, "w", kind);
            note.setAttributeNS(W_NS, "w:id", String.valueOf(id));
            Element np = el(nd, "w", "p");
            Element mark = el(nd, "w", "r");
            mark.appendChild(superscriptRPr(nd, "w"));
            mark.appendChild(el(nd, "w", endnote ? "endnoteRef" : "footnoteRef"));
            np.appendChild(mark);
            appendTextRuns(nd, "w", np, " " + text);
            note.appendChild(np);
            root.appendChild(note);
            parts.put(name, serializeXml(nd));
        } catch (EditException e) {
            undo.run();
            throw e;
        } catch (IOException e) {
            undo.run();
            throw new EditException(MSG_NOTE);
        }
        Element refRun = element("r");
        refRun.appendChild(superscriptRPr(doc, prefix));
        Element ref = element(refName);
        ref.setAttributeNS(W_NS, prefix + ":id", String.valueOf(id));
        refRun.appendChild(ref);
        p.appendChild(refRun);
        push(() -> {
            p.removeChild(refRun);
            undo.run();
        });
        rebuildBlocks();
    }

    /** The notes part before any note: the two separators Word expects, with ids -1 and 0. */
    private static String notesSkeleton(boolean endnote) {
        String root = endnote ? "endnotes" : "footnotes";
        String note = endnote ? "endnote" : "footnote";
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:" + root + " xmlns:w=\"" + W_NS
                + "\" xmlns:r=\"" + R_NS + "\">"
                + "<w:" + note + " w:type=\"separator\" w:id=\"-1\"><w:p><w:r><w:separator/></w:r></w:p></w:" + note + ">"
                + "<w:" + note + " w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:"
                + note + ">"
                + "</w:" + root + ">";
    }

    /** A bordered paragraph (shaded when shaded is true) right after block i. Returns the block number of the new paragraph. */
    private int addBoxAfter(int i, String text, boolean shaded) throws EditException {
        Element anchor = block(i);
        Element p = element("p");
        Element pPr = element("pPr");
        Element bdr = element("pBdr");
        for (String side : new String[]{"top", "left", "bottom", "right"}) {
            Element b = element(side);
            b.setAttributeNS(W_NS, prefix + ":val", "single");
            b.setAttributeNS(W_NS, prefix + ":sz", "8");
            b.setAttributeNS(W_NS, prefix + ":space", "4");
            b.setAttributeNS(W_NS, prefix + ":color", shaded ? "BF9000" : "404040");
            bdr.appendChild(b);
        }
        pPr.appendChild(bdr);
        if (shaded) {
            Element shd = element("shd");
            shd.setAttributeNS(W_NS, prefix + ":val", "clear");
            shd.setAttributeNS(W_NS, prefix + ":color", "auto");
            shd.setAttributeNS(W_NS, prefix + ":fill", "FFF2CC");
            pPr.appendChild(shd);
        }
        p.appendChild(pPr);
        appendTextRuns(doc, prefix, p, text);
        Node parent = anchor.getParentNode();
        parent.insertBefore(p, anchor.getNextSibling());
        push(() -> parent.removeChild(p));
        rebuildBlocks();
        return i + 1;
    }

    /** A shaded note box with a border, right after block i. Returns the block number of the new paragraph. */
    public int addNoteAfter(int i, String text) throws EditException {
        return addBoxAfter(i, text, true);
    }

    /** A plain bordered text box (a bordered paragraph), right after block i. Returns the block number of the new paragraph. */
    public int addTextBoxAfter(int i, String text) throws EditException {
        return addBoxAfter(i, text, false);
    }

    /** A rectangle or an ellipse (a VML shape) in a new paragraph right after block i. Returns the block number of that paragraph. */
    public int addShapeAfter(int i, boolean ellipse) throws EditException {
        Element anchor = block(i);
        String shape = ellipse ? "oval" : "rect";
        String markup = "<w:r xmlns:w=\"" + W_NS + "\" xmlns:v=\"" + VML_NS + "\"><w:pict><v:" + shape
                + " style=\"position:relative;width:150pt;height:90pt\" fillcolor=\"#DEEAF6\" strokecolor=\"#2F5496\""
                + " strokeweight=\"1.5pt\"/></w:pict></w:r>";
        Element run;
        try {
            Document frag = DocxReader.parseXml(bytesOf(markup));
            run = (Element) doc.importNode(frag.getDocumentElement(), true);
        } catch (IOException e) {
            throw new EditException(MSG_NO_EDIT_HERE);
        }
        Element p = element("p");
        p.appendChild(run);
        Node parent = anchor.getParentNode();
        parent.insertBefore(p, anchor.getNextSibling());
        push(() -> parent.removeChild(p));
        rebuildBlocks();
        return i + 1;
    }

    /** Sets a section to start on a new page (its w:type is nextPage). */
    private static void setNextPage(Element sect) {
        removeChildrenNamed(sect, "type");
        Element t = el(sect.getOwnerDocument(), "w", "type");
        t.setAttributeNS(W_NS, "w:val", "nextPage");
        insertSectChild(sect, t);
    }

    private static int intAttr(Element e, String local, int dflt) {
        try {
            return Integer.parseInt(e.getAttributeNS(W_NS, local));
        } catch (NumberFormatException ex) {
            return dflt;
        }
    }

    /** Sets the page to portrait or landscape: the width and height are swapped as needed, and the orientation is written. */
    private static void setOrientation(Element sect, boolean landscape) {
        int w = 11906;
        int h = 16838;
        Element pgSz = childNamedIn(sect, "pgSz");
        if (pgSz != null) {
            w = intAttr(pgSz, "w", w);
            h = intAttr(pgSz, "h", h);
        } else {
            pgSz = el(sect.getOwnerDocument(), "w", "pgSz");
            insertSectChild(sect, pgSz);
        }
        int longSide = Math.max(w, h);
        int shortSide = Math.min(w, h);
        pgSz.setAttributeNS(W_NS, "w:w", String.valueOf(landscape ? longSide : shortSide));
        pgSz.setAttributeNS(W_NS, "w:h", String.valueOf(landscape ? shortSide : longSide));
        if (landscape) {
            pgSz.setAttributeNS(W_NS, "w:orient", "landscape");
        } else {
            pgSz.removeAttributeNS(W_NS, "orient");
        }
    }

    /**
     * A section break right after block i: an empty paragraph ends the section above it with the current page settings,
     * and the text after it starts on a new page. Returns the block number of the empty paragraph. Undoable.
     */
    public int addSectionBreakAfter(int i) throws EditException {
        Element anchor = block(i);
        Element bodySect = childNamedIn(body, "sectPr");
        if (bodySect == null) throw new EditException(MSG_SECTION_HERE);
        Runnable undo = snapshot();
        Node parent = anchor.getParentNode();
        Element p = element("p");
        Element pPr = element("pPr");
        pPr.appendChild(bodySect.cloneNode(true));
        p.appendChild(pPr);
        setNextPage(bodySect);
        parent.insertBefore(p, anchor.getNextSibling());
        push(() -> {
            parent.removeChild(p);
            undo.run();
        });
        rebuildBlocks();
        return i + 1;
    }

    /**
     * A blank page in its own section, portrait or landscape, right after block i. The text before it keeps its page
     * settings and the text after it starts on a new page with its own. Returns the block number of the blank paragraph.
     * Undoable.
     */
    public int addBlankPageSectionAfter(int i, boolean landscape) throws EditException {
        Element anchor = block(i);
        Element bodySect = childNamedIn(body, "sectPr");
        if (bodySect == null) throw new EditException(MSG_SECTION_HERE);
        Runnable undo = snapshot();
        Node parent = anchor.getParentNode();
        Element ending = element("p");
        Element endingPPr = element("pPr");
        endingPPr.appendChild(bodySect.cloneNode(true));
        ending.appendChild(endingPPr);
        Element blank = element("p");
        Element blankPPr = element("pPr");
        Element blankSect = (Element) bodySect.cloneNode(true);
        setOrientation(blankSect, landscape);
        setNextPage(blankSect);
        blankPPr.appendChild(blankSect);
        blank.appendChild(blankPPr);
        setNextPage(bodySect);
        parent.insertBefore(ending, anchor.getNextSibling());
        parent.insertBefore(blank, ending.getNextSibling());
        push(() -> {
            parent.removeChild(blank);
            parent.removeChild(ending);
            undo.run();
        });
        rebuildBlocks();
        return i + 2;
    }

    /**
     * Applies one formatting to the paragraph at block i, or to every paragraph of the cell at (row, col) of table i
     * when row and col are not negative. Bold, italic and underline switch on for all of them, or off when all have it
     * already. Undoable; the text is not changed.
     */
    public void applyFormat(int block, int row, int col, Format f) throws EditException {
        List<Element> ps = new ArrayList<>();
        if (row < 0 || col < 0) {
            ps.add(paragraph(block));
        } else {
            ps.addAll(childrenNamed(cell(block, row, col), "p"));
        }
        applyFormatTo(ps, f);
    }

    /** Applies bold, italic, underline or alignment to every paragraph of the body. One undo step. */
    public void applyFormatAll(Format f) throws EditException {
        applyFormatTo(allParagraphs(), f);
    }

    private void applyFormatTo(List<Element> ps, Format f) throws EditException {
        if (ps.isEmpty()) throw new EditException(MSG_NO_EDIT_HERE);
        // Switch on unless every run already has the mark (an empty paragraph gets it switched on).
        boolean on = true;
        if (f == Format.BOLD || f == Format.ITALIC || f == Format.UNDERLINE) {
            String tag = tagOf(f);
            boolean anyRun = false;
            boolean allHave = true;
            for (Element p : ps) {
                for (Element r : runsOf(p)) {
                    Element rPr = childNamedIn(r, "rPr");
                    anyRun = true;
                    if (rPr == null || childNamedIn(rPr, tag) == null) allHave = false;
                }
            }
            on = !(anyRun && allHave);
        }
        List<List<Node>> before = new ArrayList<>();
        for (Element p : ps) {
            List<Node> copy = new ArrayList<>();
            for (Node n = p.getFirstChild(); n != null; n = n.getNextSibling()) copy.add(n.cloneNode(true));
            before.add(copy);
        }
        for (Element p : ps) applyTo(p, f, on);
        push(() -> {
            for (int k = 0; k < ps.size(); k++) {
                takeChildren(ps.get(k));
                putChildren(ps.get(k), before.get(k));
            }
        });
        rebuildBlocks();
    }

    private static String tagOf(Format f) {
        switch (f) {
            case BOLD: return "b";
            case ITALIC: return "i";
            default: return "u";
        }
    }

    private void applyTo(Element p, Format f, boolean on) {
        if (f == Format.ALIGN_LEFT || f == Format.ALIGN_CENTER || f == Format.ALIGN_RIGHT || f == Format.ALIGN_JUSTIFY) {
            String val = f == Format.ALIGN_LEFT ? "left" : f == Format.ALIGN_CENTER ? "center"
                    : f == Format.ALIGN_JUSTIFY ? "both" : "right";
            Element pPr = propsOf(p, false);
            removeChildrenNamed(pPr, "jc");
            Element jc = element("jc");
            jc.setAttributeNS(W_NS, prefix + ":val", val);
            insertInOrder(pPr, jc, PPR_ORDER);
            return;
        }
        if (f == Format.DIR_LTR || f == Format.DIR_RTL) {
            Element pPr = propsOf(p, false);
            removeChildrenNamed(pPr, "bidi");
            if (f == Format.DIR_RTL) insertInOrder(pPr, element("bidi"), PPR_ORDER);
            return;
        }
        for (Element r : runsOf(p)) applyRunMark(r, f, on);
    }

    /** Switches one bold, italic or underline mark on or off in the properties of one run. */
    private void applyRunMark(Element r, Format f, boolean on) {
        String tag = tagOf(f);
        Element rPr = childNamedIn(r, "rPr");
        if (!on) {
            if (rPr != null) {
                removeChildrenNamed(rPr, tag);
                // The complex-script twin goes too, so Arabic text follows the mark.
                if (csTag(tag) != null) removeChildrenNamed(rPr, csTag(tag));
            }
            return;
        }
        if (rPr == null) {
            rPr = element("rPr");
            r.insertBefore(rPr, r.getFirstChild());
        }
        if (childNamedIn(rPr, tag) == null) {
            Element el = element(tag);
            if (f == Format.UNDERLINE) el.setAttributeNS(W_NS, prefix + ":val", "single");
            insertInOrder(rPr, el, RPR_ORDER);
        }
        // Word marks bold and italic of Arabic and other complex scripts with bCs and iCs: write the twin, or Word
        // shows the mark only on the Latin letters.
        String cs = csTag(tag);
        if (cs != null && childNamedIn(rPr, cs) == null) insertInOrder(rPr, element(cs), RPR_ORDER);
    }

    /** The complex-script twin of a character mark, or null for the marks that have none. */
    private static String csTag(String tag) {
        if ("b".equals(tag)) return "bCs";
        if ("i".equals(tag)) return "iCs";
        return null;
    }

    /** Puts a child into its place among the children of a properties element, as the schema orders them. */
    private static void insertInOrder(Element parent, Element child, List<String> order) {
        int rank = order.indexOf(child.getLocalName());
        for (Element c : DocxTree.children(parent)) {
            int r = order.indexOf(c.getLocalName());
            if (rank >= 0 && r > rank) {
                parent.insertBefore(child, c);
                return;
            }
        }
        parent.appendChild(child);
    }

    private static final List<String> PPR_ORDER = java.util.Arrays.asList(
            "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
            "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
            "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind",
            "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
            "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange");
    private static final List<String> RPR_ORDER = java.util.Arrays.asList(
            "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow",
            "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern", "position",
            "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
            "eastAsianLayout", "specVanish", "oMath");

    // ---- Size, fill, borders and merge -------------------------------------------------------------------

    /** Font sizes are in half points (Word's sz mark): one step is 2 points, and sizes stay between 6 and 72 points. */
    public static final int SIZE_STEP_HALF_PT = 4;
    public static final int MIN_SIZE_HALF_PT = 12;
    public static final int MAX_SIZE_HALF_PT = 144;
    public static final String MSG_MERGE_LAST = "لا توجد خلية بعد هذه في الصف لدمجها معها.";
    public static final String MSG_MERGE_NEXT = "الخلية التي بعدها فيها نص أو صورة، امسحها أولا ثم ادمجها.";
    public static final String MSG_MERGE_VERTICAL = "هذه الخلية أو التي بعدها مدمجة عموديا، لا يمكن دمجها هنا.";

    private static final List<String> TCPR_ORDER = java.util.Arrays.asList(
            "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar",
            "textDirection", "tcFitText", "vAlign", "hideMark");
    private static final List<String> SIDES = java.util.Arrays.asList("top", "left", "bottom", "right");

    /**
     * Makes the text one step bigger or smaller: of the paragraph at block i, or of every paragraph of the cell at
     * (row, col) when row and col are not negative. A run without its own size starts from baseHalfPt, the size the
     * view shows. Sizes stay between the smallest and the largest allowed. Undoable; the text is not changed.
     */
    public void changeFontSize(int block, int row, int col, boolean bigger, int baseHalfPt) throws EditException {
        changeSizeOf(paragraphsOf(block, row, col), bigger, baseHalfPt);
    }

    /** Makes the text of every paragraph of the body one step bigger or smaller. One undo step. */
    public void changeFontSizeAll(boolean bigger, int baseHalfPt) throws EditException {
        changeSizeOf(allParagraphs(), bigger, baseHalfPt);
    }

    private void changeSizeOf(List<Element> ps, boolean bigger, int baseHalfPt) {
        int step = bigger ? SIZE_STEP_HALF_PT : -SIZE_STEP_HALF_PT;
        List<List<Node>> before = snapshot(ps);
        for (Element p : ps) {
            Element pPr = propsOf(p, false);
            Element markPr = childNamedIn(pPr, "rPr");
            if (markPr == null) {
                markPr = element("rPr");
                insertInOrder(pPr, markPr, PPR_ORDER);
            }
            setSize(markPr, halfPtOf(markPr, baseHalfPt), step);
            for (Element r : childrenNamed(p, "r")) {
                Element rPr = childNamedIn(r, "rPr");
                if (rPr == null) {
                    rPr = element("rPr");
                    r.insertBefore(rPr, r.getFirstChild());
                }
                setSize(rPr, halfPtOf(rPr, baseHalfPt), step);
            }
        }
        push(() -> restore(ps, before));
        rebuildBlocks();
    }

    /**
     * Makes the selected characters from `from` to `to` bold, italic or underlined. The offsets count the text the view
     * shows: the paragraph's text, or for the cell at (row, col) its paragraphs joined by line breaks. Runs are split
     * where the selection starts and ends, so the text outside it keeps its marks. The mark switches on for the whole
     * selection, or off when all of it has it already. One undo step; the text is not changed.
     */
    public void applyFormatSelection(int block, int row, int col, int from, int to, Format f) throws EditException {
        if (f != Format.BOLD && f != Format.ITALIC && f != Format.UNDERLINE) {
            throw new IllegalArgumentException("not a character format: " + f);
        }
        List<Element> ps = paragraphsOf(block, row, col);
        checkSelection(ps, from, to);
        List<List<Node>> before = snapshot(ps);
        List<Element> runs = splitSelection(ps, from, to);
        if (runs.isEmpty()) {
            restore(ps, before);
            throw new EditException(MSG_NO_EDIT_HERE);
        }
        String tag = tagOf(f);
        boolean allHave = true;
        for (Element r : runs) {
            Element rPr = childNamedIn(r, "rPr");
            if (rPr == null || childNamedIn(rPr, tag) == null) allHave = false;
        }
        for (Element r : runs) applyRunMark(r, f, !allHave);
        push(() -> restore(ps, before));
        rebuildBlocks();
    }

    /** Makes the selected characters one step bigger or smaller, as changeFontSize does for whole paragraphs. */
    public void changeFontSizeSelection(int block, int row, int col, int from, int to, boolean bigger, int baseHalfPt)
            throws EditException {
        List<Element> ps = paragraphsOf(block, row, col);
        checkSelection(ps, from, to);
        List<List<Node>> before = snapshot(ps);
        List<Element> runs = splitSelection(ps, from, to);
        if (runs.isEmpty()) {
            restore(ps, before);
            throw new EditException(MSG_NO_EDIT_HERE);
        }
        int step = bigger ? SIZE_STEP_HALF_PT : -SIZE_STEP_HALF_PT;
        for (Element r : runs) {
            Element rPr = childNamedIn(r, "rPr");
            if (rPr == null) {
                rPr = element("rPr");
                r.insertBefore(rPr, r.getFirstChild());
            }
            setSize(rPr, halfPtOf(rPr, baseHalfPt), step);
        }
        push(() -> restore(ps, before));
        rebuildBlocks();
    }

    /** Refuses a selection that is empty, runs backwards or goes past the text the view shows. */
    private static void checkSelection(List<Element> ps, int from, int to) throws EditException {
        int total = 0;
        int parts = 0;
        for (Element p : ps) {
            int len = textOf(p).length();
            if (len == 0) continue;
            total += len + (parts > 0 ? 1 : 0);
            parts++;
        }
        if (from < 0 || to > total || from >= to) throw new EditException(MSG_NO_EDIT_HERE);
    }

    /**
     * Splits the runs at the two ends of the selection in each paragraph, and returns the runs that lie inside it.
     * The paragraphs of a cell are joined by one line break each, and empty paragraphs are left out, as the view joins them.
     */
    private static List<Element> splitSelection(List<Element> ps, int from, int to) {
        List<Element> inside = new ArrayList<>();
        int base = 0;
        boolean first = true;
        for (Element p : ps) {
            int len = textOf(p).length();
            if (len == 0) continue;
            if (!first) base += 1;
            int a = Math.max(0, from - base);
            int b = Math.min(len, to - base);
            if (b > a) {
                if (b < len) splitRunAt(p, b);
                if (a > 0) splitRunAt(p, a);
                int cum = 0;
                for (Element r : runsOf(p)) {
                    int u = textOf(r).length();
                    if (u > 0 && cum >= a && cum + u <= b) inside.add(r);
                    cum += u;
                }
            }
            base += len;
            first = false;
        }
        return inside;
    }

    /** The runs of a paragraph in reading order, as the view reads them: deleted text and fields' codes are left out. */
    private static List<Element> runsOf(Node container) {
        List<Element> out = new ArrayList<>();
        collectRuns(container, out);
        return out;
    }

    private static void collectRuns(Node container, List<Element> out) {
        for (Node c = container.getFirstChild(); c != null; c = c.getNextSibling()) {
            if (!(c instanceof Element)) continue;
            Element e = (Element) c;
            String n = e.getLocalName();
            if (n == null || NO_TEXT.contains(n)) continue;
            if ("r".equals(n)) out.add(e);
            else collectRuns(e, out);
        }
    }

    /** Splits the run that holds offset `at` of a paragraph's text, so that a run starts there. */
    private static void splitRunAt(Element p, int at) {
        int cum = 0;
        for (Element r : runsOf(p)) {
            int u = textOf(r).length();
            if (cum < at && at < cum + u) {
                splitRun(r, at - cum);
                return;
            }
            cum += u;
        }
    }

    /** Splits a run after k characters of its text. The second part is a new run after the first, with the same mark. */
    private static void splitRun(Element r, int k) {
        int cum = 0;
        Node cut = null;
        for (Element c : DocxTree.children(r)) {
            if ("rPr".equals(c.getLocalName())) continue;
            int u = unitsOf(c);
            if (cum == k) {
                cut = c;
                break;
            }
            if (cum + u > k) {
                if (!"t".equals(c.getLocalName())) {
                    cut = c;
                    break;
                }
                String s = c.getTextContent();
                int j = k - cum;
                c.setTextContent(s.substring(0, j));
                c.setAttributeNS(XML_NS, "xml:space", "preserve");
                Element rest = (Element) c.cloneNode(false);
                rest.setTextContent(s.substring(j));
                rest.setAttributeNS(XML_NS, "xml:space", "preserve");
                r.insertBefore(rest, c.getNextSibling());
                cut = rest;
                break;
            }
            cum += u;
        }
        if (cut == null) return;
        Element second = (Element) r.cloneNode(false);
        Element rPr = childNamedIn(r, "rPr");
        if (rPr != null) second.appendChild(rPr.cloneNode(true));
        for (Node n = cut; n != null; ) {
            Node next = n.getNextSibling();
            r.removeChild(n);
            second.appendChild(n);
            n = next;
        }
        r.getParentNode().insertBefore(second, r.getNextSibling());
    }

    /** The number of text characters one element counts for, as the view reads it. */
    private static int unitsOf(Element e) {
        String n = e.getLocalName();
        if (n == null || NO_TEXT.contains(n)) return 0;
        switch (n) {
            case "t": return e.getTextContent().length();
            case "tab":
            case "br":
            case "cr":
            case "noBreakHyphen": return 1;
            default: return textOf(e).length();
        }
    }

    /** Elements whose text the view does not show. */
    private static final Set<String> NO_TEXT = new HashSet<>(java.util.Arrays.asList(
            "pPr", "rPr", "sdtPr", "tblPr", "trPr", "tcPr", "sectPr", "delText", "moveFrom", "del", "instrText",
            "drawing", "pict", "object"));

    /** The size of the text in half points, from its own mark or from the given size when it has none. */
    private int halfPtOf(Element rPr, int fallback) {
        Element sz = childNamedIn(rPr, "sz");
        if (sz == null) return fallback;
        try {
            return Integer.parseInt(sz.getAttributeNS(W_NS, "val"));
        } catch (NumberFormatException e) {
            return fallback;
        }
    }

    /** Sets the size of a run one step on from the current one, both for Latin and for the complex script. */
    private void setSize(Element rPr, int current, int step) {
        int next = Math.max(MIN_SIZE_HALF_PT, Math.min(MAX_SIZE_HALF_PT, current + step));
        for (String tag : new String[] {"sz", "szCs"}) {
            removeChildrenNamed(rPr, tag);
            Element el = element(tag);
            el.setAttributeNS(W_NS, prefix + ":val", String.valueOf(next));
            insertInOrder(rPr, el, RPR_ORDER);
        }
    }

    /**
     * Fills the paragraph at block i, or the cell at (row, col) of table i, with one colour given as six hex digits.
     * A null colour takes the fill away. Undoable; the text is not changed.
     */
    public void applyFill(int block, int row, int col, String hex) throws EditException {
        boolean cell = row >= 0 && col >= 0;
        Element target = cell ? cell(block, row, col) : paragraph(block);
        List<Node> before = cloneChildren(target);
        Element pr = propsOf(target, cell);
        removeChildrenNamed(pr, "shd");
        if (hex != null) {
            Element shd = element("shd");
            shd.setAttributeNS(W_NS, prefix + ":val", "clear");
            shd.setAttributeNS(W_NS, prefix + ":color", "auto");
            shd.setAttributeNS(W_NS, prefix + ":fill", hex);
            insertInOrder(pr, shd, cell ? TCPR_ORDER : PPR_ORDER);
        }
        push(() -> restore(target, before));
        rebuildBlocks();
    }

    /**
     * Puts a thin black line on all four sides of the paragraph at block i, or of the cell at (row, col) of table i.
     * The lines replace any border the target had. Undoable; the text is not changed.
     */
    public void applyBorders(int block, int row, int col) throws EditException {
        boolean cell = row >= 0 && col >= 0;
        Element target = cell ? cell(block, row, col) : paragraph(block);
        List<Node> before = cloneChildren(target);
        Element pr = propsOf(target, cell);
        String tag = cell ? "tcBorders" : "pBdr";
        removeChildrenNamed(pr, tag);
        Element borders = element(tag);
        for (String side : SIDES) {
            Element line = element(side);
            line.setAttributeNS(W_NS, prefix + ":val", "single");
            line.setAttributeNS(W_NS, prefix + ":sz", "4");
            line.setAttributeNS(W_NS, prefix + ":space", "0");
            line.setAttributeNS(W_NS, prefix + ":color", "000000");
            borders.appendChild(line);
        }
        insertInOrder(pr, borders, cell ? TCPR_ORDER : PPR_ORDER);
        push(() -> restore(target, before));
        rebuildBlocks();
    }

    /**
     * Merges the cell at (row, col) of table t with the cell after it in the same row, so the merged cell spans both
     * columns. The cell after must be empty and hold no picture, so no text is moved or lost; cells merged up and down
     * are refused. Undoable.
     */
    public void mergeWithNext(int t, int r, int c) throws EditException {
        Element tr = row(table(t), r);
        List<Element> cells = childrenNamed(tr, "tc");
        if (c < 0 || c >= cells.size()) throw new EditException(MSG_NO_EDIT_HERE);
        if (c + 1 >= cells.size()) throw new EditException(MSG_MERGE_LAST);
        Element a = cells.get(c);
        Element b = cells.get(c + 1);
        if (containsNamed(a, "vMerge") || containsNamed(b, "vMerge")) throw new EditException(MSG_MERGE_VERTICAL);
        StringBuilder text = new StringBuilder();
        appendText(b, text);
        if (blockedIn(b) != null || text.toString().trim().length() > 0) throw new EditException(MSG_MERGE_NEXT);
        List<Node> rowBefore = new ArrayList<>();
        for (Node n = tr.getFirstChild(); n != null; n = n.getNextSibling()) rowBefore.add(n);
        Element tcPr = propsOf(a, true);
        List<Node> cellBefore = cloneChildren(tcPr);
        int wa = twipsOf(a);
        int wb = twipsOf(b);
        removeChildrenNamed(tcPr, "gridSpan");
        Element span = element("gridSpan");
        span.setAttributeNS(W_NS, prefix + ":val", String.valueOf(spanOf(a) + spanOf(b)));
        insertInOrder(tcPr, span, TCPR_ORDER);
        if (wa > 0 && wb > 0) {
            removeChildrenNamed(tcPr, "tcW");
            Element w = element("tcW");
            w.setAttributeNS(W_NS, prefix + ":w", String.valueOf(wa + wb));
            w.setAttributeNS(W_NS, prefix + ":type", "dxa");
            insertInOrder(tcPr, w, TCPR_ORDER);
        }
        tr.removeChild(b);
        push(() -> {
            takeChildren(tr);
            putChildren(tr, rowBefore);
            restore(tcPr, cellBefore);
        });
        rebuildBlocks();
    }

    /** The paragraphs an edit of one paragraph or of one cell works on. */
    private List<Element> paragraphsOf(int block, int row, int col) throws EditException {
        List<Element> ps = new ArrayList<>();
        if (row < 0 || col < 0) {
            ps.add(paragraph(block));
        } else {
            ps.addAll(childrenNamed(cell(block, row, col), "p"));
        }
        if (ps.isEmpty()) throw new EditException(MSG_NO_EDIT_HERE);
        return ps;
    }

    /** The paragraph or cell properties of an element, made first among its children when it has none yet. */
    private Element propsOf(Element e, boolean cell) {
        String tag = cell ? "tcPr" : "pPr";
        Element pr = childNamedIn(e, tag);
        if (pr == null) {
            pr = element(tag);
            e.insertBefore(pr, e.getFirstChild());
        }
        return pr;
    }

    private static List<Node> cloneChildren(Element e) {
        List<Node> copy = new ArrayList<>();
        for (Node n = e.getFirstChild(); n != null; n = n.getNextSibling()) copy.add(n.cloneNode(true));
        return copy;
    }

    private static List<List<Node>> snapshot(List<Element> es) {
        List<List<Node>> out = new ArrayList<>();
        for (Element e : es) out.add(cloneChildren(e));
        return out;
    }

    private static void restore(List<Element> es, List<List<Node>> copies) {
        for (int k = 0; k < es.size(); k++) restore(es.get(k), copies.get(k));
    }

    private static void restore(Element e, List<Node> copy) {
        takeChildren(e);
        putChildren(e, copy);
    }

    /** How many grid columns a cell spans: its gridSpan mark, or one. */
    private static int spanOf(Element tc) {
        Element pr = childNamedIn(tc, "tcPr");
        Element gs = pr == null ? null : childNamedIn(pr, "gridSpan");
        if (gs == null) return 1;
        try {
            return Math.max(1, Integer.parseInt(gs.getAttributeNS(W_NS, "val")));
        } catch (NumberFormatException e) {
            return 1;
        }
    }

    /** The width of a cell in twips when the file gives it in twips, else zero. */
    private static int twipsOf(Element tc) {
        Element pr = childNamedIn(tc, "tcPr");
        Element w = pr == null ? null : childNamedIn(pr, "tcW");
        if (w == null || !"dxa".equals(w.getAttributeNS(W_NS, "type"))) return 0;
        try {
            return Integer.parseInt(w.getAttributeNS(W_NS, "w"));
        } catch (NumberFormatException e) {
            return 0;
        }
    }

    public boolean canUndo() {
        return !undoSteps.isEmpty();
    }

    /** True when there is a change that was taken back and can be put back. */
    public boolean canRedo() {
        return !redoBodies.isEmpty();
    }

    /** Takes back the last change. Does nothing when there is none left. */
    public void undo() {
        Runnable step = undoSteps.pollLast();
        if (step == null) return;
        // The document as it stands is what redo has to put back.
        try {
            redoBodies.addLast(serializeXml(body.getOwnerDocument()));
        } catch (IOException e) {
            redoBodies.clear();
        }
        step.run();
        rebuildBlocks();
    }

    /** Puts back the last change that was taken back. Does nothing when there is none. */
    public void redo() {
        byte[] before = redoBodies.pollLast();
        if (before == null) return;
        try {
            Document saved = DocxReader.parseXml(before);
            Element savedBody = childNamedIn(saved.getDocumentElement(), "body");
            if (savedBody == null) return;
            takeChildren(body);
            for (Element child : DocxTree.children(savedBody)) {
                body.appendChild(body.getOwnerDocument().importNode(child, true));
            }
            rebuildBlocks();
        } catch (IOException e) {
            // A snapshot that cannot be read leaves the document as it stands: nothing is lost.
        }
    }

    // ---- Find and replace --------------------------------------------------------------------------------

    /** The places changed by a replace all, and the places left as they are because the editor refuses them. */
    public static final class Replaced {
        public final int changed;
        public final int skipped;

        Replaced(int changed, int skipped) {
            this.changed = changed;
            this.skipped = skipped;
        }
    }

    /** Plain text, ignoring case. Null for an empty search. */
    private static Pattern searchPattern(String find) {
        if (find == null || find.isEmpty()) return null;
        return Pattern.compile(Pattern.quote(find), Pattern.CASE_INSENSITIVE | Pattern.UNICODE_CASE);
    }

    /** How many times the text occurs in the paragraphs and table cells of the copy. */
    public int countText(String find) throws EditException {
        Pattern p = searchPattern(find);
        if (p == null) return 0;
        int total = 0;
        for (int i = 0; i < blocks.size(); i++) {
            if (!isTable(i)) {
                total += countIn(p, paragraphText(i));
            } else {
                for (List<String> row : tableRows(i)) {
                    for (String cell : row) total += countIn(p, cell);
                }
            }
        }
        return total;
    }

    private static int countIn(Pattern p, String text) {
        Matcher m = p.matcher(text);
        int n = 0;
        while (m.find()) n++;
        return n;
    }

    /**
     * The first place that holds the text, from block start on and then wrapping to the top. A place is a paragraph
     * (row and col are -1) or a table cell. Places the editor refuses are passed over. Null when there is none.
     */
    public int[] findText(int start, String find) throws EditException {
        Pattern p = searchPattern(find);
        int n = blocks.size();
        if (p == null || n == 0) return null;
        int from = start < 0 ? 0 : start % n;
        for (int k = 0; k < n; k++) {
            int i = (from + k) % n;
            if (!isTable(i)) {
                if (blockedIn(paragraph(i)) == null && p.matcher(paragraphText(i)).find()) return new int[] {i, -1, -1};
                continue;
            }
            List<List<String>> rows = tableRows(i);
            for (int r = 0; r < rows.size(); r++) {
                List<String> cells = rows.get(r);
                for (int c = 0; c < cells.size(); c++) {
                    if (p.matcher(cells.get(c)).find() && blockedIn(cell(i, r, c)) == null) return new int[] {i, r, c};
                }
            }
        }
        return null;
    }

    /**
     * Replaces the first occurrence of find in the place at (from findText). Returns false when the place has no
     * match left. The place must be one the editor accepts; findText only gives such places.
     */
    public boolean replaceFirstAt(int[] at, String find, String with) throws EditException {
        Pattern p = searchPattern(find);
        if (p == null || at == null) return false;
        String text = at[1] < 0 ? paragraphText(at[0]) : tableRows(at[0]).get(at[1]).get(at[2]);
        Matcher m = p.matcher(text);
        if (!m.find()) return false;
        String next = text.substring(0, m.start()) + with + text.substring(m.end());
        if (at[1] < 0) setParagraphText(at[0], next); else setCellText(at[0], at[1], at[2], next);
        return true;
    }

    /**
     * Replaces every occurrence of find in the paragraphs and table cells of the copy. Places the editor refuses
     * (pictures, fields, links, tracked changes) are left as they are and counted as skipped. The whole replace is
     * one undo step.
     */
    public Replaced replaceAllText(String find, String with) throws EditException {
        Pattern p = searchPattern(find);
        if (p == null) return new Replaced(0, 0);
        long before = pushes;
        int changed = 0;
        int skipped = 0;
        for (int i = 0; i < blocks.size(); i++) {
            if (!isTable(i)) {
                String text = paragraphText(i);
                if (!p.matcher(text).find()) continue;
                try {
                    setParagraphText(i, p.matcher(text).replaceAll(Matcher.quoteReplacement(with)));
                    changed++;
                } catch (EditException e) {
                    skipped++;
                }
                continue;
            }
            List<List<String>> rows = tableRows(i);
            for (int r = 0; r < rows.size(); r++) {
                List<String> cells = rows.get(r);
                for (int c = 0; c < cells.size(); c++) {
                    String text = cells.get(c);
                    if (!p.matcher(text).find()) continue;
                    try {
                        setCellText(i, r, c, p.matcher(text).replaceAll(Matcher.quoteReplacement(with)));
                        changed++;
                    } catch (EditException e) {
                        skipped++;
                    }
                }
            }
        }
        joinUndoSteps(pushes - before);
        return new Replaced(changed, skipped);
    }

    /** Joins the newest made undo steps into one, so one undo takes back a whole replace. */
    private void joinUndoSteps(long made) {
        int count = (int) Math.min(made, undoSteps.size());
        if (count <= 1) return;
        List<Runnable> steps = new ArrayList<>();
        for (int k = 0; k < count; k++) steps.add(undoSteps.pollLast());
        undoSteps.addLast(() -> {
            for (Runnable s : steps) s.run();
        });
    }

    // ---- Pictures ----------------------------------------------------------------------------------------

    public static final long MAX_PICTURE_BYTES = 10L * 1024 * 1024;
    public static final String MSG_PICTURE_BIG = "هذه الصورة أكبر من 10 ميغابايت، اختر صورة أصغر.";
    public static final String MSG_PICTURE_TYPE = "نوع هذه الصورة غير مدعوم، اختر صورة عادية من صور الهاتف.";
    public static final String MSG_PICTURE_BROKEN = "تعذر قراءة هذه الصورة، اختر صورة أخرى.";

    /** A picture is never wider than 6 inches on the page; 914400 EMU make an inch, 9525 EMU a pixel at 96 dpi. */
    static final long MAX_PICTURE_EMU = 6L * 914400L;
    private static final long EMU_PER_PIXEL = 9525L;
    private static final String REL_PART = "word/_rels/document.xml.rels";
    private static final String TYPES_PART = "[Content_Types].xml";
    private static final String REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static final String TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types";
    private static final String IMAGE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
    private static final String WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    private static final String A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static final String PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture";
    private static final String R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /** The picture type as a file extension: "png" or "jpeg", or null for any other bytes. */
    public static String pictureExtension(byte[] img) {
        if (img == null || img.length < 8) return null;
        if ((img[0] & 0xFF) == 0x89 && img[1] == 'P' && img[2] == 'N' && img[3] == 'G') return "png";
        if ((img[0] & 0xFF) == 0xFF && (img[1] & 0xFF) == 0xD8 && (img[2] & 0xFF) == 0xFF) return "jpeg";
        return null;
    }

    /** Width and height in pixels, read from the picture header only; null when they cannot be read. */
    static int[] pictureSize(byte[] img) {
        String ext = pictureExtension(img);
        if ("png".equals(ext)) {
            if (img.length < 24 || img[12] != 'I' || img[13] != 'H' || img[14] != 'D' || img[15] != 'R') return null;
            long w = u32(img, 16), h = u32(img, 20);
            return w > 0 && h > 0 ? new int[] {(int) w, (int) h} : null;
        }
        if ("jpeg".equals(ext)) {
            int p = 2;
            while (p + 9 < img.length) {
                if ((img[p] & 0xFF) != 0xFF) return null;
                int marker = img[p + 1] & 0xFF;
                if (marker == 0xFF) {
                    p++;
                    continue;
                }
                if (marker == 0xD8 || marker == 0x01 || (marker >= 0xD0 && marker <= 0xD7)) {
                    p += 2;
                    continue;
                }
                int len = ((img[p + 2] & 0xFF) << 8) | (img[p + 3] & 0xFF);
                if (marker >= 0xC0 && marker <= 0xCF && marker != 0xC4 && marker != 0xC8 && marker != 0xCC) {
                    int h = ((img[p + 5] & 0xFF) << 8) | (img[p + 6] & 0xFF);
                    int w = ((img[p + 7] & 0xFF) << 8) | (img[p + 8] & 0xFF);
                    return w > 0 && h > 0 ? new int[] {w, h} : null;
                }
                if (len < 2) return null;
                p += 2 + len;
            }
        }
        return null;
    }

    private static long u32(byte[] b, int o) {
        return ((long) (b[o] & 0xFF) << 24) | ((b[o + 1] & 0xFF) << 16) | ((b[o + 2] & 0xFF) << 8) | (b[o + 3] & 0xFF);
    }

    /**
     * Puts a PNG or JPEG picture into the copy. A paragraph block gets the picture at its end. Another block (a table)
     * gets a new paragraph after it; no block (none selected) gets a new paragraph at the end of the document.
     * The picture is stored as a media part with its relationship and content type, all taken back by undo.
     * Returns the block number of the paragraph that holds the picture.
     */
    public int insertPicture(int block, byte[] image) throws EditException {
        if (image == null || image.length == 0) throw new EditException(MSG_PICTURE_BROKEN);
        if (image.length > MAX_PICTURE_BYTES) throw new EditException(MSG_PICTURE_BIG);
        String ext = pictureExtension(image);
        if (ext == null) throw new EditException(MSG_PICTURE_TYPE);
        int[] px = pictureSize(image);
        if (px == null || px[0] > 50000 || px[1] > 50000) throw new EditException(MSG_PICTURE_BROKEN);
        long cx = px[0] * EMU_PER_PIXEL;
        long cy = px[1] * EMU_PER_PIXEL;
        if (cx > MAX_PICTURE_EMU) {
            cy = cy * MAX_PICTURE_EMU / cx;
            cx = MAX_PICTURE_EMU;
        }
        if (cy < 1) cy = 1;

        // Everything that can fail is built first; the copy changes only after that.
        String media;
        int k = 1;
        do {
            media = "word/media/hyv-picture-" + k++ + "." + ext;
        } while (names.contains(media));
        String mediaFile = media.substring("word/".length());
        byte[] oldRels = parts.get(REL_PART);
        byte[] oldTypes = parts.get(TYPES_PART);
        Document rels;
        Document types;
        Document frag;
        try {
            rels = DocxReader.parseXml(oldRels != null ? oldRels : bytesOf(
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"" + REL_NS + "\"/>"));
            types = DocxReader.parseXml(oldTypes);
        } catch (IOException e) {
            throw new EditException(MSG_PICTURE_BROKEN);
        }
        String relId = freeRelId(rels.getDocumentElement());
        Element rel = rels.createElementNS(REL_NS, "Relationship");
        rel.setAttribute("Id", relId);
        rel.setAttribute("Type", IMAGE_REL);
        rel.setAttribute("Target", mediaFile);
        rels.getDocumentElement().appendChild(rel);
        boolean typeMissing = true;
        for (Element d : childrenNamed(types.getDocumentElement(), "Default")) {
            if (ext.equalsIgnoreCase(d.getAttribute("Extension"))) typeMissing = false;
        }
        if (typeMissing) {
            Element d = types.createElementNS(TYPES_NS, "Default");
            d.setAttribute("Extension", ext);
            d.setAttribute("ContentType", "image/" + ext);
            types.getDocumentElement().appendChild(d);
        }
        int docPrId = freeDocPrId();
        String frMarkup = "<w:r xmlns:w=\"" + W_NS + "\" xmlns:wp=\"" + WP_NS + "\" xmlns:a=\"" + A_NS
                + "\" xmlns:pic=\"" + PIC_NS + "\" xmlns:r=\"" + R_NS + "\"><w:drawing>"
                + "<wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">"
                + "<wp:extent cx=\"" + cx + "\" cy=\"" + cy + "\"/>"
                + "<wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>"
                + "<wp:docPr id=\"" + docPrId + "\" name=\"Picture " + docPrId + "\"/>"
                + "<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect=\"1\"/></wp:cNvGraphicFramePr>"
                + "<a:graphic><a:graphicData uri=\"" + PIC_NS + "\"><pic:pic>"
                + "<pic:nvPicPr><pic:cNvPr id=\"" + docPrId + "\" name=\"" + mediaFile + "\"/><pic:cNvPicPr/></pic:nvPicPr>"
                + "<pic:blipFill><a:blip r:embed=\"" + relId + "\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>"
                + "<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"" + cx + "\" cy=\"" + cy + "\"/></a:xfrm>"
                + "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr>"
                + "</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";
        try {
            frag = DocxReader.parseXml(bytesOf(frMarkup));
        } catch (IOException e) {
            throw new EditException(MSG_PICTURE_BROKEN);
        }
        Element run = (Element) doc.importNode(frag.getDocumentElement(), true);
        byte[] relsBytes;
        byte[] typesBytes;
        try {
            relsBytes = serializeXml(rels);
            typesBytes = typeMissing ? serializeXml(types) : null;
        } catch (IOException e) {
            throw new EditException(MSG_PICTURE_BROKEN);
        }

        // Apply the change to the paragraph or a new paragraph.
        Element target;
        Node parent;
        Node after;
        boolean newParagraph = !(block >= 0 && block < blocks.size() && "p".equals(blocks.get(block).getLocalName()));
        Element np = null;
        if (!newParagraph) {
            target = blocks.get(block);
            target.appendChild(run);
            parent = null;
            after = null;
        } else {
            np = element("p");
            np.appendChild(run);
            if (block >= 0 && block < blocks.size()) {
                Element anchor = blocks.get(block);
                parent = anchor.getParentNode();
                after = anchor.getNextSibling();
                parent.insertBefore(np, after);
            } else {
                parent = body;
                after = childNamedIn(body, "sectPr");
                body.insertBefore(np, after);
            }
            target = np;
        }
        boolean relsNew = oldRels == null;
        if (relsNew) names.add(REL_PART);
        parts.put(REL_PART, relsBytes);
        if (typesBytes != null) parts.put(TYPES_PART, typesBytes);
        names.add(media);
        parts.put(media, image);
        final Element placed = target;
        final Node placedParent = parent;
        final Node placedAfter = after;
        final Element placedNew = np;
        final String mediaName = media;
        final Element placedRun = run;
        push(() -> {
            if (placedNew != null) {
                placedParent.removeChild(placedNew);
            } else {
                placed.removeChild(placedRun);
            }
            names.remove(mediaName);
            parts.remove(mediaName);
            if (relsNew) {
                names.remove(REL_PART);
                parts.remove(REL_PART);
            } else {
                parts.put(REL_PART, oldRels);
            }
            if (typesBytes != null) parts.put(TYPES_PART, oldTypes);
        });
        rebuildBlocks();
        return newParagraph ? blocks.indexOf(placed) : block;
    }

    /** The lowest relationship id after the ids already in use: rId1, rId2 and so on. */
    private static String freeRelId(Element root) {
        int max = 0;
        for (Element r : childrenNamed(root, "Relationship")) {
            String id = r.getAttribute("Id");
            if (id.startsWith("rId")) {
                try {
                    max = Math.max(max, Integer.parseInt(id.substring(3)));
                } catch (NumberFormatException ignored) {
                    // Another id form does not count.
                }
            }
        }
        return "rId" + (max + 1);
    }

    /** One more than the largest docPr id in the document, so every picture has its own id. */
    private int freeDocPrId() {
        long max = 0;
        org.w3c.dom.NodeList list = doc.getElementsByTagNameNS("*", "docPr");
        for (int i = 0; i < list.getLength(); i++) {
            try {
                max = Math.max(max, Long.parseLong(((Element) list.item(i)).getAttribute("id")));
            } catch (NumberFormatException ignored) {
                // A bad id does not count.
            }
        }
        return (int) Math.min(Integer.MAX_VALUE - 1, max + 1);
    }

    private static byte[] bytesOf(String s) {
        return s.getBytes(java.nio.charset.StandardCharsets.UTF_8);
    }

    // ---- Writing -----------------------------------------------------------------------------------------

    /** The docx bytes of the working copy. Every zip part except word/document.xml has the same content as before. */
    public byte[] toBytes() throws IOException {
        byte[] xml = serialize();
        ByteArrayOutputStream bo = new ByteArrayOutputStream();
        try (ZipOutputStream zout = new ZipOutputStream(bo)) {
            for (String name : names) {
                zout.putNextEntry(new ZipEntry(name));
                zout.write(DocxReader.DOCUMENT_PART.equals(name) ? xml : parts.get(name));
                zout.closeEntry();
            }
        }
        return bo.toByteArray();
    }

    private byte[] serialize() throws IOException {
        return serializeXml(doc);
    }

    private static byte[] serializeXml(Document d) throws IOException {
        try {
            Transformer t = TransformerFactory.newInstance().newTransformer();
            t.setOutputProperty(OutputKeys.ENCODING, "UTF-8");
            t.setOutputProperty(OutputKeys.STANDALONE, "yes");
            ByteArrayOutputStream bo = new ByteArrayOutputStream();
            t.transform(new DOMSource(d), new StreamResult(bo));
            return bo.toByteArray();
        } catch (javax.xml.transform.TransformerException | RuntimeException e) {
            throw new IOException(DocxReader.MSG_BROKEN, e);
        }
    }

    // ---- Home-tab marks, styles, lists and indents -------------------------------------------------------

    private static final String NUM_PART = "word/numbering.xml";
    private static final String STYLES_PART = "word/styles.xml";
    private static final String NUM_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering";
    private static final String STYLES_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
    private static final String NUM_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml";
    private static final String STYLES_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml";
    public static final String MSG_STYLE_HERE = "تعذر تطبيق هذا النمط في هذا الملف.";
    /** The largest indent a paragraph gets from the indent buttons: five steps of half an inch. */
    public static final int MAX_INDENT_TWIPS = 3600;
    /** One indent step, in twips: half an inch. */
    public static final int INDENT_STEP_TWIPS = 720;

    /** Every paragraph of the body in reading order: the body's own paragraphs and those in tables. */
    private List<Element> allParagraphs() {
        List<Element> out = new ArrayList<>();
        for (Element b : blocks) {
            if ("p".equals(b.getLocalName())) out.add(b);
            collectParagraphs(b, out);
        }
        return out;
    }

    private static void collectParagraphs(Element e, List<Element> out) {
        for (Element c : DocxTree.children(e)) {
            if ("p".equals(c.getLocalName())) out.add(c);
            collectParagraphs(c, out);
        }
    }

    /**
     * Sets a run mark on the selected characters from `from` to `to` of the paragraph or cell at (block, row, col).
     * A negative from sets it on the whole paragraphs, marks included. STRIKE switches on for all of the selection, or
     * off when all of it has it. COLOUR takes six hex digits, HIGHLIGHT a Word highlight name or "none", and FONT a font
     * name, and VERT "superscript", "subscript" or "baseline". One undo step; the text is not changed.
     */
    public void setMark(int block, int row, int col, int from, int to, Mark m, String value) throws EditException {
        List<Element> ps = paragraphsOf(block, row, col);
        List<List<Node>> before = snapshot(ps);
        List<Element> holders;
        if (from < 0) {
            holders = new ArrayList<>();
            for (Element p : ps) {
                holders.addAll(runsOf(p));
                holders.add(propsOf(p, false));
            }
        } else {
            checkSelection(ps, from, to);
            holders = splitSelection(ps, from, to);
        }
        if (holders.isEmpty()) {
            restore(ps, before);
            throw new EditException(MSG_NO_EDIT_HERE);
        }
        markHolders(holders, m, value);
        push(() -> restore(ps, before));
        rebuildBlocks();
    }

    /** Sets a run mark on all the text of the body, as setMark does for whole paragraphs. One undo step. */
    public void setMarkAll(Mark m, String value) throws EditException {
        List<Element> ps = allParagraphs();
        if (ps.isEmpty()) throw new EditException(MSG_NO_EDIT_HERE);
        List<List<Node>> before = snapshot(ps);
        List<Element> holders = new ArrayList<>();
        for (Element p : ps) {
            holders.addAll(runsOf(p));
            holders.add(propsOf(p, false));
        }
        markHolders(holders, m, value);
        push(() -> restore(ps, before));
        rebuildBlocks();
    }

    /**
     * Writes one mark into each holder: a run, or a paragraph's properties (its paragraph mark). STRIKE is decided
     * first: on unless every holder has it already.
     */
    private void markHolders(List<Element> holders, Mark m, String value) {
        boolean on = true;
        if (m == Mark.STRIKE) {
            boolean all = true;
            for (Element h : holders) {
                Element rPr = childNamedIn(h, "rPr");
                if (rPr == null || childNamedIn(rPr, "strike") == null) all = false;
            }
            on = !all;
        }
        for (Element h : holders) {
            boolean paragraphMark = "pPr".equals(h.getLocalName());
            Element rPr = childNamedIn(h, "rPr");
            if (rPr == null) {
                if ((m == Mark.STRIKE && !on) || (m == Mark.HIGHLIGHT && "none".equals(value))
                        || (m == Mark.VERT && "baseline".equals(value))) continue;
                rPr = element("rPr");
                if (paragraphMark) insertInOrder(h, rPr, PPR_ORDER);
                else h.insertBefore(rPr, h.getFirstChild());
            }
            switch (m) {
                case STRIKE:
                    removeChildrenNamed(rPr, "strike");
                    if (on) insertInOrder(rPr, element("strike"), RPR_ORDER);
                    break;
                case COLOUR:
                    removeChildrenNamed(rPr, "color");
                    Element color = element("color");
                    color.setAttributeNS(W_NS, prefix + ":val", value);
                    insertInOrder(rPr, color, RPR_ORDER);
                    break;
                case HIGHLIGHT:
                    removeChildrenNamed(rPr, "highlight");
                    if (!"none".equals(value)) {
                        Element hl = element("highlight");
                        hl.setAttributeNS(W_NS, prefix + ":val", value);
                        insertInOrder(rPr, hl, RPR_ORDER);
                    }
                    break;
                case FONT:
                    removeChildrenNamed(rPr, "rFonts");
                    Element fonts = element("rFonts");
                    for (String a : new String[] {"ascii", "hAnsi", "cs", "eastAsia"}) {
                        fonts.setAttributeNS(W_NS, prefix + ":" + a, value);
                    }
                    insertInOrder(rPr, fonts, RPR_ORDER);
                    break;
                case VERT:
                    removeChildrenNamed(rPr, "vertAlign");
                    if (!"baseline".equals(value)) {
                        Element va = element("vertAlign");
                        va.setAttributeNS(W_NS, prefix + ":val", value);
                        insertInOrder(rPr, va, RPR_ORDER);
                    }
                    break;
                default:
                    break;
            }
        }
    }

    /**
     * Sets the line spacing of the paragraph or cell at (block, row, col): line is in 240ths of a line (240 single, 360
     * one and a half, 480 double). One undo step; the text is not changed.
     */
    public void setLineSpacing(int block, int row, int col, int line) throws EditException {
        spacingOf(paragraphsOf(block, row, col), line);
    }

    /** Sets the line spacing of every paragraph in the body, as setLineSpacing does for one. One undo step. */
    public void setLineSpacingAll(int line) throws EditException {
        spacingOf(allParagraphs(), line);
    }

    private void spacingOf(List<Element> ps, int line) throws EditException {
        if (ps.isEmpty()) throw new EditException(MSG_NO_EDIT_HERE);
        List<List<Node>> before = snapshot(ps);
        for (Element p : ps) {
            Element pPr = propsOf(p, false);
            Element sp = childNamedIn(pPr, "spacing");
            if (sp == null) {
                sp = element("spacing");
                insertInOrder(pPr, sp, PPR_ORDER);
            }
            sp.setAttributeNS(W_NS, prefix + ":line", String.valueOf(line));
            sp.setAttributeNS(W_NS, prefix + ":lineRule", "auto");
        }
        push(() -> restore(ps, before));
        rebuildBlocks();
    }

    /** Sets the paragraph style of the paragraph or cell at (block, row, col): "Normal" or Heading1 to Heading4. */
    public void setStyle(int block, int row, int col, String styleId) throws EditException {
        setStyleOf(paragraphsOf(block, row, col), styleId);
    }

    /** Sets the paragraph style of every paragraph in the body. One undo step. */
    public void setStyleAll(String styleId) throws EditException {
        setStyleOf(allParagraphs(), styleId);
    }

    private void setStyleOf(List<Element> ps, String styleId) throws EditException {
        if (ps.isEmpty()) throw new EditException(MSG_NO_EDIT_HERE);
        boolean normal = "Normal".equals(styleId);
        if (!normal) ensureHeadingStyle(styleId);
        List<List<Node>> before = snapshot(ps);
        keepDirection(ps);
        for (Element p : ps) {
            Element pPr = propsOf(p, false);
            removeChildrenNamed(pPr, "pStyle");
            if (!normal) {
                Element s = element("pStyle");
                s.setAttributeNS(W_NS, prefix + ":val", styleId);
                insertInOrder(pPr, s, PPR_ORDER);
            }
        }
        push(() -> restore(ps, before));
        rebuildBlocks();
    }

    /**
     * Keeps the reading direction a paragraph shows when its style changes. A paragraph that reads right-to-left
     * through the document defaults or its current style, without a mark of its own, gets the bidi mark on itself
     * before the style changes, so the new style cannot turn the text. Word keeps the direction the same way.
     */
    private void keepDirection(List<Element> ps) {
        WordStyles styles;
        try {
            styles = DocxReader.styleFormats(parts.get(STYLES_PART));
        } catch (IOException e) {
            styles = new WordStyles(null, null, null);
        }
        for (Element p : ps) {
            Element pPr = childNamedIn(p, "pPr");
            if (pPr != null && childNamedIn(pPr, "bidi") != null) continue;
            Element st = pPr == null ? null : childNamedIn(pPr, "pStyle");
            String cur = st == null ? null : st.getAttributeNS(W_NS, "val");
            Map<String, String> merged = styles.paragraph(cur);
            if (pPr != null) merged.putAll(DocxReader.paraProps(pPr));
            if (WordFormat.flag(merged, WordFormat.BIDI)) {
                insertInOrder(propsOf(p, false), element("bidi"), PPR_ORDER);
            }
        }
    }

    /**
     * Makes sure the styles part has the heading style: one of the built-in heading styles, with its size and bold.
     * A file without a styles part gets one, with its relationship and content type. A style that is already there is
     * left as it is.
     */
    private void ensureHeadingStyle(String id) throws EditException {
        int level;
        switch (id) {
            case "Heading1": level = 1; break;
            case "Heading2": level = 2; break;
            case "Heading3": level = 3; break;
            case "Heading4": level = 4; break;
            default: throw new EditException(MSG_STYLE_HERE);
        }
        try {
            byte[] b = parts.get(STYLES_PART);
            Document d;
            if (b == null) {
                d = DocxReader.parseXml(bytesOf("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                        + "<w:styles xmlns:w=\"" + W_NS + "\"/>"));
                Document rels = relsDoc();
                addRelationship(rels, STYLES_REL, "styles.xml");
                parts.put(REL_PART, serializeXml(rels));
                addOverride(STYLES_PART, STYLES_CT);
                names.add(STYLES_PART);
            } else {
                d = DocxReader.parseXml(b);
            }
            for (Element s : childrenNamed(d.getDocumentElement(), "style")) {
                if (id.equals(s.getAttributeNS(W_NS, "styleId"))) {
                    parts.put(STYLES_PART, serializeXml(d));
                    return;
                }
            }
            int[] halfPt = {0, 32, 28, 24, 22};
            String xml = "<w:style xmlns:w=\"" + W_NS + "\" w:type=\"paragraph\" w:styleId=\"" + id + "\">"
                    + "<w:name w:val=\"heading " + level + "\"/><w:basedOn w:val=\"Normal\"/><w:next w:val=\"Normal\"/>"
                    + "<w:uiPriority w:val=\"9\"/><w:qFormat/>"
                    + "<w:pPr><w:keepNext/><w:spacing w:before=\"240\" w:after=\"80\"/><w:outlineLvl w:val=\"" + (level - 1)
                    + "\"/></w:pPr>"
                    + "<w:rPr><w:b/><w:sz w:val=\"" + halfPt[level] + "\"/><w:szCs w:val=\"" + halfPt[level] + "\"/></w:rPr>"
                    + "</w:style>";
            Element style = DocxReader.parseXml(bytesOf(xml)).getDocumentElement();
            d.getDocumentElement().appendChild(d.importNode(style, true));
            parts.put(STYLES_PART, serializeXml(d));
        } catch (IOException e) {
            throw new EditException(MSG_STYLE_HERE);
        }
    }

    /** Sets the bullet, hollow bullet, numbered or no list of the paragraph or cell at (block, row, col). */
    public void setList(int block, int row, int col, String kind) throws EditException {
        setListOf(paragraphsOf(block, row, col), kind);
    }

    /** Sets the list of every paragraph in the body, as setList does for one paragraph. One undo step. */
    public void setListAll(String kind) throws EditException {
        setListOf(allParagraphs(), kind);
    }

    /** The kind is "bullet", "hollow", "decimal" or "none". A list gets its own numbering, so its numbers start at one. */
    private void setListOf(List<Element> ps, String kind) throws EditException {
        if (ps.isEmpty()) throw new EditException(MSG_NO_EDIT_HERE);
        String numId = null;
        if (!"none".equals(kind)) {
            try {
                numId = newNumbering(kind);
            } catch (IOException e) {
                throw new EditException(MSG_NO_EDIT_HERE);
            }
        }
        List<List<Node>> before = snapshot(ps);
        for (Element p : ps) {
            Element pPr = propsOf(p, false);
            removeChildrenNamed(pPr, "numPr");
            if (numId == null) continue;
            Element numPr = element("numPr");
            Element ilvl = element("ilvl");
            ilvl.setAttributeNS(W_NS, prefix + ":val", "0");
            numPr.appendChild(ilvl);
            Element num = element("numId");
            num.setAttributeNS(W_NS, prefix + ":val", numId);
            numPr.appendChild(num);
            insertInOrder(pPr, numPr, PPR_ORDER);
        }
        push(() -> restore(ps, before));
        rebuildBlocks();
    }

    /** Adds one bullet or numbered definition to the numbering part, made when the file has none, and returns its number id. */
    private String newNumbering(String kind) throws IOException {
        byte[] b = parts.get(NUM_PART);
        Document d;
        if (b == null) {
            d = DocxReader.parseXml(bytesOf("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                    + "<w:numbering xmlns:w=\"" + W_NS + "\"/>"));
            Document rels = relsDoc();
            addRelationship(rels, NUM_REL, "numbering.xml");
            parts.put(REL_PART, serializeXml(rels));
            addOverride(NUM_PART, NUM_CT);
            names.add(NUM_PART);
        } else {
            d = DocxReader.parseXml(b);
        }
        Element root = d.getDocumentElement();
        int absId = 0;
        int numId = 0;
        for (Element a : childrenNamed(root, "abstractNum")) absId = Math.max(absId, intAttr(a, "abstractNumId", 0));
        Element firstNum = null;
        for (Element n : childrenNamed(root, "num")) {
            numId = Math.max(numId, intAttr(n, "numId", 0));
            if (firstNum == null) firstNum = n;
        }
        absId++;
        numId++;
        boolean decimal = "decimal".equals(kind);
        String text = decimal ? "%1." : "hollow".equals(kind) ? "o" : "•";
        String font = "hollow".equals(kind)
                ? "<w:rPr><w:rFonts w:ascii=\"Courier New\" w:hAnsi=\"Courier New\" w:cs=\"Courier New\"/></w:rPr>" : "";
        String abs = "<w:abstractNum xmlns:w=\"" + W_NS + "\" w:abstractNumId=\"" + absId + "\">"
                + "<w:multiLevelType w:val=\"singleLevel\"/><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/>"
                + "<w:numFmt w:val=\"" + (decimal ? "decimal" : "bullet") + "\"/>"
                + "<w:lvlText w:val=\"" + text + "\"/><w:lvlJc w:val=\"left\"/>"
                + "<w:pPr><w:ind w:left=\"720\" w:hanging=\"360\"/></w:pPr>" + font + "</w:lvl></w:abstractNum>";
        String num = "<w:num xmlns:w=\"" + W_NS + "\" w:numId=\"" + numId + "\"><w:abstractNumId w:val=\"" + absId
                + "\"/></w:num>";
        Element absEl = DocxReader.parseXml(bytesOf(abs)).getDocumentElement();
        Element numEl = DocxReader.parseXml(bytesOf(num)).getDocumentElement();
        root.insertBefore(d.importNode(absEl, true), firstNum);
        root.appendChild(d.importNode(numEl, true));
        parts.put(NUM_PART, serializeXml(d));
        return String.valueOf(numId);
    }

    /** Moves the paragraph or cell at (block, row, col) one indent step in (positive) or out (negative). One undo step. */
    public void changeIndent(int block, int row, int col, boolean in) throws EditException {
        indentOf(paragraphsOf(block, row, col), in);
    }

    /** Moves every paragraph of the body one indent step, as changeIndent does for one paragraph. */
    public void changeIndentAll(boolean in) throws EditException {
        indentOf(allParagraphs(), in);
    }

    private void indentOf(List<Element> ps, boolean in) throws EditException {
        if (ps.isEmpty()) throw new EditException(MSG_NO_EDIT_HERE);
        List<List<Node>> before = snapshot(ps);
        int step = in ? INDENT_STEP_TWIPS : -INDENT_STEP_TWIPS;
        for (Element p : ps) {
            Element pPr = propsOf(p, false);
            Element ind = childNamedIn(pPr, "ind");
            int left = ind == null ? 0 : intAttr(ind, "left", 0);
            int hanging = ind == null ? -1 : intAttr(ind, "hanging", -1);
            int next = Math.max(0, Math.min(MAX_INDENT_TWIPS, left + step));
            removeChildrenNamed(pPr, "ind");
            if (next == 0 && hanging < 0) continue;
            Element el = element("ind");
            el.setAttributeNS(W_NS, prefix + ":left", String.valueOf(next));
            if (hanging >= 0) el.setAttributeNS(W_NS, prefix + ":hanging", String.valueOf(hanging));
            insertInOrder(pPr, el, PPR_ORDER);
        }
        push(() -> restore(ps, before));
        rebuildBlocks();
    }

    // ---- Helpers -----------------------------------------------------------------------------------------

    private Element block(int i) throws EditException {
        if (i < 0 || i >= blocks.size()) throw new EditException(MSG_NO_EDIT_HERE);
        return blocks.get(i);
    }

    private Element paragraph(int i) throws EditException {
        Element e = block(i);
        if ("tbl".equals(e.getLocalName())) throw new EditException(MSG_NO_EDIT_HERE);
        return e;
    }

    private Element table(int i) throws EditException {
        Element e = block(i);
        if (!"tbl".equals(e.getLocalName())) throw new EditException(MSG_NO_EDIT_HERE);
        return e;
    }

    private static Element row(Element tbl, int r) throws EditException {
        List<Element> rows = childrenNamed(tbl, "tr");
        if (r < 0 || r >= rows.size()) throw new EditException(MSG_NO_EDIT_HERE);
        return rows.get(r);
    }

    private Element cell(int t, int r, int c) throws EditException {
        List<Element> cells = childrenNamed(row(table(t), r), "tc");
        if (c < 0 || c >= cells.size()) throw new EditException(MSG_NO_EDIT_HERE);
        return cells.get(c);
    }

    /** Puts the paragraph properties, then the first-run properties and the text, into an empty paragraph. */
    private void fillParagraph(Element target, Element pPr, Element rPr, String text) {
        if (pPr != null) target.appendChild(pPr.cloneNode(true));
        if (text.isEmpty()) return;
        Element run = element("r");
        if (rPr != null) run.appendChild(rPr.cloneNode(true));
        StringBuilder buf = new StringBuilder();
        for (int k = 0; k < text.length(); k++) {
            char ch = text.charAt(k);
            if (ch == '\t' || ch == '\n') {
                flushText(run, buf);
                run.appendChild(element(ch == '\t' ? "tab" : "br"));
            } else {
                buf.append(ch);
            }
        }
        flushText(run, buf);
        target.appendChild(run);
    }

    private void flushText(Element run, StringBuilder buf) {
        if (buf.length() == 0) return;
        String s = buf.toString();
        buf.setLength(0);
        Element t = element("t");
        t.setTextContent(s);
        if (s.charAt(0) == ' ' || s.charAt(s.length() - 1) == ' ') {
            t.setAttributeNS(XML_NS, "xml:space", "preserve");
        }
        run.appendChild(t);
    }

    /** An empty cell keeps its cell properties and gets one empty paragraph with the first paragraph's style. */
    private void resetCell(Element tc) {
        Element firstP = childNamedIn(tc, "p");
        Element pPr = firstP == null ? null : childNamedIn(firstP, "pPr");
        Element tcPr = childNamedIn(tc, "tcPr");
        takeChildren(tc);
        if (tcPr != null) tc.appendChild(tcPr);
        Element np = element("p");
        fillParagraph(np, pPr, null, "");
        tc.appendChild(np);
    }

    private Element element(String local) {
        return doc.createElementNS(W_NS, prefix + ":" + local);
    }

    private void push(Runnable undo) {
        // A new change is a new branch: what was taken back can no longer be put back.
        redoBodies.clear();
        undoSteps.addLast(undo);
        pushes++;
        while (undoSteps.size() > UNDO_LIMIT) undoSteps.pollFirst();
    }

    /** The plain sentence for an element whose content a text edit would lose, or null when it can be edited. */
    private static String blockedIn(Element e) {
        for (Element c : DocxTree.children(e)) {
            String n = c.getLocalName();
            if ("drawing".equals(n) || "pict".equals(n) || "object".equals(n)) return MSG_PICTURE;
            if (SPECIAL.contains(n)) return MSG_SPECIAL;
            String inner = blockedIn(c);
            if (inner != null) return inner;
        }
        return null;
    }

    private static boolean containsNamed(Element e, String local) {
        for (Element c : DocxTree.children(e)) {
            if (local.equals(c.getLocalName()) || containsNamed(c, local)) return true;
        }
        return false;
    }

    private static Element firstRunPr(Element p) {
        for (Element c : DocxTree.children(p)) {
            if ("r".equals(c.getLocalName())) return childNamedIn(c, "rPr");
        }
        return null;
    }

    private static List<Node> takeChildren(Element e) {
        List<Node> out = new ArrayList<>();
        while (e.getFirstChild() != null) out.add(e.removeChild(e.getFirstChild()));
        return out;
    }

    private static void putChildren(Element e, List<Node> nodes) {
        for (Node n : nodes) e.appendChild(n);
    }

    private static void removeChildrenNamed(Element e, String local) {
        for (Element c : childrenNamed(e, local)) e.removeChild(c);
    }

    static String textOf(Node container) {
        return textOf(container, Collections.<String, String>emptyMap(), Collections.<String, String>emptyMap(),
                Collections.<String, String>emptyMap());
    }

    /** The text with the note reference marks showing their number, as the reader and Word show them. */
    static String textOf(Node container, Map<String, String> footLabels, Map<String, String> endLabels,
            Map<String, String> commentLabels) {
        StringBuilder sb = new StringBuilder();
        appendText(container, sb, footLabels, endLabels, commentLabels);
        return sb.toString();
    }

    private static void appendText(Node container, StringBuilder sb) {
        appendText(container, sb, Collections.<String, String>emptyMap(), Collections.<String, String>emptyMap(),
                Collections.<String, String>emptyMap());
    }

    private static void appendText(Node container, StringBuilder sb, Map<String, String> footLabels,
            Map<String, String> endLabels, Map<String, String> commentLabels) {
        for (Node c = container.getFirstChild(); c != null; c = c.getNextSibling()) {
            if (!(c instanceof Element)) continue;
            Element e = (Element) c;
            String n = e.getLocalName();
            if (n == null) continue;
            switch (n) {
                case "pPr":
                case "rPr":
                case "sdtPr":
                case "tblPr":
                case "trPr":
                case "tcPr":
                case "sectPr":
                case "instrText":
                case "drawing":
                case "pict":
                case "object":
                    break;
                case "t":
                    sb.append(e.getTextContent());
                    break;
                case "delText":
                    sb.append(e.getTextContent());
                    break;
                case "tab":
                    sb.append('\t');
                    break;
                case "br":
                case "cr":
                    sb.append('\n');
                    break;
                case "noBreakHyphen":
                    sb.append('-');
                    break;
                case "footnoteReference": {
                    String label = footLabels.get(e.getAttributeNS(W_NS, "id"));
                    if (label != null) sb.append(label);
                    break;
                }
                case "endnoteReference": {
                    String label = endLabels.get(e.getAttributeNS(W_NS, "id"));
                    if (label != null) sb.append(label);
                    break;
                }
                case "commentReference": {
                    String label = commentLabels.get(e.getAttributeNS(W_NS, "id"));
                    if (label != null) sb.append('[' + label + ']');
                    break;
                }
                default:
                    appendText(e, sb, footLabels, endLabels, commentLabels);
                    break;
            }
        }
    }

    /** Drops the characters XML 1.0 cannot hold and turns carriage returns into line breaks. */
    static String sanitize(String text) {
        String s = text.replace("\r\n", "\n").replace('\r', '\n');
        StringBuilder sb = new StringBuilder(s.length());
        for (int i = 0; i < s.length(); i++) {
            char ch = s.charAt(i);
            if (ch == '\n' || ch == '\t') {
                sb.append(ch);
            } else if (Character.isHighSurrogate(ch) && i + 1 < s.length() && Character.isLowSurrogate(s.charAt(i + 1))) {
                sb.append(ch).append(s.charAt(i + 1));
                i++;
            } else if (ch >= 0x20 && !Character.isSurrogate(ch) && ch != 0xFFFE && ch != 0xFFFF) {
                sb.append(ch);
            }
        }
        return sb.toString();
    }

    private static List<Element> childrenNamed(Element e, String local) {
        List<Element> out = new ArrayList<>();
        for (Element c : DocxTree.children(e)) {
            if (local.equals(c.getLocalName())) out.add(c);
        }
        return out;
    }

    private static Element childNamedIn(Element e, String local) {
        for (Element c : DocxTree.children(e)) {
            if (local.equals(c.getLocalName())) return c;
        }
        return null;
    }
}
