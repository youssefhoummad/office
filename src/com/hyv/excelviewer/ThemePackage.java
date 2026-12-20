package com.hyv.excelviewer;

import org.w3c.dom.Document;
import org.w3c.dom.Element;
import org.w3c.dom.Node;
import org.w3c.dom.NodeList;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;

import javax.xml.parsers.DocumentBuilder;
import javax.xml.parsers.DocumentBuilderFactory;

/**
 * A theme package (.thmx): the colours and the four font slots of the theme part inside the zip. A theme package is a
 * package like any other, so it is read from its own part rather than handed to a workbook or a deck reader.
 */
public final class ThemePackage {

    /** The twelve colour slots, in the order a theme writes them. */
    public static final String[] SLOTS = {
            "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
            "hlink", "folHlink" };

    /** The theme's name, as the theme part writes it. */
    public String name = "";
    /** One ARGB colour per slot in SLOTS, or 0 when the theme leaves that slot out. */
    public final int[] colours = new int[SLOTS.length];
    /** The four font slots: major latin, major complex script, minor latin, minor complex script. */
    public String majorLatin, majorCs, minorLatin, minorCs;

    private ThemePackage() {
    }

    /** Whether the bytes are a theme package: a zip that carries a theme part at the package root. */
    public static boolean isTheme(byte[] data) {
        return themePart(data) != null;
    }

    /**
     * Whether a file is a theme package: its own name says so, or its bytes carry the theme part where a .thmx keeps
     * it. A deck, a document and a workbook all carry a theme of their own deeper in the package, and none of those
     * may be taken for a theme package.
     */
    public static boolean isThemePackage(String fileName, byte[] data) {
        // The content decides, whatever the name says. A deck renamed to .thmx is still a deck and goes to its slides,
        // and a theme package whose name lost its ending is still a theme package.
        return isTheme(data);
    }

    /** Reads the theme inside the package, or null when there is none. */
    public static ThemePackage read(byte[] data) {
        byte[] part = themePart(data);
        if (part == null) return null;
        try {
            ThemePackage theme = new ThemePackage();
            Document doc = parse(part);
            Element root = doc == null ? null : doc.getDocumentElement();
            if (root == null) return null;
            theme.name = root.getAttribute("name");
            Element scheme = first(root, "clrScheme");
            if (scheme != null) {
                for (int i = 0; i < SLOTS.length; i++) {
                    Element slot = first(scheme, SLOTS[i]);
                    if (slot == null) continue;
                    Element value = firstChildElement(slot);
                    if (value == null) continue;
                    String kind = value.getNodeName();
                    int colon = kind.indexOf(':');
                    if (colon >= 0) kind = kind.substring(colon + 1);
                    String hex = "sysClr".equals(kind) ? value.getAttribute("lastClr") : value.getAttribute("val");
                    theme.colours[i] = argb(hex);
                }
            }
            Element fonts = first(root, "fontScheme");
            if (fonts != null) {
                Element major = first(fonts, "majorFont"), minor = first(fonts, "minorFont");
                theme.majorLatin = face(major, "latin");
                theme.majorCs = face(major, "cs");
                theme.minorLatin = face(minor, "latin");
                theme.minorCs = face(minor, "cs");
            }
            return theme;
        } catch (Exception e) {
            return null;
        }
    }

    /**
     * The theme part of a theme package. A .thmx keeps it at the package root, under theme/theme/theme1.xml, while a
     * deck, a document and a workbook each keep their own theme inside ppt/, word/ or xl/. Only the root path counts
     * here: matching any theme1.xml made every document look like a theme package, and the preview then claimed files
     * it had no business opening.
     */
    private static byte[] themePart(byte[] data) {
        if (data == null || data.length < 4) return null;
        try (ZipInputStream zin = new ZipInputStream(new ByteArrayInputStream(data))) {
            ZipEntry entry;
            while ((entry = zin.getNextEntry()) != null) {
                String entryName = entry.getName();
                if (entry.isDirectory() || entryName == null) continue;
                String clean = entryName.startsWith("/") ? entryName.substring(1) : entryName;
                if (!"theme/theme/theme1.xml".equals(clean)) continue;
                ByteArrayOutputStream out = new ByteArrayOutputStream();
                byte[] buffer = new byte[8192];
                int read;
                while ((read = zin.read(buffer)) > 0) {
                    // A theme part is small: anything past 16 MB is not one.
                    if (out.size() + read > 16 * 1024 * 1024) return null;
                    out.write(buffer, 0, read);
                }
                return out.toByteArray();
            }
        } catch (IOException ignored) {
            return null;
        }
        return null;
    }

    private static Document parse(byte[] xml) {
        try {
            if (xml == null || com.hyv.excelviewer.FileGuard.declaresDtdAnyEncoding(xml)) return null;
            DocumentBuilderFactory factory = DocumentBuilderFactory.newInstance();
            factory.setNamespaceAware(false);
            factory.setExpandEntityReferences(false);
            DocumentBuilder builder = factory.newDocumentBuilder();
            return builder.parse(new ByteArrayInputStream(xml));
        } catch (Exception e) {
            return null;
        }
    }

    /** The first element with this name under the parent. The parts are read without namespace awareness, so the name
     *  carries its prefix and is compared without it. */
    private static Element first(Element parent, String local) {
        if (parent == null) return null;
        NodeList all = parent.getElementsByTagName("*");
        for (int i = 0; i < all.getLength(); i++) {
            Node node = all.item(i);
            if (!(node instanceof Element)) continue;
            String name = node.getNodeName();
            int colon = name.indexOf(':');
            if (colon >= 0) name = name.substring(colon + 1);
            if (local.equals(name)) return (Element) node;
        }
        return null;
    }

    private static Element firstChildElement(Element parent) {
        NodeList kids = parent.getChildNodes();
        for (int i = 0; i < kids.getLength(); i++) {
            Node node = kids.item(i);
            if (node instanceof Element) return (Element) node;
        }
        return null;
    }

    private static String face(Element set, String slot) {
        Element face = first(set, slot);
        if (face == null) return null;
        String name = face.getAttribute("typeface");
        return name == null || name.isEmpty() ? null : name;
    }

    private static int argb(String hex) {
        if (hex == null) return 0;
        String clean = hex.trim();
        if (clean.length() != 6) return 0;
        try {
            return 0xFF000000 | Integer.parseInt(clean, 16);
        } catch (NumberFormatException e) {
            return 0;
        }
    }

    /** The slots that carry a colour, with their names, in theme order. */
    public List<String> filledSlots() {
        List<String> out = new ArrayList<>();
        for (int i = 0; i < SLOTS.length; i++) if (colours[i] != 0) out.add(SLOTS[i]);
        return out;
    }
}
