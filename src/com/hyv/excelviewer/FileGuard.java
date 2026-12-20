package com.hyv.excelviewer;

/** The checks a reader makes on the bytes it was handed before it parses them. */
public final class FileGuard {

    /** The first bytes of every OLE (pre-2007 Office) container. */
    private static final byte[] OLE_MAGIC = {(byte) 0xD0, (byte) 0xCF, 0x11, (byte) 0xE0, (byte) 0xA1, (byte) 0xB1, 0x1A,
            (byte) 0xE1};

    private FileGuard() {
    }

    /** True when the file is an old-style OLE container, which this app cannot read. */
    public static boolean isOle(byte[] data) {
        if (data.length < OLE_MAGIC.length) return false;
        for (int i = 0; i < OLE_MAGIC.length; i++) {
            if (data[i] != OLE_MAGIC[i]) return false;
        }
        return true;
    }

    /** True when an XML part declares a document type or an entity: a part that can be made to read the disk. */
    public static boolean declaresDtd(String text) {
        return text.contains("<!DOCTYPE") || text.contains("<!ENTITY");
    }

    /** The same check on raw bytes, in the three encodings an XML part can arrive in. */
    public static boolean declaresDtdAnyEncoding(byte[] b) {
        if (b == null) return false;
        return declaresDtd(new String(b, java.nio.charset.StandardCharsets.UTF_8))
                || declaresDtd(new String(b, java.nio.charset.StandardCharsets.UTF_16LE))
                || declaresDtd(new String(b, java.nio.charset.StandardCharsets.UTF_16BE));
    }
}
