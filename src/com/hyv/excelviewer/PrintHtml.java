package com.hyv.excelviewer;

import java.util.List;

/**
 * Builds the page that the print action sends to the printer: one table for the sheet, right to left, with the
 * values as the screen shows them. Pure text work, so it can be checked on the host JVM.
 */
public final class PrintHtml {

    private PrintHtml() {}

    /** Escapes the characters that would break the page. */
    public static String escape(String s) {
        if (s == null) return "";
        StringBuilder b = new StringBuilder(s.length());
        for (int i = 0; i < s.length(); i++) {
            char ch = s.charAt(i);
            switch (ch) {
                case '&': b.append("&amp;"); break;
                case '<': b.append("&lt;"); break;
                case '>': b.append("&gt;"); break;
                case '"': b.append("&quot;"); break;
                case '\'': b.append("&#39;"); break;
                default: b.append(ch);
            }
        }
        return b.toString();
    }

    /**
     * The page for one sheet. headers are the column titles; rows hold the cell texts in the same order.
     * An empty cell prints as a blank space so the table keeps its shape.
     */
    public static String page(String title, List<String> headers, List<List<String>> rows) {
        StringBuilder h = new StringBuilder();
        h.append("<!DOCTYPE html><html dir=\"rtl\"><head><meta charset=\"utf-8\"><style>")
         .append("body{font-family:sans-serif;direction:rtl}")
         .append("h3{font-size:14pt}")
         .append("table{border-collapse:collapse;width:100%}")
         .append("td,th{border:1px solid #999;padding:3px 5px;font-size:10pt;text-align:right}")
         .append("th{background:#eee}")
         .append("</style></head><body><h3>").append(escape(title)).append("</h3><table><tr>");
        for (String head : headers) h.append("<th>").append(cell(head)).append("</th>");
        h.append("</tr>");
        for (List<String> row : rows) {
            h.append("<tr>");
            for (String v : row) h.append("<td>").append(cell(v)).append("</td>");
            h.append("</tr>");
        }
        h.append("</table></body></html>");
        return h.toString();
    }

    private static String cell(String v) {
        if (v == null || v.isEmpty()) return "&nbsp;";
        return escape(v);
    }
}
