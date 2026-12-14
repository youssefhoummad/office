package com.hyv.excelviewer.xlsx;

import com.hyv.excelviewer.chart.ChartReader;

import java.util.ArrayList;
import java.util.List;

/**
 * The cells a chart's formula names, read straight from the workbook. A chart part written by Excel carries a copy of
 * its values beside the formula; a part written by another tool may carry only the formula, and then the numbers have
 * to come from the sheet itself, which is what this reads.
 */
public final class SheetValues implements ChartReader.Values {

    private final Workbook wb;

    public SheetValues(Workbook wb) {
        this.wb = wb;
    }

    @Override
    public float[] numbers(String formula) {
        List<Workbook.Cell> cells = cells(formula);
        float[] out = new float[cells.size()];
        for (int i = 0; i < out.length; i++) {
            Workbook.Cell cell = cells.get(i);
            if (cell == null) continue;
            if (cell.type == Workbook.T_NUM) {
                out[i] = (float) cell.num;
            } else if (cell.type == Workbook.T_STR && cell.text != null) {
                try {
                    out[i] = Float.parseFloat(cell.text.trim());
                } catch (NumberFormatException notANumber) {
                    out[i] = 0f;
                }
            }
        }
        return out;
    }

    @Override
    public String[] strings(String formula) {
        List<Workbook.Cell> cells = cells(formula);
        String[] out = new String[cells.size()];
        for (int i = 0; i < out.length; i++) {
            Workbook.Cell cell = cells.get(i);
            if (cell == null) {
                out[i] = "";
            } else if (cell.type == Workbook.T_STR) {
                out[i] = cell.text == null ? "" : cell.text;
            } else if (cell.type == Workbook.T_NUM) {
                double value = cell.num;
                out[i] = Math.abs(value - Math.rint(value)) < 0.000001
                        ? String.valueOf((long) value) : String.valueOf(value);
            } else {
                out[i] = "";
            }
        }
        return out;
    }

    /** The cells one formula names, in the order a chart plots them; empty when the formula names no range here. */
    private List<Workbook.Cell> cells(String formula) {
        List<Workbook.Cell> out = new ArrayList<>();
        if (formula == null || wb == null) return out;
        String ref = formula.trim();
        if (ref.startsWith("=")) ref = ref.substring(1).trim();
        int bang = ref.lastIndexOf('!');
        if (bang < 0) return out;
        String sheetName = unquote(ref.substring(0, bang).trim());
        String range = ref.substring(bang + 1).trim().replace("$", "");
        Workbook.Sheet sheet = sheet(sheetName);
        if (sheet == null) return out;
        int[] from = address(range.contains(":") ? range.substring(0, range.indexOf(':')) : range);
        int[] to = address(range.contains(":") ? range.substring(range.indexOf(':') + 1) : range);
        if (from == null || to == null) return out;
        int r1 = Math.min(from[0], to[0]), r2 = Math.max(from[0], to[0]);
        int c1 = Math.min(from[1], to[1]), c2 = Math.max(from[1], to[1]);
        if (r2 - r1 > 5000 || c2 - c1 > 5000) return out;
        for (int r = r1; r <= r2; r++) {
            for (int c = c1; c <= c2; c++) {
                if (r < 0 || c < 0) continue;
                out.add(sheet.cell(r, c));
            }
        }
        return out;
    }

    private Workbook.Sheet sheet(String name) {
        for (Workbook.Sheet s : wb.sheets) {
            if (s.name != null && s.name.equalsIgnoreCase(name)) return s;
        }
        for (Workbook.Sheet s : wb.hiddenSheets) {
            if (s.name != null && s.name.equalsIgnoreCase(name)) return s;
        }
        return null;
    }

    private static String unquote(String name) {
        if (name.length() >= 2 && name.startsWith("'") && name.endsWith("'")) {
            return name.substring(1, name.length() - 1).replace("''", "'");
        }
        return name;
    }

    /** A cell address as a row and a column, both counted from zero; null when it is not an address. */
    private static int[] address(String ref) {
        int col = 0, i = 0;
        while (i < ref.length() && Character.isLetter(ref.charAt(i))) {
            col = col * 26 + (Character.toUpperCase(ref.charAt(i)) - 'A' + 1);
            i++;
        }
        if (i == 0 || i >= ref.length()) return null;
        try {
            int row = Integer.parseInt(ref.substring(i).trim());
            if (row < 1 || col < 1) return null;
            return new int[] {row - 1, col - 1};
        } catch (NumberFormatException notAnAddress) {
            return null;
        }
    }
}
