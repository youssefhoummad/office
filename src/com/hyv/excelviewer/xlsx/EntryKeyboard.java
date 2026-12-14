package com.hyv.excelviewer.xlsx;

/**
 * Which keyboard the value bar should use for the selected cell: the number keyboard for numeric
 * cells, the normal text keyboard for everything else. Pure Java: no Android classes, so it can be
 * unit-tested on a normal JVM.
 */
public final class EntryKeyboard {
    /** Keyboard kinds for the value bar. */
    public static final int TEXT = 0, NUMBER = 1, DATE = 2;

    private EntryKeyboard() {}

    /**
     * The keyboard kind for a cell: DATE for a date cell (typed or still empty with a date format), NUMBER for
     * the other numeric cells, TEXT for everything else. Date cells get their own kind so the keyboard can offer
     * the date separator where the phone's keyboard has one.
     */
    public static int kind(int cellType, String numFmtCode) {
        if (cellType == Workbook.T_NUM || cellType == Workbook.T_EMPTY) {
            if (CellFormat.isDateCode(numFmtCode == null ? "" : numFmtCode.trim())
                    && (cellType == Workbook.T_NUM || numericFormat(numFmtCode))) return DATE;
        }
        return numeric(cellType, numFmtCode) ? NUMBER : TEXT;
    }

    /**
     * True when the value bar should show the number keyboard.
     * A cell that holds a number uses it. An empty cell uses it when its format is a number, currency,
     * percent or date format. A cell that holds text, a boolean or an error, or whose format is Text (@)
     * or General, keeps the normal keyboard.
     */
    public static boolean numeric(int cellType, String numFmtCode) {
        if (cellType == Workbook.T_NUM) return true;
        if (cellType == Workbook.T_EMPTY) return numericFormat(numFmtCode);
        return false;
    }

    /** True when a format code shows a number, a currency, a percent or a date. */
    static boolean numericFormat(String code) {
        if (code == null) return false;
        String c = code.trim();
        if (c.isEmpty() || "General".equalsIgnoreCase(c) || "@".equals(c)) return false;
        if (CellFormat.isDateCode(c)) return true;
        for (int i = 0; i < c.length(); i++) {
            char ch = c.charAt(i);
            if (ch == '0' || ch == '#' || ch == '?' || ch == '%') return true;
        }
        return false;
    }
}
