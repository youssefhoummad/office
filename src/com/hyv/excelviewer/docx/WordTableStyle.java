package com.hyv.excelviewer.docx;

import java.util.Collections;
import java.util.HashMap;
import java.util.Map;

/**
 * The look a table style gives a table: the colour of its grid and the fill of its cells, plus the extra looks the
 * style gives parts of the table (its first row, its last row, its first column, its last column, a band of rows or
 * of columns, and the four corner cells). Word paints a table from its style unless the file writes something on the
 * table or the cell itself, which wins over the style.
 *
 * A part's look keeps only what the style writes for that part: a null fill or border leaves the table's own look
 * standing, as Word does. Pure, so the host tests check the rules without an Android device.
 */
public final class WordTableStyle {
    /** A style that writes nothing: the table keeps whatever the file puts on it. */
    public static final WordTableStyle EMPTY = new WordTableStyle(null, null, false, false, null, 0, 0);

    /** The look of one part of a table: its fill and its grid colour, each six hex digits or null for none. */
    public static final class Look {
        public final String fill;
        public final String border;
        /** True when this part writes table borders at all, even when every one of them is none. */
        public final boolean bordersSet;
        /** True when this part writes table borders and every one of them is none: that part draws no grid. */
        public final boolean bordersNone;

        public Look(String fill, String border, boolean bordersSet, boolean bordersNone) {
            this.fill = fill;
            this.border = border;
            this.bordersSet = bordersSet;
            this.bordersNone = bordersSet && bordersNone;
        }

        static final Look EMPTY = new Look(null, null, false, false);

        /** This look with the parts the stronger look writes laid over it. */
        Look over(Look stronger) {
            if (stronger == null) return this;
            return new Look(stronger.fill != null ? stronger.fill : fill,
                    stronger.border != null ? stronger.border : border,
                    bordersSet || stronger.bordersSet,
                    stronger.bordersSet ? stronger.bordersNone : bordersNone);
        }
    }

    /** The fill of every cell of the table, or null. */
    public final String fill;
    /** The grid colour of the whole table, or null for the default line colour. */
    public final String border;
    /** True when the style writes the table's borders at all. */
    public final boolean bordersSet;
    /** True when the style writes the table's borders and every one of them is none: the table draws no grid. */
    public final boolean bordersNone;
    /** How many rows make one band of rows, 0 when the style does not say. */
    public final int rowBand;
    /** How many columns make one band of columns, 0 when the style does not say. */
    public final int colBand;
    private final Map<String, Look> parts;

    WordTableStyle(String fill, String border, boolean bordersSet, boolean bordersNone, Map<String, Look> parts) {
        this(fill, border, bordersSet, bordersNone, parts, 0, 0);
    }

    WordTableStyle(String fill, String border, boolean bordersSet, boolean bordersNone, Map<String, Look> parts,
            int rowBand, int colBand) {
        this.fill = fill;
        this.border = border;
        this.bordersSet = bordersSet;
        this.bordersNone = bordersSet && bordersNone;
        this.rowBand = rowBand;
        this.colBand = colBand;
        this.parts = parts == null ? Collections.<String, Look>emptyMap()
                : Collections.unmodifiableMap(new HashMap<>(parts));
    }

    /** The look the style gives the part named by a tblStylePr type, or null when it writes none for it. */
    public Look part(String type) {
        return type == null ? null : parts.get(type);
    }

    /** How many rows one band of rows holds, 1 when the style does not say. */
    public int rowsPerBand() {
        return rowBand < 1 ? 1 : rowBand;
    }

    /** How many columns one band of columns holds, 1 when the style does not say. */
    public int colsPerBand() {
        return colBand < 1 ? 1 : colBand;
    }

    /** True when the style writes nothing at all. */
    public boolean isEmpty() {
        return fill == null && border == null && !bordersSet && parts.isEmpty();
    }

    /** This style with the parts a style based on it writes underneath. */
    WordTableStyle over(WordTableStyle base) {
        if (base == null) return this;
        Map<String, Look> merged = new HashMap<>(base.parts);
        for (Map.Entry<String, Look> e : parts.entrySet()) {
            Look under = merged.get(e.getKey());
            merged.put(e.getKey(), under == null ? e.getValue() : under.over(e.getValue()));
        }
        return new WordTableStyle(fill != null ? fill : base.fill,
                border != null ? border : base.border,
                bordersSet || base.bordersSet,
                bordersSet ? bordersNone : base.bordersNone,
                merged,
                rowBand > 0 ? rowBand : base.rowBand,
                colBand > 0 ? colBand : base.colBand);
    }
}
