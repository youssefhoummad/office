package com.hyv.excelviewer;

/** One colour calculation, shared by the two readers that turn an HSL colour into RGB. */
public final class Colours {

    private Colours() {
    }

    /** One channel of an HSL colour: the standard hue-to-rgb step, the same in every reader. */
    public static double hue(double p, double q, double t) {
        if (t < 0) t += 1;
        if (t > 1) t -= 1;
        if (t < 1.0 / 6) return p + (q - p) * 6 * t;
        if (t < 0.5) return q;
        if (t < 2.0 / 3) return p + (q - p) * (2.0 / 3 - t) * 6;
        return p;
    }
}
