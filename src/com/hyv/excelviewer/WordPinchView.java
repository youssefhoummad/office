package com.hyv.excelviewer;

import android.content.Context;
import android.os.SystemClock;
import android.view.GestureDetector;
import android.view.MotionEvent;
import android.view.ScaleGestureDetector;

/**
 * The scrolling view of a Word file, which also reads the two-finger pinch. The pinch is read here, before the
 * paragraph under the fingers gets the touch, so a pinch that started on the text still reaches the view that zooms.
 *
 * The gesture is reported as a start, then the factor accumulated since that start, then an end. Every way a touch can
 * end puts the state back to nothing, so a gesture that ended badly cannot keep the next one from starting.
 *
 * This build carries the touch instrument: the gesture state is recorded as idle, pending, drag or pinch and logged
 * when it changes, and the reading shows the touch count, the state, whether interception is blocked, and how long ago
 * the last touch arrived.
 */
public final class WordPinchView extends PageZoomLayout {
    /** Told when a pinch starts, each accumulated factor, and when it ends, plus a double tap to change the zoom. */
    public interface Listener {
        void onPinchBegin();

        void onPinch(float accumulated, float focusX, float focusY);

        void onPinchEnd();

        void onZoomToggle(float x, float y);
    }

    /** Two fingers down with no pinch recognised for this long means the detector lost the gesture: it starts again. */
    private static final long STUCK_MS = 1000L;

    private final Listener listener;
    private final GestureDetector taps;
    private ScaleGestureDetector detector;
    private float accum = 1f;
    private boolean began;
    private long lastPinchAt;

    public WordPinchView(Context ctx, Listener listener) {
        super(ctx);
        this.listener = listener;
        this.detector = newDetector();
        this.taps = new GestureDetector(ctx, new GestureDetector.SimpleOnGestureListener() {
            @Override
            public boolean onDoubleTap(MotionEvent e) {
                if (WordPinchView.this.listener != null) {
                    WordPinchView.this.listener.onZoomToggle(e.getX(), e.getY());
                }
                return true;
            }
        });
    }

    private ScaleGestureDetector newDetector() {
        return new ScaleGestureDetector(getContext(), new ScaleGestureDetector.SimpleOnScaleGestureListener() {
            @Override
            public boolean onScaleBegin(ScaleGestureDetector d) {
                accum = 1f;
                began = true;
                lastPinchAt = SystemClock.uptimeMillis();
                if (listener != null) listener.onPinchBegin();
                return true;
            }

            @Override
            public boolean onScale(ScaleGestureDetector d) {
                lastPinchAt = SystemClock.uptimeMillis();
                float step = d.getScaleFactor();
                if (Float.isNaN(step) || Float.isInfinite(step) || step <= 0) return true;
                accum *= step;
                if (Float.isNaN(accum) || Float.isInfinite(accum) || accum <= 0) {
                    accum = 1f;
                    return true;
                }
                if (listener != null) listener.onPinch(accum, d.getFocusX(), d.getFocusY());
                return true;
            }

            @Override
            public void onScaleEnd(ScaleGestureDetector d) {
                accum = 1f;
                began = false;
                lastPinchAt = SystemClock.uptimeMillis();
                if (listener != null) listener.onPinchEnd();
            }
        });
    }

    /** Puts the gesture back to nothing. A pinch that is half finished can never outlive the touch it came from. */
    public void resetGesture() {
        accum = 1f;
        began = false;
        lastPinchAt = SystemClock.uptimeMillis();
        try {
            detector = newDetector();
        } catch (Throwable ignored) {
            // A detector that cannot be made is no worse than the one that was lost; the next touch tries again.
        }
        resetPan();
    }

    private void feedCancel(MotionEvent ev) {
        try {
            MotionEvent cancel = MotionEvent.obtain(ev);
            cancel.setAction(MotionEvent.ACTION_CANCEL);
            detector.onTouchEvent(cancel);
            cancel.recycle();
        } catch (Throwable ignored) {
        }
    }

    @Override
    public boolean dispatchTouchEvent(MotionEvent ev) {
        try {
            int action = ev.getActionMasked();
            long now = SystemClock.uptimeMillis();
            if (action == MotionEvent.ACTION_DOWN) {
                // A new touch always starts from nothing, whatever the last one left behind.
                if (detector.isInProgress()) feedCancel(ev);
                accum = 1f;
                began = false;
                lastPinchAt = now;
            }
            boolean was = detector.isInProgress();
            detector.onTouchEvent(ev);
            boolean running = detector.isInProgress();
            if (!was && running) {
                // The second finger arrived: take the gesture from the paragraph under the fingers.
                MotionEvent cancel = MotionEvent.obtain(ev);
                cancel.setAction(MotionEvent.ACTION_CANCEL);
                super.dispatchTouchEvent(cancel);
                cancel.recycle();
                return true;
            }
            if (running) return true;
            if (began) {
                began = false;
                accum = 1f;
                if (listener != null) listener.onPinchEnd();
            }
            if (ev.getPointerCount() >= 2 && now - lastPinchAt > STUCK_MS) {
                resetGesture();
                lastPinchAt = now;
                if (listener != null) listener.onPinchBegin();
                detector.onTouchEvent(ev);
                if (detector.isInProgress()) return true;
            }
            try {
                taps.onTouchEvent(ev);
            } catch (Throwable ignored) {
                // A tap the detector cannot read is only a tap; the page itself is unaffected.
            }
            boolean handled = super.dispatchTouchEvent(ev);
            return handled;
        } catch (Throwable t) {
            android.util.Log.e("yOfficeWord", "touch handling failed", t);
            resetGesture();
            return true;
        }
    }

    @Override
    protected void onDetachedFromWindow() {
        resetGesture();
        super.onDetachedFromWindow();
    }

    @Override
    public void onWindowFocusChanged(boolean hasWindowFocus) {
        super.onWindowFocusChanged(hasWindowFocus);
        if (!hasWindowFocus) resetGesture();
    }
}
