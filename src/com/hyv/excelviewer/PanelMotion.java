package com.hyv.excelviewer;

import android.animation.ValueAnimator;
import android.content.Context;
import android.view.MotionEvent;
import android.view.View;
import android.view.animation.Animation;
import android.view.animation.AnimationUtils;
import android.view.animation.DecelerateInterpolator;
import android.view.animation.TranslateAnimation;
import android.widget.FrameLayout;

/** Swaps panes below a fixed tab strip. The panel, its chrome, and its window never move. */
final class PanelMotion extends FrameLayout {
    private static final long DURATION_MS = 180;
    private static final int DISTANCE_DP = 32;
    private View current;

    PanelMotion(Context context) {
        super(context);
        setClipChildren(true);
    }

    void show(View next, int side) {
        View outgoing = current;
        // A quick second tap replaces the older outgoing pane rather than piling panes up.
        for (int i = getChildCount() - 1; i >= 0; i--) {
            View child = getChildAt(i);
            child.clearAnimation();
            if (child != outgoing) removeViewAt(i);
        }
        current = next;
        if (next == null || outgoing == null || side == 0 || !ValueAnimator.areAnimatorsEnabled()) {
            removeAllViews();
            if (next != null) addPane(next);
            return;
        }
        addPane(next);
        outgoing.setImportantForAccessibility(View.IMPORTANT_FOR_ACCESSIBILITY_NO_HIDE_DESCENDANTS);
        int distance = Integer.signum(side) * Math.round(DISTANCE_DP * getResources().getDisplayMetrics().density);
        long start = AnimationUtils.currentAnimationTimeMillis();
        TranslateAnimation exit = slide(0, -distance);
        exit.setFillAfter(true);
        exit.setAnimationListener(new Animation.AnimationListener() {
            @Override public void onAnimationStart(Animation animation) { }
            @Override public void onAnimationRepeat(Animation animation) { }
            @Override public void onAnimationEnd(Animation animation) {
                post(() -> {
                    if (outgoing != current && outgoing.getParent() == PanelMotion.this) {
                        outgoing.clearAnimation();
                        removeView(outgoing);
                    }
                });
            }
        });
        outgoing.startAnimation(exit);
        TranslateAnimation entry = slide(distance, 0);
        next.startAnimation(entry);
        exit.setStartTime(start);
        entry.setStartTime(start);
    }

    @Override public boolean dispatchTouchEvent(MotionEvent event) {
        // The tabs are outside this host and stay tappable; neither moving pane accepts a stray tap.
        return getChildCount() > 1 || super.dispatchTouchEvent(event);
    }

    private void addPane(View pane) {
        addView(pane, new LayoutParams(LayoutParams.MATCH_PARENT, LayoutParams.MATCH_PARENT));
    }

    private static TranslateAnimation slide(float from, float to) {
        TranslateAnimation move = new TranslateAnimation(from, to, 0, 0);
        move.setDuration(DURATION_MS);
        move.setInterpolator(new DecelerateInterpolator());
        return move;
    }
}
