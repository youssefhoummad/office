package com.hyv.excelviewer;

import android.content.Context;
import android.os.Build;
import java.io.File;
import java.io.FileOutputStream;
import java.io.OutputStreamWriter;
import java.io.Writer;
import java.text.SimpleDateFormat;
import java.util.Date;
import java.util.Locale;

/**
 * Keeps the last crash where the app can show it. A default uncaught exception handler writes the stack trace, the
 * phone and the app's own state to a file, then hands the exception to the handler that was there before, so the
 * system dialog still appears. The next launch reads the file, shows it in a scrollable dialog that can be copied, and
 * clears it, so one crash is reported once.
 */
public final class CrashLog {
    /** Where the last crash is kept, in the app's own external files folder when there is one. */
    public static final String FILE_NAME = "last-crash.txt";

    private CrashLog() {
    }

    /** The file the crash is written to. */
    public static File file(Context ctx) {
        // Internal storage first: the crash file carries the document name and the state the app was in, and external
        // files are readable by other apps on older phones.
        File dir = null;
        try {
            dir = ctx.getFilesDir();
        } catch (Throwable ignored) {
        }
        if (dir == null) {
            try {
                dir = ctx.getExternalFilesDir(null);
            } catch (Throwable ignored) {
            }
        }
        // The file written before this moved to internal storage is still on shared storage: delete it once.
        try {
            File legacy = ctx.getExternalFilesDir(null);
            if (legacy != null) {
                File old = new File(legacy, FILE_NAME);
                if (old.isFile()) old.delete();
            }
        } catch (Throwable ignored) {
        }
        return dir == null ? null : new File(dir, FILE_NAME);
    }

    /**
     * Installs the handler. The supplier is read while the crash is being written, so it can report the state the app
     * was in: the zoom, the page and the layer, which is what tells us what the gesture was doing.
     */
    public static void install(final Context ctx, final State state) {
        final Thread.UncaughtExceptionHandler previous = Thread.getDefaultUncaughtExceptionHandler();
        Thread.setDefaultUncaughtExceptionHandler(new Thread.UncaughtExceptionHandler() {
            @Override
            public void uncaughtException(Thread t, Throwable e) {
                try {
                    write(ctx, t, e, state == null ? "" : state.describe());
                } catch (Throwable ignored) {
                    // Nothing more can be done here; the previous handler still runs below.
                }
                if (previous != null) previous.uncaughtException(t, e);
            }
        });
    }

    /** What the app was doing, as one block of text. */
    public interface State {
        String describe();
    }

    /** The app's version, read from the package, so the report does not depend on generated code. */
    private static String version(Context ctx) {
        try {
            return ctx.getPackageManager().getPackageInfo(ctx.getPackageName(), 0).versionName + " (" + ctx.getPackageManager().getPackageInfo(ctx.getPackageName(), 0).versionCode + ")";
        } catch (Throwable ignored) {
            return "?";
        }
    }

    private static void write(Context ctx, Thread t, Throwable e, String appState) {
        File f = file(ctx);
        if (f == null) return;
        StringBuilder sb = new StringBuilder();
        sb.append("time: ").append(new SimpleDateFormat("yyyy-MM-dd HH:mm:ss", Locale.US).format(new Date())).append('\n');
        sb.append("thread: ").append(t == null ? "?" : t.getName()).append('\n');
        sb.append("phone: ").append(Build.MANUFACTURER).append(' ').append(Build.MODEL)
                .append(" / Android ").append(Build.VERSION.RELEASE).append(" (SDK ").append(Build.VERSION.SDK_INT).append(")\n");
        sb.append("app: ").append(version(ctx)).append('\n');
        if (appState != null && !appState.isEmpty()) sb.append("state: ").append(appState).append('\n');
        sb.append("\n");
        java.io.StringWriter sw = new java.io.StringWriter();
        java.io.PrintWriter pw = new java.io.PrintWriter(sw);
        e.printStackTrace(pw);
        pw.flush();
        sb.append(sw.toString());
        FileOutputStream out = null;
        Writer w = null;
        try {
            out = new FileOutputStream(f, false);
            w = new OutputStreamWriter(out, "UTF-8");
            w.write(sb.toString());
            w.flush();
        } catch (Throwable ignored) {
        } finally {
            try {
                if (w != null) w.close();
            } catch (Throwable ignored) {
            }
            try {
                if (out != null) out.close();
            } catch (Throwable ignored) {
            }
        }
    }

    /** The last crash, or null when there is none to show. */
    public static String read(Context ctx) {
        File f = file(ctx);
        if (f == null || !f.isFile()) return null;
        try {
            byte[] buf = new byte[(int) Math.min(f.length(), 262144)];
            java.io.FileInputStream in = new java.io.FileInputStream(f);
            int n = in.read(buf);
            in.close();
            if (n <= 0) return null;
            return new String(buf, 0, n, "UTF-8");
        } catch (Throwable ignored) {
            return null;
        }
    }

    /** Removes the stored crash, so it is shown once. */
    public static void clear(Context ctx) {
        File f = file(ctx);
        if (f != null && f.isFile()) {
            try {
                //noinspection ResultOfMethodCallIgnored
                f.delete();
            } catch (Throwable ignored) {
            }
        }
    }
}
