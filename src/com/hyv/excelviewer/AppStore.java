package com.hyv.excelviewer;

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;

/**
 * The app's own storage: the copy of a file that is being worked on, written under the app's private files directory.
 *
 * <p>A save goes through a temporary file beside the destination and is moved into place only once it is complete, so a
 * failure can never leave a half-written file where a whole one was. The file the member opened on the phone is never
 * written: only this copy is.
 */
public final class AppStore {

    private AppStore() {}

    /** The folder a kind of file is kept in, made if it is not there yet. */
    public static File folder(File base, String kind) {
        File dir = new File(base, kind);
        //noinspection ResultOfMethodCallIgnored
        dir.mkdirs();
        return dir;
    }

    /** Writes the bytes to the destination through a temporary file, and throws if the write did not finish. */
    public static void save(byte[] bytes, File destination) throws IOException {
        File directory = destination.getAbsoluteFile().getParentFile();
        if (directory == null || !directory.isDirectory()) throw new IOException("no such folder");
        File temporary = new File(directory, destination.getName() + ".part");
        boolean written = false;
        try (FileOutputStream out = new FileOutputStream(temporary)) {
            out.write(bytes);
            out.flush();
            out.getFD().sync();
            written = true;
        } finally {
            if (!written) {
                // What is on disk is not a whole file, so it must not survive.
                //noinspection ResultOfMethodCallIgnored
                temporary.delete();
            }
        }
        if (!temporary.renameTo(destination)) {
            //noinspection ResultOfMethodCallIgnored
            temporary.delete();
            throw new IOException("could not put the file in place");
        }
    }
}
