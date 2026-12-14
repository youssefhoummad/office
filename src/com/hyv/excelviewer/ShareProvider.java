package com.hyv.excelviewer;

import android.content.ContentProvider;
import android.content.ContentValues;
import android.content.Context;
import android.content.res.XmlResourceParser;
import android.database.Cursor;
import android.database.MatrixCursor;
import android.net.Uri;
import android.os.ParcelFileDescriptor;
import android.provider.OpenableColumns;
import java.io.File;
import java.io.FileNotFoundException;
import java.io.IOException;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import org.xmlpull.v1.XmlPullParser;

/**
 * Gives the apps the member picks for sharing read access to one copy in the app's cache folder. The
 * folders it may serve are listed in res/xml/file_paths.xml (cache-path entries). Each share grants
 * access to one file only, and nothing outside those folders is ever opened.
 */
public class ShareProvider extends ContentProvider {

    /** The authority in the manifest; the share address starts with it. */
    public static final String AUTHORITY = "com.temzit.office.fileprovider";

    @Override
    public boolean onCreate() {
        return true;
    }

    /** The folders this provider serves: the name used in the address, and the folder on the phone. */
    static Map<String, File> roots(Context ctx) {
        Map<String, File> out = new LinkedHashMap<>();
        XmlResourceParser xp = ctx.getResources().getXml(R.xml.file_paths);
        try {
            int type;
            while ((type = xp.next()) != XmlPullParser.END_DOCUMENT) {
                if (type == XmlPullParser.START_TAG && "cache-path".equals(xp.getName())) {
                    String name = xp.getAttributeValue(null, "name");
                    String path = xp.getAttributeValue(null, "path");
                    if (name != null && path != null) out.put(name, new File(ctx.getCacheDir(), path));
                }
            }
        } catch (Exception e) {
            // A broken list serves nothing; the share then reports that it could not start.
            out.clear();
        } finally {
            xp.close();
        }
        return out;
    }

    /** The address other apps use to read this file: the folder name, then the path inside it. */
    public static Uri uriFor(Context ctx, File file) throws IOException {
        String filePath = file.getCanonicalPath();
        for (Map.Entry<String, File> e : roots(ctx).entrySet()) {
            String rootPath = e.getValue().getCanonicalPath();
            if (filePath.startsWith(rootPath + "/")) {
                Uri.Builder b = new Uri.Builder().scheme("content").authority(AUTHORITY).appendPath(e.getKey());
                for (String part : filePath.substring(rootPath.length() + 1).split("/")) {
                    if (!ShareFile.isSafeName(part)) throw new IOException("bad name");
                    b.appendPath(part);
                }
                return b.build();
            }
        }
        throw new IOException("folder not shared");
    }

    /** The file an address points to, or FileNotFoundException when it is not one of the shared files. */
    private File fileFor(Uri uri) throws FileNotFoundException {
        List<String> parts = uri.getPathSegments();
        if (parts == null || parts.size() < 2) throw new FileNotFoundException();
        File root = roots(getContext()).get(parts.get(0));
        if (root == null) throw new FileNotFoundException();
        File f = root;
        for (int i = 1; i < parts.size(); i++) {
            if (!ShareFile.isSafeName(parts.get(i))) throw new FileNotFoundException();
            f = new File(f, parts.get(i));
        }
        try {
            if (!f.getCanonicalPath().startsWith(root.getCanonicalPath() + "/")) throw new FileNotFoundException();
        } catch (IOException e) {
            throw new FileNotFoundException();
        }
        if (!f.isFile()) throw new FileNotFoundException();
        return f;
    }

    @Override
    public ParcelFileDescriptor openFile(Uri uri, String mode) throws FileNotFoundException {
        // Read only: other apps never change the copy.
        if (!"r".equals(mode)) throw new FileNotFoundException("read only");
        return ParcelFileDescriptor.open(fileFor(uri), ParcelFileDescriptor.MODE_READ_ONLY);
    }

    @Override
    public Cursor query(Uri uri, String[] projection, String selection, String[] selectionArgs, String sortOrder) {
        try {
            File f = fileFor(uri);
            MatrixCursor c = new MatrixCursor(new String[]{OpenableColumns.DISPLAY_NAME, OpenableColumns.SIZE});
            c.addRow(new Object[]{f.getName(), f.length()});
            return c;
        } catch (FileNotFoundException e) {
            return null;
        }
    }

    @Override
    public String getType(Uri uri) {
        List<String> parts = uri.getPathSegments();
        return ShareFile.mimeFor(parts == null || parts.isEmpty() ? null : parts.get(parts.size() - 1));
    }

    @Override
    public Uri insert(Uri uri, ContentValues values) {
        throw new UnsupportedOperationException("read only");
    }

    @Override
    public int delete(Uri uri, String selection, String[] selectionArgs) {
        throw new UnsupportedOperationException("read only");
    }

    @Override
    public int update(Uri uri, ContentValues values, String selection, String[] selectionArgs) {
        throw new UnsupportedOperationException("read only");
    }
}
