package com.allpick.office;

import android.content.ContentResolver;
import android.content.Context;
import android.content.Intent;
import android.database.Cursor;
import android.net.Uri;
import android.os.Build;
import android.provider.OpenableColumns;
import android.util.Base64;
import android.util.Log;

import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;

import java.io.ByteArrayOutputStream;
import java.io.InputStream;
import java.io.OutputStream;

@CapacitorPlugin(name = "FileIntent")
public class FileIntentPlugin extends Plugin {
    private static final String TAG = "AllPickFileIntent";
    private static final int MAX_FILE_BYTES = 40 * 1024 * 1024; // 40 MB safety cap

    private static volatile JSObject pendingFile = null;
    private static volatile FileIntentPlugin activeInstance = null;

    @Override
    public void load() {
        super.load();
        activeInstance = this;
    }

    public static void handleIncomingIntent(Context context, Intent intent) {
        if (intent == null || context == null) return;
        String action = intent.getAction();
        if (action == null) return;

        Uri uri = null;
        if (Intent.ACTION_VIEW.equals(action) || Intent.ACTION_EDIT.equals(action)) {
            uri = intent.getData();
        } else if (Intent.ACTION_SEND.equals(action)) {
            if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.TIRAMISU) {
                uri = intent.getParcelableExtra(Intent.EXTRA_STREAM, Uri.class);
            } else {
                @SuppressWarnings("deprecation")
                Uri legacy = intent.getParcelableExtra(Intent.EXTRA_STREAM);
                uri = legacy;
            }
        }

        if (uri == null) return;

        try {
            JSObject payload = readUriToPayload(context, uri, intent.getType());
            if (payload == null) return;
            pendingFile = payload;
            FileIntentPlugin inst = activeInstance;
            if (inst != null) {
                inst.notifyListeners("externalFileOpened", payload, true);
            }
        } catch (Exception e) {
            Log.e(TAG, "Failed to read incoming file intent", e);
        }
    }

    private static JSObject readUriToPayload(Context context, Uri uri, String intentMime) {
        ContentResolver resolver = context.getContentResolver();
        String mimeType = resolver.getType(uri);
        if (mimeType == null || mimeType.isEmpty()) {
            mimeType = intentMime != null ? intentMime : "";
        }

        String displayName = queryDisplayName(resolver, uri);
        if (displayName == null || displayName.trim().isEmpty()) {
            String lastSeg = uri.getLastPathSegment();
            if (lastSeg != null && lastSeg.contains("/")) {
                lastSeg = lastSeg.substring(lastSeg.lastIndexOf('/') + 1);
            }
            displayName = (lastSeg != null && !lastSeg.trim().isEmpty()) ? lastSeg : "document";
        }

        // Ensure extension matches MIME type if missing
        String lower = displayName.toLowerCase();
        if (!lower.endsWith(".docx") && !lower.endsWith(".xlsx") && !lower.endsWith(".pptx") && !lower.endsWith(".pdf")) {
            if (mimeType.contains("spreadsheet") || mimeType.contains("excel")) {
                displayName += ".xlsx";
            } else if (mimeType.contains("wordprocessing") || mimeType.contains("msword")) {
                displayName += ".docx";
            } else if (mimeType.contains("presentation") || mimeType.contains("powerpoint")) {
                displayName += ".pptx";
            } else if (mimeType.contains("pdf")) {
                displayName += ".pdf";
            }
        }

        try (InputStream is = resolver.openInputStream(uri)) {
            if (is == null) return null;
            ByteArrayOutputStream baos = new ByteArrayOutputStream();
            byte[] buf = new byte[16384];
            int total = 0;
            int n;
            while ((n = is.read(buf)) != -1) {
                total += n;
                if (total > MAX_FILE_BYTES) {
                    Log.w(TAG, "File exceeds 40MB limit");
                    return null;
                }
                baos.write(buf, 0, n);
            }
            String base64 = Base64.encodeToString(baos.toByteArray(), Base64.NO_WRAP);
            JSObject obj = new JSObject();
            obj.put("name", displayName);
            obj.put("uri", uri.toString());
            obj.put("mimeType", mimeType);
            obj.put("base64", base64);
            return obj;
        } catch (Exception e) {
            Log.e(TAG, "Error streaming URI: " + uri, e);
            return null;
        }
    }

    private static String queryDisplayName(ContentResolver resolver, Uri uri) {
        try (Cursor cursor = resolver.query(uri, new String[]{OpenableColumns.DISPLAY_NAME}, null, null, null)) {
            if (cursor != null && cursor.moveToFirst()) {
                int idx = cursor.getColumnIndex(OpenableColumns.DISPLAY_NAME);
                if (idx >= 0) {
                    return cursor.getString(idx);
                }
            }
        } catch (Exception ignored) {
        }
        return null;
    }

    @PluginMethod
    public void getPendingFile(PluginCall call) {
        JSObject file = pendingFile;
        pendingFile = null;
        if (file != null) {
            call.resolve(file);
        } else {
            JSObject empty = new JSObject();
            empty.put("empty", true);
            call.resolve(empty);
        }
    }

    @PluginMethod
    public void writeToUri(PluginCall call) {
        String uriStr = call.getString("uri");
        String base64 = call.getString("base64");
        if (uriStr == null || base64 == null) {
            JSObject res = new JSObject();
            res.put("ok", false);
            call.resolve(res);
            return;
        }
        try {
            Uri uri = Uri.parse(uriStr);
            byte[] data = Base64.decode(base64, Base64.DEFAULT);
            try (OutputStream os = getContext().getContentResolver().openOutputStream(uri, "wt")) {
                if (os == null) {
                    JSObject res = new JSObject();
                    res.put("ok", false);
                    call.resolve(res);
                    return;
                }
                os.write(data);
                os.flush();
            }
            JSObject res = new JSObject();
            res.put("ok", true);
            call.resolve(res);
        } catch (Exception e) {
            Log.w(TAG, "Direct URI overwrite not permitted, caller will fallback to Documents: " + e.getMessage());
            JSObject res = new JSObject();
            res.put("ok", false);
            call.resolve(res);
        }
    }
}
