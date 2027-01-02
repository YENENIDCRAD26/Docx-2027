package com.aistudio.documenteditor.abxzw2;

import android.content.ClipData;
import android.content.ContentResolver;
import android.content.Context;
import android.content.Intent;
import android.database.Cursor;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.print.PrintAttributes;
import android.print.PrintDocumentAdapter;
import android.print.PrintManager;
import android.provider.OpenableColumns;
import android.webkit.JavascriptInterface;
import android.webkit.MimeTypeMap;
import android.webkit.WebView;
import android.webkit.WebViewClient;

import com.getcapacitor.BridgeActivity;

import org.json.JSONObject;

import java.io.File;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.io.OutputStream;
import java.util.Arrays;
import java.util.Comparator;

public class MainActivity extends BridgeActivity {
    private static final String INCOMING_DIR_NAME = "incoming_intent";
    private static final int MAX_CACHED_INTENT_FILES = 6;
    private String pendingIncomingFileJson = null;

    public class AndroidPrintBridge {
        @JavascriptInterface
        public void printHtml(final String htmlContent, final String jobTitle) {
            runOnUiThread(() -> {
                try {
                    WebView printWebView = new WebView(MainActivity.this);
                    printWebView.getSettings().setJavaScriptEnabled(false);
                    printWebView.getSettings().setAllowFileAccess(false);
                    final String safeTitle = (jobTitle != null && !jobTitle.trim().isEmpty())
                        ? jobTitle.trim()
                        : "Office_Document";
                    printWebView.setWebViewClient(new WebViewClient() {
                        @Override
                        public void onPageFinished(WebView view, String url) {
                            PrintManager printManager = (PrintManager) getSystemService(Context.PRINT_SERVICE);
                            if (printManager != null) {
                                PrintDocumentAdapter adapter = view.createPrintDocumentAdapter(safeTitle);
                                printManager.print(safeTitle, adapter, new PrintAttributes.Builder().build());
                            }
                        }
                    });
                    printWebView.loadDataWithBaseURL("https://localhost/", htmlContent, "text/html", "UTF-8", null);
                } catch (Exception ignored) {
                }
            });
        }
    }

    @Override
    protected void onCreate(Bundle savedInstanceState) {
        Intent prepared = prepareIncomingIntent(getIntent());
        if (prepared != null) {
            setIntent(prepared);
        }
        super.onCreate(savedInstanceState);
        if (getBridge() != null && getBridge().getWebView() != null) {
            WebView mainWebView = getBridge().getWebView();
            mainWebView.getSettings().setAllowFileAccess(true);
            mainWebView.getSettings().setAllowContentAccess(true);
            mainWebView.addJavascriptInterface(new AndroidPrintBridge(), "AndroidPrintBridge");
        }
        schedulePendingDispatch();
    }

    @Override
    protected void onNewIntent(Intent intent) {
        Intent prepared = prepareIncomingIntent(intent);
        Intent targetIntent = prepared != null ? prepared : intent;
        setIntent(targetIntent);
        super.onNewIntent(targetIntent);
        schedulePendingDispatch();
    }

    @Override
    public void onResume() {
        super.onResume();
        if (pendingIncomingFileJson != null) {
            schedulePendingDispatch();
        }
    }

    private void schedulePendingDispatch() {
        if (pendingIncomingFileJson == null || getBridge() == null || getBridge().getWebView() == null) {
            return;
        }
        final String payloadJson = pendingIncomingFileJson;
        getBridge().getWebView().postDelayed(() -> {
            try {
                if (getBridge() != null && getBridge().getWebView() != null) {
                    String js = "window.dispatchEvent(new CustomEvent('androidIncomingFile', { detail: " + payloadJson + " }));";
                    getBridge().getWebView().evaluateJavascript(js, null);
                    pendingIncomingFileJson = null;
                }
            } catch (Exception ignored) {
            }
        }, 350);
    }

    private Intent prepareIncomingIntent(Intent intent) {
        if (intent == null) return null;
        String action = intent.getAction();
        if (action == null) return null;

        Uri incomingUri = null;
        if (Intent.ACTION_VIEW.equals(action)) {
            incomingUri = intent.getData();
        } else if (Intent.ACTION_SEND.equals(action)) {
            if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.TIRAMISU) {
                incomingUri = intent.getParcelableExtra(Intent.EXTRA_STREAM, Uri.class);
            } else {
                @SuppressWarnings("deprecation")
                Uri legacyUri = intent.getParcelableExtra(Intent.EXTRA_STREAM);
                incomingUri = legacyUri;
            }
            if (incomingUri == null && intent.getClipData() != null && intent.getClipData().getItemCount() > 0) {
                ClipData.Item item = intent.getClipData().getItemAt(0);
                if (item != null) {
                    incomingUri = item.getUri();
                }
            }
        } else {
            return null;
        }

        if (incomingUri == null) {
            return null;
        }

        String scheme = incomingUri.getScheme();
        if (scheme == null || (!"content".equalsIgnoreCase(scheme) && !"file".equalsIgnoreCase(scheme))) {
            return null;
        }

        try {
            String resolvedName = resolveDisplayName(incomingUri, intent.getType());
            Uri finalUri = incomingUri;

            if ("content".equalsIgnoreCase(scheme)) {
                File cachedFile = copyContentUriToCache(incomingUri, resolvedName);
                if (cachedFile != null && cachedFile.exists()) {
                    finalUri = Uri.fromFile(cachedFile);
                }
            }

            try {
                JSONObject json = new JSONObject();
                json.put("uri", finalUri.toString());
                json.put("name", resolvedName);
                json.put("mimeType", intent.getType() != null ? intent.getType() : "");
                pendingIncomingFileJson = json.toString();
            } catch (Exception ignored) {
            }

            Intent normalized = new Intent(intent);
            normalized.setAction(Intent.ACTION_VIEW);
            normalized.setData(finalUri);
            normalized.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
            return normalized;
        } catch (Exception ignored) {
            return intent;
        }
    }

    private String resolveDisplayName(Uri uri, String intentMimeType) {
        String displayName = null;
        ContentResolver resolver = getContentResolver();
        if ("content".equalsIgnoreCase(uri.getScheme()) && resolver != null) {
            try (Cursor cursor = resolver.query(uri, new String[]{OpenableColumns.DISPLAY_NAME}, null, null, null)) {
                if (cursor != null && cursor.moveToFirst()) {
                    int nameIndex = cursor.getColumnIndex(OpenableColumns.DISPLAY_NAME);
                    if (nameIndex >= 0) {
                        displayName = cursor.getString(nameIndex);
                    }
                }
            } catch (Exception ignored) {
            }
        }

        if (displayName == null || displayName.trim().isEmpty()) {
            String lastSegment = uri.getLastPathSegment();
            if (lastSegment != null && !lastSegment.trim().isEmpty()) {
                displayName = new File(lastSegment).getName();
            }
        }

        if (displayName == null || displayName.trim().isEmpty()) {
            displayName = "imported_document";
        }

        // Sanitize file name to prevent path traversal
        String safeName = new File(displayName).getName().replaceAll("[\\\\/:*?\"<>|]", "_").trim();
        if (safeName.isEmpty()) {
            safeName = "imported_document";
        }

        // Append extension from MIME type if missing
        if (!safeName.contains(".")) {
            String mime = (resolver != null ? resolver.getType(uri) : null);
            if (mime == null || mime.isEmpty()) {
                mime = intentMimeType;
            }
            String ext = null;
            if (mime != null) {
                ext = MimeTypeMap.getSingleton().getExtensionFromMimeType(mime);
                if (ext == null) {
                    if (mime.contains("wordprocessingml")) ext = "docx";
                    else if (mime.contains("spreadsheetml")) ext = "xlsx";
                    else if (mime.contains("pdf")) ext = "pdf";
                    else if (mime.contains("html")) ext = "html";
                    else if (mime.contains("plain")) ext = "txt";
                    else if (mime.contains("png")) ext = "png";
                    else if (mime.contains("jpeg") || mime.contains("jpg")) ext = "jpg";
                    else if (mime.contains("woff2")) ext = "woff2";
                    else if (mime.contains("otf") || mime.contains("opentype")) ext = "otf";
                    else if (mime.contains("ttf") || mime.contains("truetype")) ext = "ttf";
                }
            }
            if (ext != null && !ext.isEmpty()) {
                safeName = safeName + "." + ext;
            }
        }

        return safeName;
    }

    private File copyContentUriToCache(Uri contentUri, String safeName) {
        ContentResolver resolver = getContentResolver();
        if (resolver == null) return null;

        File cacheDir = new File(getCacheDir(), INCOMING_DIR_NAME);
        if (!cacheDir.exists()) {
            //noinspection ResultOfMethodCallIgnored
            cacheDir.mkdirs();
        }
        pruneOldIntentCache(cacheDir);

        File outFile = new File(cacheDir, System.currentTimeMillis() + "_" + safeName);
        byte[] buffer = new byte[16384];

        try (InputStream in = resolver.openInputStream(contentUri);
             OutputStream out = new FileOutputStream(outFile)) {
            if (in == null) return null;
            int bytesRead;
            while ((bytesRead = in.read(buffer)) != -1) {
                out.write(buffer, 0, bytesRead);
            }
            out.flush();
            return outFile;
        } catch (Exception e) {
            if (outFile.exists()) {
                //noinspection ResultOfMethodCallIgnored
                outFile.delete();
            }
            return null;
        }
    }

    private void pruneOldIntentCache(File cacheDir) {
        try {
            File[] files = cacheDir.listFiles();
            if (files == null || files.length <= MAX_CACHED_INTENT_FILES) return;
            Arrays.sort(files, Comparator.comparingLong(File::lastModified));
            int toDelete = files.length - MAX_CACHED_INTENT_FILES;
            for (int i = 0; i < toDelete; i++) {
                //noinspection ResultOfMethodCallIgnored
                files[i].delete();
            }
        } catch (Exception ignored) {
        }
    }
}
