package app.pdfeditor.hindi;

import android.app.Activity;
import android.content.ActivityNotFoundException;
import android.content.ClipData;
import android.content.ClipboardManager;
import android.content.ContentValues;
import android.content.Context;
import android.content.Intent;
import android.database.Cursor;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.os.Environment;
import android.os.Parcelable;
import android.provider.MediaStore;
import android.provider.OpenableColumns;
import android.util.Base64;
import android.webkit.JavascriptInterface;
import android.webkit.ValueCallback;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceRequest;
import android.webkit.WebResourceResponse;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.Toast;

import androidx.core.content.FileProvider;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.io.OutputStream;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.Map;

/** PDF Editor: hosts the bundled web app (assets/www) in a WebView and adds save, share, camera and "open with". */
public class MainActivity extends Activity {
    static final String ORIGIN = "https://appassets.androidplatform.net/";
    static final String AUTHORITY = "app.pdfeditor.hindi.files";
    static final int REQ_FILE = 41, REQ_CAMERA = 42;

    WebView web;
    ValueCallback<Uri[]> fileCb;
    Uri cameraUri;
    final HashMap<Integer, OutputStream> outs = new HashMap<Integer, OutputStream>();
    final HashMap<Integer, Uri> outUris = new HashMap<Integer, Uri>();
    final HashMap<Integer, String> outPaths = new HashMap<Integer, String>();
    final HashMap<Integer, File> shareFiles = new HashMap<Integer, File>();
    int nextId = 1;
    Uri lastSaved;
    String lastMime;

    // files handed in from other apps ("Open with" / "Share")
    final ArrayList<byte[]> inData = new ArrayList<byte[]>();
    final ArrayList<String> inNames = new ArrayList<String>();
    final ArrayList<String> inMimes = new ArrayList<String>();

    @Override
    protected void onCreate(Bundle b) {
        super.onCreate(b);
        try { getWindow().setStatusBarColor(0xFF161412); getWindow().setNavigationBarColor(0xFFFFFFFF); } catch (Throwable t) { }
        clearDir(new File(getCacheDir(), "share"));
        web = new WebView(this);
        web.setBackgroundColor(0xFFE7E4DF);
        setContentView(web);
        WebSettings s = web.getSettings();
        s.setJavaScriptEnabled(true);
        s.setDomStorageEnabled(true);
        s.setAllowFileAccess(false);
        s.setMediaPlaybackRequiresUserGesture(false);
        s.setTextZoom(100);
        s.setSupportZoom(false);
        web.setWebViewClient(new Client());
        web.setWebChromeClient(new Chrome());
        web.addJavascriptInterface(new Bridge(), "DzAndroid");
        if (Build.VERSION.SDK_INT < 29 && checkSelfPermission("android.permission.WRITE_EXTERNAL_STORAGE") != 0) {
            requestPermissions(new String[]{"android.permission.WRITE_EXTERNAL_STORAGE"}, 7);
        }
        readIncoming(getIntent());
        web.loadUrl(ORIGIN + "index.html");
    }

    static void clearDir(File d) {
        File[] fs = d.listFiles();
        if (fs != null) for (File f : fs) f.delete();
    }

    @Override
    protected void onNewIntent(Intent i) {
        super.onNewIntent(i);
        setIntent(i);
        if (readIncoming(i)) web.evaluateJavascript("window.dzIncoming && dzIncoming()", null);
    }

    boolean readIncoming(Intent it) {
        if (it == null) return false;
        String a = it.getAction();
        ArrayList<Uri> uris = new ArrayList<Uri>();
        if (Intent.ACTION_VIEW.equals(a) && it.getData() != null) uris.add(it.getData());
        else if (Intent.ACTION_SEND.equals(a)) { Parcelable p = it.getParcelableExtra(Intent.EXTRA_STREAM); if (p instanceof Uri) uris.add((Uri) p); }
        else if (Intent.ACTION_SEND_MULTIPLE.equals(a)) {
            ArrayList<Parcelable> list = it.getParcelableArrayListExtra(Intent.EXTRA_STREAM);
            if (list != null) for (Parcelable p : list) if (p instanceof Uri) uris.add((Uri) p);
        }
        if (uris.isEmpty()) return false;
        inData.clear(); inNames.clear(); inMimes.clear();
        for (Uri u : uris) {
            try {
                InputStream in = getContentResolver().openInputStream(u);
                ByteArrayOutputStream bo = new ByteArrayOutputStream();
                byte[] buf = new byte[65536]; int n;
                while ((n = in.read(buf)) > 0) bo.write(buf, 0, n);
                in.close();
                String name = null;
                try {
                    Cursor c = getContentResolver().query(u, null, null, null, null);
                    if (c != null) { if (c.moveToFirst()) { int k = c.getColumnIndex(OpenableColumns.DISPLAY_NAME); if (k >= 0) name = c.getString(k); } c.close(); }
                } catch (Throwable t) { }
                if (name == null) { name = u.getLastPathSegment(); if (name == null) name = "document"; }
                String mime = getContentResolver().getType(u);
                inData.add(bo.toByteArray()); inNames.add(name); inMimes.add(mime == null ? "" : mime);
            } catch (Throwable t) {
                Toast.makeText(this, "Could not open a file: " + t.getMessage(), Toast.LENGTH_LONG).show();
            }
        }
        return !inData.isEmpty();
    }

    @Override
    public void onBackPressed() {
        web.evaluateJavascript("window.dzBack ? dzBack() : 'exit'", new ValueCallback<String>() {
            public void onReceiveValue(String v) { if (v == null || v.contains("exit")) finish(); }
        });
    }

    @Override
    protected void onActivityResult(int req, int res, Intent data) {
        if (req != REQ_FILE && req != REQ_CAMERA) { super.onActivityResult(req, res, data); return; }
        if (fileCb == null) return;
        Uri[] r = null;
        if (req == REQ_CAMERA) {
            if (res == RESULT_OK && cameraUri != null) r = new Uri[]{cameraUri};
        } else if (res == RESULT_OK && data != null) {
            ClipData cd = data.getClipData();
            if (cd != null && cd.getItemCount() > 0) {
                r = new Uri[cd.getItemCount()];
                for (int k = 0; k < r.length; k++) r[k] = cd.getItemAt(k).getUri();
            } else if (data.getData() != null) r = new Uri[]{data.getData()};
        }
        fileCb.onReceiveValue(r);
        fileCb = null;
    }

    static String mimeOf(String p) {
        String e = p.substring(p.lastIndexOf('.') + 1).toLowerCase();
        if (e.equals("html")) return "text/html";
        if (e.equals("js")) return "application/javascript";
        if (e.equals("css")) return "text/css";
        if (e.equals("png")) return "image/png";
        if (e.equals("svg")) return "image/svg+xml";
        if (e.equals("json")) return "application/json";
        if (e.equals("wasm")) return "application/wasm";
        return "application/octet-stream";
    }

    class Client extends WebViewClient {
        @Override
        public WebResourceResponse shouldInterceptRequest(WebView v, WebResourceRequest r) {
            String url = r.getUrl().toString();
            if (!url.startsWith(ORIGIN)) return null;
            String path = url.substring(ORIGIN.length());
            int q = path.indexOf('?'); if (q >= 0) path = path.substring(0, q);
            q = path.indexOf('#'); if (q >= 0) path = path.substring(0, q);
            if (path.length() == 0) path = "index.html";
            Map<String, String> h = new HashMap<String, String>();
            h.put("Access-Control-Allow-Origin", "*");
            h.put("Cache-Control", "no-cache");
            try {
                InputStream in = getAssets().open("www/" + path);
                return new WebResourceResponse(mimeOf(path), "UTF-8", 200, "OK", h, in);
            } catch (Throwable t) {
                return new WebResourceResponse("text/plain", "UTF-8", 404, "Not Found", h, new ByteArrayInputStream(new byte[0]));
            }
        }

        @Override
        public boolean shouldOverrideUrlLoading(WebView v, WebResourceRequest r) {
            String url = r.getUrl().toString();
            if (url.startsWith(ORIGIN)) return false;
            try { startActivity(new Intent(Intent.ACTION_VIEW, r.getUrl())); } catch (Throwable t) { }
            return true;
        }

        @Override
        public void onPageFinished(WebView v, String u) {
            if (!inData.isEmpty()) v.evaluateJavascript("window.dzIncoming && dzIncoming()", null);
        }
    }

    class Chrome extends WebChromeClient {
        @Override
        public boolean onShowFileChooser(WebView v, ValueCallback<Uri[]> cb, FileChooserParams p) {
            if (fileCb != null) fileCb.onReceiveValue(null);
            fileCb = cb;
            boolean multi = p != null && p.getMode() == FileChooserParams.MODE_OPEN_MULTIPLE;
            boolean imagesOnly = false;
            if (p != null && p.getAcceptTypes() != null) {
                imagesOnly = true; int n = 0;
                for (String t : p.getAcceptTypes()) { if (t == null || t.trim().length() == 0) continue; n++; if (!t.trim().startsWith("image/")) imagesOnly = false; }
                if (n == 0) imagesOnly = false;
            }
            try {
                if (p != null && p.isCaptureEnabled() && imagesOnly) {
                    File dir = new File(getCacheDir(), "camera"); dir.mkdirs();
                    File f = new File(dir, "scan_" + System.currentTimeMillis() + ".jpg");
                    cameraUri = FileProvider.getUriForFile(MainActivity.this, AUTHORITY, f);
                    Intent i = new Intent(MediaStore.ACTION_IMAGE_CAPTURE);
                    i.putExtra(MediaStore.EXTRA_OUTPUT, cameraUri);
                    i.addFlags(Intent.FLAG_GRANT_WRITE_URI_PERMISSION | Intent.FLAG_GRANT_READ_URI_PERMISSION);
                    startActivityForResult(i, REQ_CAMERA);
                } else if (imagesOnly && Build.VERSION.SDK_INT >= 33) {
                    Intent i = new Intent(MediaStore.ACTION_PICK_IMAGES);
                    if (multi) i.putExtra(MediaStore.EXTRA_PICK_IMAGES_MAX, MediaStore.getPickImagesMaxLimit());
                    startActivityForResult(i, REQ_FILE);
                } else {
                    Intent i = new Intent(Intent.ACTION_GET_CONTENT);
                    i.addCategory(Intent.CATEGORY_OPENABLE);
                    i.setType(imagesOnly ? "image/*" : "*/*");
                    if (multi) i.putExtra(Intent.EXTRA_ALLOW_MULTIPLE, true);
                    startActivityForResult(i, REQ_FILE);
                }
            } catch (ActivityNotFoundException e) {
                fileCb = null;
                Toast.makeText(MainActivity.this, "No app found to pick files", Toast.LENGTH_LONG).show();
                return false;
            } catch (Throwable t) {
                fileCb = null;
                Toast.makeText(MainActivity.this, "Could not open the picker: " + t.getMessage(), Toast.LENGTH_LONG).show();
                return false;
            }
            return true;
        }
    }

    static String safeName(String n) {
        String s = n == null ? "file" : n.replaceAll("[\\\\/:*?\"<>|]", "_").trim();
        return s.length() == 0 ? "file" : s;
    }

    /** Called from JavaScript as window.DzAndroid. */
    class Bridge {
        @JavascriptInterface
        public int begin(String name, String mime) {
            try {
                int id = nextId++;
                name = safeName(name);
                if (Build.VERSION.SDK_INT >= 29) {
                    ContentValues cv = new ContentValues();
                    cv.put(MediaStore.MediaColumns.DISPLAY_NAME, name);
                    cv.put(MediaStore.MediaColumns.MIME_TYPE, mime);
                    cv.put(MediaStore.MediaColumns.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS + "/PDF Editor");
                    Uri u = getContentResolver().insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, cv);
                    if (u == null) return -1;
                    outs.put(id, getContentResolver().openOutputStream(u));
                    outUris.put(id, u);
                } else {
                    File dir = new File(Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS), "PDF Editor");
                    dir.mkdirs();
                    File f = new File(dir, name);
                    int k = 1;
                    while (f.exists()) { int dot = name.lastIndexOf('.'); f = new File(dir, (dot > 0 ? name.substring(0, dot) : name) + " (" + (k++) + ")" + (dot > 0 ? name.substring(dot) : "")); }
                    outs.put(id, new FileOutputStream(f));
                }
                outPaths.put(id, "Download/PDF Editor/" + name);
                lastMime = mime;
                return id;
            } catch (Throwable t) {
                return -1;
            }
        }

        @JavascriptInterface
        public boolean chunk(int id, String b64) {
            try { OutputStream o = outs.get(id); if (o == null) return false; o.write(Base64.decode(b64, Base64.DEFAULT)); return true; }
            catch (Throwable t) { return false; }
        }

        @JavascriptInterface
        public String end(int id) {
            try {
                OutputStream o = outs.remove(id); if (o != null) o.close();
                Uri u = outUris.remove(id); if (u != null) lastSaved = u;
                String p = outPaths.remove(id); return p == null ? "" : p;
            } catch (Throwable t) { return ""; }
        }

        @JavascriptInterface
        public void openLast() {
            final Uri u = lastSaved; final String m = lastMime;
            if (u == null) return;
            runOnUiThread(new Runnable() { public void run() {
                try {
                    Intent i = new Intent(Intent.ACTION_VIEW);
                    i.setDataAndType(u, m);
                    i.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
                    startActivity(Intent.createChooser(i, "Open with"));
                } catch (Throwable t) { Toast.makeText(MainActivity.this, "No app found to open this file", Toast.LENGTH_LONG).show(); }
            } });
        }

        /* ---- share to WhatsApp, Gmail, Drive … ---- */
        @JavascriptInterface
        public int shareBegin(String name) {
            try {
                int id = nextId++;
                File dir = new File(getCacheDir(), "share"); dir.mkdirs();
                File f = new File(dir, safeName(name));
                outs.put(id, new FileOutputStream(f));
                shareFiles.put(id, f);
                return id;
            } catch (Throwable t) { return -1; }
        }

        @JavascriptInterface
        public void shareLaunch(final String ids, final String mime, final String text) {
            runOnUiThread(new Runnable() { public void run() {
                try {
                    ArrayList<Uri> uris = new ArrayList<Uri>();
                    for (String s : ids.split(",")) {
                        File f = shareFiles.remove(Integer.parseInt(s.trim()));
                        if (f != null) uris.add(FileProvider.getUriForFile(MainActivity.this, AUTHORITY, f));
                    }
                    if (uris.isEmpty()) return;
                    Intent i;
                    if (uris.size() == 1) { i = new Intent(Intent.ACTION_SEND); i.putExtra(Intent.EXTRA_STREAM, uris.get(0)); }
                    else { i = new Intent(Intent.ACTION_SEND_MULTIPLE); i.putParcelableArrayListExtra(Intent.EXTRA_STREAM, uris); }
                    i.setType(mime == null || mime.length() == 0 ? "*/*" : mime);
                    if (text != null && text.length() > 0) i.putExtra(Intent.EXTRA_TEXT, text);
                    ClipData cd = ClipData.newUri(getContentResolver(), "file", uris.get(0));
                    for (int k = 1; k < uris.size(); k++) cd.addItem(new ClipData.Item(uris.get(k)));
                    i.setClipData(cd);
                    i.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
                    startActivity(Intent.createChooser(i, "Share"));
                } catch (Throwable t) {
                    Toast.makeText(MainActivity.this, "Could not share: " + t.getMessage(), Toast.LENGTH_LONG).show();
                }
            } });
        }

        @JavascriptInterface
        public void copy(final String text) {
            runOnUiThread(new Runnable() { public void run() {
                try {
                    ClipboardManager cm = (ClipboardManager) getSystemService(Context.CLIPBOARD_SERVICE);
                    cm.setPrimaryClip(ClipData.newPlainText("text", text));
                } catch (Throwable t) { }
            } });
        }

        /* ---- files opened from other apps ---- */
        @JavascriptInterface
        public int incomingCount() { return inData.size(); }

        @JavascriptInterface
        public String incomingName(int i) { return i < inNames.size() ? inNames.get(i) : ""; }

        @JavascriptInterface
        public String incomingMime(int i) { return i < inMimes.size() ? inMimes.get(i) : ""; }

        @JavascriptInterface
        public int incomingSize(int i) { return i < inData.size() ? inData.get(i).length : 0; }

        @JavascriptInterface
        public String incomingChunk(int i, int off, int len) {
            if (i >= inData.size()) return "";
            byte[] d = inData.get(i);
            if (off >= d.length) return "";
            int n = Math.min(len, d.length - off);
            byte[] part = new byte[n];
            System.arraycopy(d, off, part, 0, n);
            return Base64.encodeToString(part, Base64.NO_WRAP);
        }

        @JavascriptInterface
        public void incomingDone() { inData.clear(); inNames.clear(); inMimes.clear(); }
    }
}
