package app.pdfeditor.hindi;

import android.app.Activity;
import android.content.ActivityNotFoundException;
import android.content.ClipData;
import android.content.ContentValues;
import android.content.Intent;
import android.database.Cursor;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.os.Environment;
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

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.io.OutputStream;
import java.util.HashMap;
import java.util.Map;

/** PDF Editor: hosts the bundled web app (assets/www) in a WebView. */
public class MainActivity extends Activity {
    static final String ORIGIN = "https://appassets.androidplatform.net/";
    static final int REQ_FILE = 41;

    WebView web;
    ValueCallback<Uri[]> fileCb;
    final HashMap<Integer, OutputStream> outs = new HashMap<Integer, OutputStream>();
    final HashMap<Integer, Uri> outUris = new HashMap<Integer, Uri>();
    final HashMap<Integer, String> outPaths = new HashMap<Integer, String>();
    int nextId = 1;
    Uri lastSaved;
    String lastMime;

    // file handed in from another app ("Open with")
    byte[] inBytes;
    String inName, inMime;

    @Override
    protected void onCreate(Bundle b) {
        super.onCreate(b);
        try { getWindow().setStatusBarColor(0xFF161412); getWindow().setNavigationBarColor(0xFFFFFFFF); } catch (Throwable t) { }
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

    @Override
    protected void onNewIntent(Intent i) {
        super.onNewIntent(i);
        setIntent(i);
        if (readIncoming(i)) web.evaluateJavascript("window.dzIncoming && dzIncoming()", null);
    }

    boolean readIncoming(Intent it) {
        if (it == null) return false;
        String a = it.getAction();
        Uri u = null;
        if (Intent.ACTION_VIEW.equals(a)) u = it.getData();
        else if (Intent.ACTION_SEND.equals(a)) { android.os.Parcelable p = it.getParcelableExtra(Intent.EXTRA_STREAM); if (p instanceof Uri) u = (Uri) p; }
        if (u == null) return false;
        try {
            InputStream in = getContentResolver().openInputStream(u);
            ByteArrayOutputStream bo = new ByteArrayOutputStream();
            byte[] buf = new byte[65536]; int n;
            while ((n = in.read(buf)) > 0) bo.write(buf, 0, n);
            in.close();
            inBytes = bo.toByteArray();
            inMime = getContentResolver().getType(u);
            inName = null;
            try {
                Cursor c = getContentResolver().query(u, null, null, null, null);
                if (c != null) { if (c.moveToFirst()) { int k = c.getColumnIndex(OpenableColumns.DISPLAY_NAME); if (k >= 0) inName = c.getString(k); } c.close(); }
            } catch (Throwable t) { }
            if (inName == null) { inName = u.getLastPathSegment(); if (inName == null) inName = "document"; }
            return true;
        } catch (Throwable t) {
            Toast.makeText(this, "Could not open the file: " + t.getMessage(), Toast.LENGTH_LONG).show();
            return false;
        }
    }

    @Override
    public void onBackPressed() {
        web.evaluateJavascript("window.dzBack ? dzBack() : 'exit'", new ValueCallback<String>() {
            public void onReceiveValue(String v) { if (v == null || v.contains("exit")) finish(); }
        });
    }

    @Override
    protected void onActivityResult(int req, int res, Intent data) {
        if (req != REQ_FILE) { super.onActivityResult(req, res, data); return; }
        if (fileCb == null) return;
        Uri[] r = null;
        if (res == RESULT_OK && data != null) {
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
                String mime = mimeOf(path);
                return new WebResourceResponse(mime, "UTF-8", 200, "OK", h, in);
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
            if (inBytes != null) v.evaluateJavascript("window.dzIncoming && dzIncoming()", null);
        }
    }

    class Chrome extends WebChromeClient {
        @Override
        public boolean onShowFileChooser(WebView v, ValueCallback<Uri[]> cb, FileChooserParams p) {
            if (fileCb != null) fileCb.onReceiveValue(null);
            fileCb = cb;
            Intent i = new Intent(Intent.ACTION_GET_CONTENT);
            i.addCategory(Intent.CATEGORY_OPENABLE);
            i.setType("*/*");
            if (p != null && p.getMode() == FileChooserParams.MODE_OPEN_MULTIPLE) i.putExtra(Intent.EXTRA_ALLOW_MULTIPLE, true);
            try {
                startActivityForResult(Intent.createChooser(i, "Choose file"), REQ_FILE);
            } catch (ActivityNotFoundException e) {
                fileCb = null;
                return false;
            }
            return true;
        }
    }

    /** Called from JavaScript as window.DzAndroid. */
    class Bridge {
        @JavascriptInterface
        public int begin(String name, String mime) {
            try {
                int id = nextId++;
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
            try { OutputStream o = outs.remove(id); if (o != null) o.close(); lastSaved = outUris.remove(id); return outPaths.remove(id); }
            catch (Throwable t) { return ""; }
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

        @JavascriptInterface
        public String incomingName() { return inBytes == null ? "" : inName; }

        @JavascriptInterface
        public String incomingMime() { return inMime == null ? "" : inMime; }

        @JavascriptInterface
        public int incomingSize() { return inBytes == null ? 0 : inBytes.length; }

        @JavascriptInterface
        public String incomingChunk(int off, int len) {
            if (inBytes == null || off >= inBytes.length) return "";
            int n = Math.min(len, inBytes.length - off);
            byte[] part = new byte[n];
            System.arraycopy(inBytes, off, part, 0, n);
            return Base64.encodeToString(part, Base64.NO_WRAP);
        }

        @JavascriptInterface
        public void incomingDone() { inBytes = null; }
    }
}
