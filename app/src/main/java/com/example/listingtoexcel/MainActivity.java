package com.example.listingtoexcel;

import android.app.Activity;
import android.content.ContentValues;
import android.net.Uri;
import android.graphics.Bitmap;
import android.os.Build;
import android.os.Handler;
import android.os.Looper;
import android.os.Bundle;
import android.os.Environment;
import android.provider.MediaStore;
import android.util.Base64;
import android.view.View;
import android.view.ViewGroup;
import android.webkit.CookieManager;
import android.webkit.JavascriptInterface;
import android.webkit.WebResourceRequest;
import android.webkit.WebResourceResponse;
import android.webkit.WebViewClient;
import android.webkit.WebChromeClient;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.widget.LinearLayout;
import android.widget.Toast;
import org.json.JSONTokener;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.io.OutputStream;
import java.net.CookieHandler;
import java.net.HttpURLConnection;
import java.net.URL;

public class MainActivity extends Activity {
    private WebView web;
    private static final String UA =
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36";

    private WebView fw;                    // real browser used to load eBay pages
    private String curId = null;
    private int curStatus = 200;
    private final Handler h = new Handler(Looper.getMainLooper());
    private Runnable timeoutR;

    @Override
    protected void onCreate(Bundle b) {
        super.onCreate(b);
        CookieHandler.setDefault(new java.net.CookieManager());
        LinearLayout root = new LinearLayout(this);
        root.setOrientation(LinearLayout.VERTICAL);

        web = new WebView(this);
        WebSettings s = web.getSettings();
        s.setJavaScriptEnabled(true);
        s.setDomStorageEnabled(true);
        web.setKeepScreenOn(true);
        web.setWebChromeClient(new WebChromeClient());
        web.addJavascriptInterface(new Bridge(), "Android");
        root.addView(web, new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, 0, 1f));

        fw = new WebView(this);
        WebSettings f = fw.getSettings();
        f.setJavaScriptEnabled(true);
        f.setDomStorageEnabled(true);
        f.setUserAgentString(UA);                 // desktop layout so selectors match
        f.setUseWideViewPort(true);
        f.setLoadWithOverviewMode(true);
        CookieManager.getInstance().setAcceptCookie(true);
        CookieManager.getInstance().setAcceptThirdPartyCookies(fw, true);
        fw.setWebChromeClient(new WebChromeClient());
        fw.setWebViewClient(new WebViewClient() {
            @Override public void onPageFinished(WebView v, final String u) {
                if (curId == null || "about:blank".equals(u)) return;
                final String idNow = curId;
                h.postDelayed(new Runnable() { public void run() { if (idNow.equals(curId)) grab(); } }, 1800);
            }
            @Override public void onReceivedHttpError(WebView v, WebResourceRequest r, WebResourceResponse resp) {
                if (r.isForMainFrame()) curStatus = resp.getStatusCode();
            }
        });
        root.addView(fw, new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, 0, 1f));   // browser visible in the app

        setContentView(root);
        web.loadUrl("file:///android_asset/index.html");
    }

    private boolean browserShown = true;
    private void setBrowserShown(boolean show) {
        browserShown = show;
        LinearLayout.LayoutParams lp = (LinearLayout.LayoutParams) fw.getLayoutParams();
        if (show) { lp.height = 0; lp.weight = 1f; } else { lp.height = 2; lp.weight = 0f; }
        fw.setLayoutParams(lp);
    }

    private void loadInBrowser(String id, String url) {
        curId = id; curStatus = 200;
        timeoutR = new Runnable() { public void run() { if (curId != null) grab(); } };
        h.postDelayed(timeoutR, 45000);
        fw.loadUrl(url);
    }

    private void grab() {
        fw.evaluateJavascript("document.documentElement.outerHTML", new android.webkit.ValueCallback<String>() {
            public void onReceiveValue(String value) {
                String html = "";
                try { Object o = new JSONTokener(value).nextValue(); if (o instanceof String) html = (String) o; } catch (Exception e) {}
                deliver(html);
            }
        });
    }

    private void deliver(String html) {
        if (curId == null) return;
        String id = curId; curId = null;
        if (timeoutR != null) h.removeCallbacks(timeoutR);
        String b64 = Base64.encodeToString(html.getBytes(java.nio.charset.Charset.forName("UTF-8")), Base64.NO_WRAP);
        String finalUrl = fw.getUrl() == null ? "" : fw.getUrl();
        web.evaluateJavascript("window.__fetchDone('" + id + "'," + curStatus + ",'" + jsEsc(finalUrl) + "','" + b64 + "')", null);
    }

    private static String jsEsc(String s) {
        return s.replace("\\", "\\\\").replace("'", "\\'");
    }

    class Bridge {
        @JavascriptInterface
        public void fetchAsync(final String id, final String url) {
            runOnUiThread(new Runnable() { public void run() { loadInBrowser(id, url); } });
        }

        @JavascriptInterface
        public void toggleBrowser() {
            runOnUiThread(new Runnable() { public void run() { setBrowserShown(!browserShown); } });
        }

        @JavascriptInterface
        public String saveFile(String name, String base64) {
            try {
                byte[] data = Base64.decode(base64, Base64.DEFAULT);
                String msg;
                if (Build.VERSION.SDK_INT >= 29) {
                    ContentValues v = new ContentValues();
                    v.put(MediaStore.Downloads.DISPLAY_NAME, name);
                    v.put(MediaStore.Downloads.MIME_TYPE, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
                    v.put(MediaStore.Downloads.RELATIVE_PATH, "Download");
                    Uri uri = getContentResolver().insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, v);
                    OutputStream os = getContentResolver().openOutputStream(uri);
                    os.write(data);
                    os.close();
                    msg = "Saved to Downloads/" + name;
                } else {
                    File dir = getExternalFilesDir(Environment.DIRECTORY_DOWNLOADS);
                    dir.mkdirs();
                    File f = new File(dir, name);
                    FileOutputStream fo = new FileOutputStream(f);
                    fo.write(data);
                    fo.close();
                    msg = "Saved to " + f.getAbsolutePath();
                }
                final String m = msg;
                runOnUiThread(new Runnable() { public void run() {
                    Toast.makeText(MainActivity.this, m, Toast.LENGTH_LONG).show(); } });
                return msg;
            } catch (Exception e) {
                return "ERROR: " + e;
            }
        }
    }
}
