package com.yelv.thesisformatter;

import android.Manifest;
import android.app.Activity;
import android.app.AlertDialog;
import android.app.Dialog;
import android.content.ContentValues;
import android.content.Intent;
import android.content.SharedPreferences;
import android.content.res.ColorStateList;
import android.content.pm.PackageManager;
import android.graphics.Color;
import android.graphics.drawable.ColorDrawable;
import android.graphics.Typeface;
import android.media.MediaScannerConnection;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.os.Environment;
import android.os.Handler;
import android.os.Looper;
import android.provider.MediaStore;
import android.util.DisplayMetrics;
import android.util.Log;
import android.util.TypedValue;
import android.view.Gravity;
import android.view.View;
import android.view.ViewGroup;
import android.view.Window;
import android.view.WindowManager;
import android.view.animation.DecelerateInterpolator;
import android.webkit.DownloadListener;
import android.webkit.URLUtil;
import android.webkit.ValueCallback;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceError;
import android.webkit.WebResourceRequest;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.FrameLayout;
import android.widget.ImageView;
import android.widget.LinearLayout;
import android.widget.ProgressBar;
import android.widget.TextView;
import android.widget.Toast;

import org.json.JSONObject;

import com.chaquo.python.PyObject;
import com.chaquo.python.Python;
import com.chaquo.python.android.AndroidPlatform;

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.net.HttpURLConnection;
import java.net.URL;
import java.net.URLDecoder;
import java.util.Locale;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

public class MainActivity extends Activity {
    private static final String TAG = "YeLv";
    private static final int REQUEST_FILE = 1001;
    private static final int REQUEST_STORAGE = 1002;
    private static final int ASSETS_VERSION = 37;
    private static final String DOWNLOAD_SUBDIR = "页律论文排版";

    private static volatile int serverPort = 0;

    private final Handler main = new Handler(Looper.getMainLooper());
    private WebView webView;
    private FrameLayout root;
    private View splash;
    private ValueCallback<Uri[]> filePathCallback;
    private String pendingDownloadUrl;
    private boolean backPending;

    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);

        getWindow().setStatusBarColor(Color.parseColor("#142D3B"));
        getWindow().setNavigationBarColor(Color.parseColor("#142D3B"));

        root = new FrameLayout(this);
        root.setBackgroundColor(Color.parseColor("#F4EFE5"));
        webView = new WebView(this);
        webView.setBackgroundColor(Color.WHITE);
        webView.setAlpha(0f);
        root.addView(webView, new FrameLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.MATCH_PARENT));

        buildSplash();
        setContentView(root);

        configureWebView();
        startBackend();
    }

    private int dp(int value) {
        return Math.round(TypedValue.applyDimension(TypedValue.COMPLEX_UNIT_DIP, value, getResources().getDisplayMetrics()));
    }

    private void buildSplash() {
        FrameLayout overlay = new FrameLayout(this);
        overlay.setBackgroundColor(Color.parseColor("#F4EFE5"));

        LinearLayout box = new LinearLayout(this);
        box.setOrientation(LinearLayout.VERTICAL);
        box.setGravity(Gravity.CENTER_HORIZONTAL);

        ImageView icon = new ImageView(this);
        icon.setImageResource(R.mipmap.ic_launcher);
        int iconSize = dp(78);
        box.addView(icon, new LinearLayout.LayoutParams(iconSize, iconSize));

        TextView title = new TextView(this);
        title.setText("页律 · 论文排版");
        title.setTextColor(Color.parseColor("#142D3B"));
        title.setTextSize(TypedValue.COMPLEX_UNIT_SP, 22);
        title.setTypeface(Typeface.DEFAULT_BOLD);
        title.setGravity(Gravity.CENTER);
        LinearLayout.LayoutParams titleParams = new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.WRAP_CONTENT, ViewGroup.LayoutParams.WRAP_CONTENT);
        titleParams.topMargin = dp(18);
        box.addView(title, titleParams);

        TextView subtitle = new TextView(this);
        subtitle.setText("正在启动本地排版引擎…");
        subtitle.setTextColor(Color.parseColor("#5A6D75"));
        subtitle.setTextSize(TypedValue.COMPLEX_UNIT_SP, 13);
        subtitle.setGravity(Gravity.CENTER);
        LinearLayout.LayoutParams subtitleParams = new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.WRAP_CONTENT, ViewGroup.LayoutParams.WRAP_CONTENT);
        subtitleParams.topMargin = dp(8);
        box.addView(subtitle, subtitleParams);

        ProgressBar bar = new ProgressBar(this);
        bar.setIndeterminate(true);
        bar.setIndeterminateTintList(ColorStateList.valueOf(Color.parseColor("#B0472C")));
        LinearLayout.LayoutParams barParams = new LinearLayout.LayoutParams(dp(30), dp(30));
        barParams.topMargin = dp(26);
        box.addView(bar, barParams);

        box.setAlpha(0f);
        box.setTranslationY(dp(12));
        box.animate().alpha(1f).translationY(0f).setDuration(380)
                .setInterpolator(new DecelerateInterpolator()).start();

        overlay.addView(box, new FrameLayout.LayoutParams(
                ViewGroup.LayoutParams.WRAP_CONTENT, ViewGroup.LayoutParams.WRAP_CONTENT, Gravity.CENTER));
        root.addView(overlay, new FrameLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.MATCH_PARENT));
        splash = overlay;
    }

    private void revealPage() {
        if (webView != null && webView.getAlpha() < 1f) {
            webView.animate().alpha(1f).setDuration(320)
                    .setInterpolator(new DecelerateInterpolator()).start();
        }
        final View current = splash;
        if (current != null) {
            splash = null;
            current.animate().alpha(0f).setDuration(240).withEndAction(new Runnable() {
                @Override
                public void run() {
                    current.setVisibility(View.GONE);
                }
            }).start();
        }
    }

    private void hideSplash() {
        final View current = splash;
        splash = null;
        if (current != null) {
            current.setVisibility(View.GONE);
        }
        if (webView != null) {
            webView.setAlpha(1f);
        }
    }

    private void configureWebView() {
        WebSettings settings = webView.getSettings();
        settings.setJavaScriptEnabled(true);
        settings.setDomStorageEnabled(false);
        settings.setDatabaseEnabled(false);
        settings.setGeolocationEnabled(false);
        settings.setJavaScriptCanOpenWindowsAutomatically(false);
        settings.setSupportMultipleWindows(false);
        settings.setMediaPlaybackRequiresUserGesture(true);
        settings.setAllowFileAccess(false);
        settings.setAllowContentAccess(true);
        settings.setLoadWithOverviewMode(true);
        settings.setUseWideViewPort(true);
        settings.setBuiltInZoomControls(false);
        settings.setDisplayZoomControls(false);

        webView.setWebViewClient(new WebViewClient() {
            @Override
            public boolean shouldOverrideUrlLoading(WebView view, WebResourceRequest request) {
                return handleUrl(request.getUrl().toString());
            }

            @Override
            public void onPageFinished(WebView view, String url) {
                revealPage();
            }

            @Override
            public void onReceivedError(WebView view, WebResourceRequest request, WebResourceError error) {
                if (request.isForMainFrame()) {
                    hideSplash();
                    showLoadError(String.valueOf(error.getDescription()));
                }
            }
        });

        webView.setWebChromeClient(new WebChromeClient() {
            @Override
            public boolean onShowFileChooser(WebView view, ValueCallback<Uri[]> callback,
                                             FileChooserParams params) {
                if (filePathCallback != null) {
                    filePathCallback.onReceiveValue(null);
                }
                filePathCallback = callback;
                Intent intent = new Intent(Intent.ACTION_OPEN_DOCUMENT);
                intent.addCategory(Intent.CATEGORY_OPENABLE);
                intent.setType("*/*");
                try {
                    startActivityForResult(intent, REQUEST_FILE);
                    return true;
                } catch (Exception e) {
                    filePathCallback = null;
                    Toast.makeText(MainActivity.this, "无法打开文件选择器", Toast.LENGTH_SHORT).show();
                    return false;
                }
            }
        });

        webView.setDownloadListener(new DownloadListener() {
            @Override
            public void onDownloadStart(String url, String userAgent, String contentDisposition,
                                        String mimetype, long contentLength) {
                startDownload(url);
            }
        });
    }

    private void startBackend() {
        final int readyPort = serverPort;
        if (readyPort > 0) {
            webView.loadUrl("http://127.0.0.1:" + readyPort + "/");
            return;
        }
        try {
            if (!Python.isStarted()) {
                Python.start(new AndroidPlatform(getApplicationContext()));
            }
        } catch (Throwable t) {
            Log.e(TAG, "Python start failed", t);
            showFatal("内置 Python 运行时启动失败：" + t);
            return;
        }
        new Thread(new Runnable() {
            @Override
            public void run() {
                try {
                    String resources = ensureAssets();
                    File runtime = new File(getFilesDir(), "runtime");
                    if (!runtime.exists() && !runtime.mkdirs()) {
                        throw new IOException("无法创建运行目录");
                    }
                    PyObject entry = Python.getInstance().getModule("android_entry");
                    final int port = entry.callAttr("start", resources, runtime.getAbsolutePath())
                            .toJava(int.class);
                    serverPort = port;
                    Log.i(TAG, "Backend ready on port " + port);
                    main.post(new Runnable() {
                        @Override
                        public void run() {
                            if (webView != null) {
                                webView.loadUrl("http://127.0.0.1:" + port + "/");
                            }
                        }
                    });
                } catch (final Throwable t) {
                    Log.e(TAG, "Backend start failed", t);
                    main.post(new Runnable() {
                        @Override
                        public void run() {
                            showFatal("排版服务启动失败：" + t);
                        }
                    });
                }
            }
        }, "yelv-backend").start();
    }

    private String ensureAssets() throws IOException {
        File target = new File(getFilesDir(), "app_resources");
        SharedPreferences prefs = getSharedPreferences("yelv", MODE_PRIVATE);
        if (prefs.getInt("assets_version", 0) == ASSETS_VERSION && target.isDirectory()) {
            return target.getAbsolutePath();
        }
        deleteRecursively(target);
        copyAssetTree("app", target);
        prefs.edit().putInt("assets_version", ASSETS_VERSION).apply();
        return target.getAbsolutePath();
    }

    private void copyAssetTree(String assetPath, File destDir) throws IOException {
        String[] children = getAssets().list(assetPath);
        if (children == null || children.length == 0) {
            copyAssetFile(assetPath, destDir);
            return;
        }
        if (!destDir.exists() && !destDir.mkdirs()) {
            throw new IOException("无法创建资源目录：" + destDir);
        }
        for (String child : children) {
            String childPath = assetPath + "/" + child;
            String[] grandChildren = getAssets().list(childPath);
            File dest = new File(destDir, child);
            if (grandChildren != null && grandChildren.length > 0) {
                copyAssetTree(childPath, dest);
            } else {
                copyAssetFile(childPath, dest);
            }
        }
    }

    private void copyAssetFile(String assetPath, File dest) throws IOException {
        File parent = dest.getParentFile();
        if (parent != null && !parent.exists() && !parent.mkdirs()) {
            throw new IOException("无法创建目录：" + parent);
        }
        try (InputStream in = getAssets().open(assetPath);
             OutputStream out = new FileOutputStream(dest)) {
            copyStream(in, out);
        }
    }

    private static void deleteRecursively(File file) {
        if (file == null || !file.exists()) {
            return;
        }
        File[] children = file.listFiles();
        if (children != null) {
            for (File child : children) {
                deleteRecursively(child);
            }
        }
        //noinspection ResultOfMethodCallIgnored
        file.delete();
    }

    private static void copyStream(InputStream in, OutputStream out) throws IOException {
        byte[] buffer = new byte[64 * 1024];
        int read;
        while ((read = in.read(buffer)) != -1) {
            out.write(buffer, 0, read);
        }
        out.flush();
    }

    private boolean handleUrl(String url) {
        Uri uri = Uri.parse(url);
        String scheme = uri.getScheme();
        if (scheme == null) {
            return false;
        }
        if (!"http".equals(scheme) && !"https".equals(scheme)) {
            try {
                startActivity(new Intent(Intent.ACTION_VIEW, uri));
            } catch (Exception ignored) {
            }
            return true;
        }
        String host = uri.getHost();
        boolean local = "127.0.0.1".equals(host) || "localhost".equals(host);
        if (local) {
            String path = uri.getPath() == null ? "" : uri.getPath();
            if (path.startsWith("/api/download/") || path.startsWith("/api/samples/") || path.startsWith("/api/pdf/") || path.startsWith("/api/custom/export/")) {
                startDownload(url);
                return true;
            }
            return false;
        }
        try {
            startActivity(new Intent(Intent.ACTION_VIEW, uri));
        } catch (Exception ignored) {
        }
        return true;
    }

    private void startDownload(String url) {
        if (Build.VERSION.SDK_INT < Build.VERSION_CODES.Q
                && checkSelfPermission(Manifest.permission.WRITE_EXTERNAL_STORAGE)
                != PackageManager.PERMISSION_GRANTED) {
            pendingDownloadUrl = url;
            requestPermissions(new String[]{Manifest.permission.WRITE_EXTERNAL_STORAGE}, REQUEST_STORAGE);
            return;
        }
        downloadFile(url);
    }

    @Override
    public void onRequestPermissionsResult(int requestCode, String[] permissions, int[] grantResults) {
        super.onRequestPermissionsResult(requestCode, permissions, grantResults);
        if (requestCode == REQUEST_STORAGE) {
            if (grantResults.length > 0 && grantResults[0] == PackageManager.PERMISSION_GRANTED
                    && pendingDownloadUrl != null) {
                String url = pendingDownloadUrl;
                pendingDownloadUrl = null;
                downloadFile(url);
            } else {
                pendingDownloadUrl = null;
                Toast.makeText(this, "需要存储权限才能保存到“下载”文件夹", Toast.LENGTH_LONG).show();
            }
        }
    }

    private void downloadFile(final String url) {
        Toast.makeText(this, url.contains("/api/pdf/") ? "正在生成 PDF…" : "开始下载…", Toast.LENGTH_SHORT).show();
        new Thread(new Runnable() {
            @Override
            public void run() {
                HttpURLConnection conn = null;
                try {
                    conn = (HttpURLConnection) new URL(url).openConnection();
                    conn.setConnectTimeout(30_000);
                    conn.setReadTimeout(120_000);
                    int code = conn.getResponseCode();
                    if (code != 200) {
                        throw new IOException("HTTP " + code);
                    }
                    String mime = conn.getContentType();
                    String name = parseFilename(conn.getHeaderField("Content-Disposition"), url, mime);
                    final SavedFile saved;
                    try (InputStream in = conn.getInputStream()) {
                        saved = saveToDownloads(name, mime, in);
                    }
                    main.post(new Runnable() {
                        @Override
                        public void run() {
                            notifyDownloadFinished(url, true);
                            showSavedDialog(saved);
                        }
                    });
                } catch (final Exception e) {
                    Log.e(TAG, "Download failed", e);
                    main.post(new Runnable() {
                        @Override
                        public void run() {
                            notifyDownloadFinished(url, false);
                            Toast.makeText(MainActivity.this, "下载失败：" + e.getMessage(), Toast.LENGTH_LONG).show();
                        }
                    });
                } finally {
                    if (conn != null) {
                        conn.disconnect();
                    }
                }
            }
        }, "yelv-download").start();
    }

    private static final class SavedFile {
        final String name;
        final String mime;
        final Uri uri;
        final String displayPath;

        SavedFile(String name, String mime, Uri uri, String displayPath) {
            this.name = name;
            this.mime = mime;
            this.uri = uri;
            this.displayPath = displayPath;
        }
    }

    private SavedFile saveToDownloads(String name, String mime, InputStream in) throws IOException {
        String resolvedMime = (mime == null || mime.trim().isEmpty() || mime.contains(";"))
                ? guessMime(name, mime) : mime.trim();
        String displayPath = "下载/" + DOWNLOAD_SUBDIR + "/" + name;
        if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.Q) {
            ContentValues values = new ContentValues();
            values.put(MediaStore.Downloads.DISPLAY_NAME, name);
            values.put(MediaStore.Downloads.MIME_TYPE, resolvedMime);
            values.put(MediaStore.Downloads.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS + "/" + DOWNLOAD_SUBDIR);
            values.put(MediaStore.Downloads.IS_PENDING, 1);
            Uri uri = getContentResolver().insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, values);
            if (uri == null) {
                throw new IOException("无法创建下载文件");
            }
            try (OutputStream out = getContentResolver().openOutputStream(uri)) {
                if (out == null) {
                    throw new IOException("无法写入下载文件");
                }
                copyStream(in, out);
            }
            ContentValues done = new ContentValues();
            done.put(MediaStore.Downloads.IS_PENDING, 0);
            getContentResolver().update(uri, done, null, null);
            return new SavedFile(name, resolvedMime, uri, displayPath);
        }
        @SuppressWarnings("deprecation")
        File downloads = Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS);
        File dir = new File(downloads, DOWNLOAD_SUBDIR);
        if (!dir.exists() && !dir.mkdirs()) {
            throw new IOException("无法创建下载目录");
        }
        File dest = new File(dir, name);
        int suffix = 1;
        String stem = name;
        String ext = "";
        int dot = name.lastIndexOf('.');
        if (dot > 0) {
            stem = name.substring(0, dot);
            ext = name.substring(dot);
        }
        while (dest.exists() && suffix < 100) {
            dest = new File(dir, stem + " (" + suffix + ")" + ext);
            suffix++;
        }
        final String savedName = dest.getName();
        try (OutputStream out = new FileOutputStream(dest)) {
            copyStream(in, out);
        }
        MediaScannerConnection.scanFile(this, new String[]{dest.getAbsolutePath()}, new String[]{resolvedMime}, null);
        return new SavedFile(savedName, resolvedMime, null, "下载/" + DOWNLOAD_SUBDIR + "/" + savedName);
    }

    private static String guessMime(String name, String headerMime) {
        if (headerMime != null) {
            String lower = headerMime.toLowerCase(Locale.ROOT);
            int semi = lower.indexOf(';');
            return semi > 0 ? lower.substring(0, semi).trim() : lower.trim();
        }
        String lower = name.toLowerCase(Locale.ROOT);
        if (lower.endsWith(".pdf")) return "application/pdf";
        if (lower.endsWith(".json")) return "application/json";
        if (lower.endsWith(".doc")) return "application/msword";
        return "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    }

    private static String parseFilename(String disposition, String url, String mime) {
        String name = null;
        if (disposition != null) {
            Matcher star = Pattern.compile("filename\\*\\s*=\\s*UTF-8''([^;]+)", Pattern.CASE_INSENSITIVE)
                    .matcher(disposition);
            if (star.find()) {
                try {
                    name = URLDecoder.decode(star.group(1).trim().replace("\"", ""), "UTF-8");
                } catch (Exception ignored) {
                }
            }
            if (name == null) {
                Matcher plain = Pattern.compile("filename\\s*=\\s*\"?([^\";]+)\"?", Pattern.CASE_INSENSITIVE)
                        .matcher(disposition);
                if (plain.find()) {
                    name = plain.group(1).trim();
                }
            }
        }
        if (name == null || name.isEmpty()) {
            if (url != null && url.contains("/api/samples/preview")) {
                return "示例论文_成稿预览.pdf";
            }
            String guessed = URLUtil.guessFileName(url, null, mime);
            String ext = ".docx";
            String lower = mime == null ? "" : mime.toLowerCase(Locale.ROOT);
            if (lower.contains("pdf")) ext = ".pdf";
            else if (lower.contains("json")) ext = ".json";
            else if (lower.contains("msword")) ext = ".doc";
            name = (guessed == null || guessed.isEmpty() ? "页律成稿" : guessed);
            if (!name.contains(".")) {
                name = name + ext;
            }
        }
        name = name.replaceAll("[\\\\/:*?\"<>|\\r\\n\\t]", "_").trim();
        if (name.isEmpty() || ".".equals(name) || "..".equals(name)) {
            name = "页律成稿.docx";
        }
        return name;
    }

    private void notifyDownloadFinished(final String url, final boolean success) {
        if (webView == null || url == null || !url.contains("/api/custom/export/")) return;
        String script = "window.yelvDownloadFinished && window.yelvDownloadFinished("
                + JSONObject.quote(url) + ", " + (success ? "true" : "false") + ")";
        webView.evaluateJavascript(script, null);
    }

    private void showSavedDialog(final SavedFile saved) {
        final Dialog dialog = new Dialog(this);
        dialog.requestWindowFeature(Window.FEATURE_NO_TITLE);
        dialog.setContentView(R.layout.dialog_download_complete);
        dialog.setCanceledOnTouchOutside(true);

        TextView message = dialog.findViewById(R.id.downloadCompleteMessage);
        TextView closeButton = dialog.findViewById(R.id.downloadCompleteClose);
        TextView openButton = dialog.findViewById(R.id.downloadCompleteOpen);
        message.setText("已保存到「" + saved.displayPath + "」");
        closeButton.setOnClickListener(v -> dialog.dismiss());

        if (saved.uri != null) {
            openButton.setOnClickListener(v -> {
                dialog.dismiss();
                try {
                    Intent openIntent = new Intent(Intent.ACTION_VIEW);
                    openIntent.setDataAndType(saved.uri, saved.mime);
                    openIntent.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
                    startActivity(openIntent);
                } catch (Exception e) {
                    Toast.makeText(MainActivity.this, "没有找到可以打开该文件的应用，请到“下载”文件夹查看", Toast.LENGTH_LONG).show();
                }
            });
        } else {
            openButton.setVisibility(View.GONE);
        }

        Window window = dialog.getWindow();
        if (window != null) {
            window.setBackgroundDrawable(new ColorDrawable(Color.TRANSPARENT));
            window.addFlags(WindowManager.LayoutParams.FLAG_DIM_BEHIND);
        }
        dialog.show();
        if (window != null) {
            DisplayMetrics metrics = getResources().getDisplayMetrics();
            int margin = (int) TypedValue.applyDimension(TypedValue.COMPLEX_UNIT_DIP, 36, metrics);
            int maxWidth = (int) TypedValue.applyDimension(TypedValue.COMPLEX_UNIT_DIP, 390, metrics);
            WindowManager.LayoutParams params = window.getAttributes();
            params.width = Math.max(Math.min(metrics.widthPixels - margin, maxWidth), 0);
            params.height = WindowManager.LayoutParams.WRAP_CONTENT;
            params.dimAmount = 0.64f;
            window.setAttributes(params);
        }
    }

    private void showLoadError(String detail) {
        new AlertDialog.Builder(this)
                .setTitle("界面加载失败")
                .setMessage("本机排版界面没有成功加载：" + detail)
                .setPositiveButton("重试", (dialog, which) -> {
                    if (serverPort > 0) {
                        webView.loadUrl("http://127.0.0.1:" + serverPort + "/");
                    } else {
                        recreate();
                    }
                })
                .setNegativeButton("退出", (dialog, which) -> finish())
                .show();
    }

    private void showFatal(String message) {
        hideSplash();
        new AlertDialog.Builder(this)
                .setTitle("无法启动")
                .setMessage(message)
                .setCancelable(false)
                .setPositiveButton("退出", (dialog, which) -> finish())
                .show();
    }

    @Override
    protected void onActivityResult(int requestCode, int resultCode, Intent data) {
        super.onActivityResult(requestCode, resultCode, data);
        if (requestCode == REQUEST_FILE) {
            ValueCallback<Uri[]> callback = filePathCallback;
            filePathCallback = null;
            if (callback != null) {
                callback.onReceiveValue(WebChromeClient.FileChooserParams.parseResult(resultCode, data));
            }
        }
    }

    private void fallbackBack() {
        if (webView != null && webView.canGoBack()) {
            webView.goBack();
        } else {
            super.onBackPressed();
        }
    }

    @Override
    public void onBackPressed() {
        if (webView == null) {
            fallbackBack();
            return;
        }
        if (backPending) return;
        backPending = true;
        webView.evaluateJavascript("(window.yelvHandleBack && window.yelvHandleBack()) ? '1' : '0'", new ValueCallback<String>() {
            @Override
            public void onReceiveValue(String value) {
                backPending = false;
                if (!"1".equals(value)) fallbackBack();
            }
        });
    }

    @Override
    protected void onStart() {
        super.onStart();
        if (webView != null) {
            webView.resumeTimers();
            webView.onResume();
        }
    }

    @Override
    protected void onStop() {
        if (webView != null) {
            webView.onPause();
            webView.pauseTimers();
        }
        super.onStop();
    }

    @Override
    protected void onDestroy() {
        if (webView != null) {
            webView.stopLoading();
            webView.destroy();
            webView = null;
        }
        super.onDestroy();
    }
}
