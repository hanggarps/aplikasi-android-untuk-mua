package id.muajadwal;

import android.Manifest;
import android.app.Activity;
import android.content.ContentResolver;
import android.content.ContentValues;
import android.content.Context;
import android.content.Intent;
import android.content.BroadcastReceiver;
import android.content.ComponentName;
import android.content.IntentFilter;
import android.content.pm.PackageManager;
import android.content.pm.ResolveInfo;
import android.graphics.Bitmap;
import android.graphics.Canvas;
import android.graphics.Color;
import android.graphics.drawable.Drawable;
import android.provider.Settings;
import android.view.View;
import android.database.Cursor;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.os.Environment;
import android.print.PrintAttributes;
import android.print.PrintDocumentAdapter;
import android.print.PrintManager;
import android.provider.MediaStore;
import android.provider.OpenableColumns;
import android.util.Base64;
import android.webkit.JavascriptInterface;
import android.webkit.WebResourceRequest;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.Toast;

import org.json.JSONArray;
import org.json.JSONObject;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.io.OutputStream;
import java.nio.charset.StandardCharsets;
import java.util.List;

/**
 * Wadah aplikasi: tampilan dibuat dengan HTML/JS (assets/index.html),
 * sedangkan penyimpanan file dan cetak invoice ditangani di sini.
 *
 * Data utama: file data.json di penyimpanan internal aplikasi.
 * Cadangan: Database_Customer.xlsx dan Database_Jadwal.xlsx
 * di folder Documents/MUA Jadwal di memori HP, ditulis ulang setiap ada perubahan.
 */
public class MainActivity extends Activity {

    static final String FOLDER = "MUA Jadwal";
    static final int REQ_PICK = 11;
    static final String XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

    WebView web;

    @Override
    protected void onCreate(Bundle state) {
        super.onCreate(state);
        web = new WebView(this);
        WebSettings s = web.getSettings();
        s.setJavaScriptEnabled(true);
        s.setDomStorageEnabled(true);
        s.setAllowFileAccess(true);
        s.setTextZoom(100);
        web.addJavascriptInterface(new Bridge(this), "Android");
        web.setWebViewClient(new WebViewClient() {
            @Override
            public boolean shouldOverrideUrlLoading(WebView v, WebResourceRequest r) {
                Uri u = r.getUrl();
                if ("file".equals(u.getScheme())) return false;
                openExternal(u.toString());
                return true;
            }
        });
        setContentView(web);
        if (Build.VERSION.SDK_INT < 29 &&
                checkSelfPermission(Manifest.permission.WRITE_EXTERNAL_STORAGE) != PackageManager.PERMISSION_GRANTED) {
            requestPermissions(new String[]{Manifest.permission.WRITE_EXTERNAL_STORAGE}, 1);
        }
        IntentFilter pf = new IntentFilter();
        pf.addAction(Intent.ACTION_PACKAGE_ADDED);
        pf.addAction(Intent.ACTION_PACKAGE_REMOVED);
        pf.addAction(Intent.ACTION_PACKAGE_CHANGED);
        pf.addDataScheme("package");
        if (Build.VERSION.SDK_INT >= 33) registerReceiver(pkgReceiver, pf, Context.RECEIVER_EXPORTED);
        else registerReceiver(pkgReceiver, pf);
        web.loadUrl("file:///android_asset/index.html");
    }

    final BroadcastReceiver pkgReceiver = new BroadcastReceiver() {
        @Override
        public void onReceive(Context c, Intent i) { appsJson = null; sendApps(); }
    };

    @Override
    protected void onDestroy() {
        try { unregisterReceiver(pkgReceiver); } catch (Exception ignored) {}
        super.onDestroy();
    }

    @Override
    protected void onNewIntent(Intent intent) {
        super.onNewIntent(intent);
        if (intent != null && intent.hasCategory(Intent.CATEGORY_HOME)) {
            web.evaluateJavascript("window.goHome && window.goHome()", null);
        }
    }

    @Override
    protected void onResume() {
        super.onResume();
        if (web != null) web.evaluateJavascript("window.onResumeApp && window.onResumeApp()", null);
    }

    @Override
    public void onBackPressed() {
        web.evaluateJavascript("window.onBack ? window.onBack() : false", v -> {
            if (!"true".equals(v) && !isDefaultHome()) MainActivity.super.onBackPressed();
        });
    }

    boolean isDefaultHome() {
        Intent i = new Intent(Intent.ACTION_MAIN).addCategory(Intent.CATEGORY_HOME);
        ResolveInfo r = getPackageManager().resolveActivity(i, PackageManager.MATCH_DEFAULT_ONLY);
        return r != null && r.activityInfo != null && getPackageName().equals(r.activityInfo.packageName);
    }

    // ---------- Daftar aplikasi untuk launcher ----------

    volatile String appsJson = null;

    void sendApps() {
        new Thread(() -> {
            String js = appsJson;
            if (js == null) {
                js = buildApps();
                appsJson = js;
            }
            final String out = js;
            web.post(() -> web.evaluateJavascript("window.onApps && window.onApps(" + out + ")", null));
        }).start();
    }

    String buildApps() {
        JSONArray arr = new JSONArray();
        PackageManager pm = getPackageManager();
        Intent main = new Intent(Intent.ACTION_MAIN).addCategory(Intent.CATEGORY_LAUNCHER);
        List<ResolveInfo> list = pm.queryIntentActivities(main, 0);
        int size = 128;
        for (ResolveInfo r : list) {
            try {
                if (getPackageName().equals(r.activityInfo.packageName)) continue;
                JSONObject o = new JSONObject();
                o.put("pkg", r.activityInfo.packageName);
                o.put("cls", r.activityInfo.name);
                o.put("label", String.valueOf(r.loadLabel(pm)));
                Drawable d = r.loadIcon(pm);
                Bitmap b = Bitmap.createBitmap(size, size, Bitmap.Config.ARGB_8888);
                Canvas c = new Canvas(b);
                d.setBounds(0, 0, size, size);
                d.draw(c);
                ByteArrayOutputStream bo = new ByteArrayOutputStream();
                b.compress(Bitmap.CompressFormat.PNG, 100, bo);
                b.recycle();
                o.put("icon", "data:image/png;base64," + Base64.encodeToString(bo.toByteArray(), Base64.NO_WRAP));
                arr.put(o);
            } catch (Exception ignored) {}
        }
        return arr.toString();
    }

    void openExternal(String url) {
        try {
            startActivity(new Intent(Intent.ACTION_VIEW, Uri.parse(url)));
        } catch (Exception e) {
            Toast.makeText(this, "Tidak ada aplikasi untuk membuka tautan ini", Toast.LENGTH_SHORT).show();
        }
    }

    // ---------- File internal ----------

    File dataFile() { return new File(getFilesDir(), "data.json"); }

    static String readAll(InputStream in) throws Exception {
        return new String(readBytes(in), StandardCharsets.UTF_8);
    }

    static byte[] readBytes(InputStream in) throws Exception {
        ByteArrayOutputStream bo = new ByteArrayOutputStream();
        byte[] b = new byte[16384];
        int n;
        while ((n = in.read(b)) > 0) bo.write(b, 0, n);
        in.close();
        return bo.toByteArray();
    }

    // ---------- Excel di folder Documents ----------

    String writeDocument(String name, byte[] bytes) throws Exception {
        if (Build.VERSION.SDK_INT >= 29) {
            ContentResolver cr = getContentResolver();
            Uri col = MediaStore.Files.getContentUri("external");
            String rel = Environment.DIRECTORY_DOCUMENTS + "/" + FOLDER + "/";
            Uri target = null;
            try (Cursor c = cr.query(col, new String[]{MediaStore.MediaColumns._ID},
                    MediaStore.MediaColumns.RELATIVE_PATH + "=? AND " + MediaStore.MediaColumns.DISPLAY_NAME + "=?",
                    new String[]{rel, name}, null)) {
                if (c != null && c.moveToFirst()) target = Uri.withAppendedPath(col, String.valueOf(c.getLong(0)));
            }
            if (target == null) {
                ContentValues v = new ContentValues();
                v.put(MediaStore.MediaColumns.DISPLAY_NAME, name);
                v.put(MediaStore.MediaColumns.MIME_TYPE, XLSX);
                v.put(MediaStore.MediaColumns.RELATIVE_PATH, rel);
                target = cr.insert(col, v);
            }
            if (target == null) throw new Exception("Gagal membuat file");
            try (OutputStream o = cr.openOutputStream(target, "wt")) {
                o.write(bytes);
            }
            return "Documents/" + FOLDER + "/" + name;
        } else {
            File dir = new File(Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOCUMENTS), FOLDER);
            if (!dir.exists() && !dir.mkdirs()) throw new Exception("Izin penyimpanan belum diberikan");
            File f = new File(dir, name);
            try (FileOutputStream o = new FileOutputStream(f)) {
                o.write(bytes);
            }
            return f.getAbsolutePath();
        }
    }

    @Override
    protected void onActivityResult(int req, int res, Intent data) {
        super.onActivityResult(req, res, data);
        if (req != REQ_PICK) return;
        JSONArray out = new JSONArray();
        try {
            if (res == RESULT_OK && data != null) {
                if (data.getClipData() != null) {
                    for (int i = 0; i < data.getClipData().getItemCount(); i++)
                        out.put(readPicked(data.getClipData().getItemAt(i).getUri()));
                } else if (data.getData() != null) {
                    out.put(readPicked(data.getData()));
                }
            }
        } catch (Exception e) {
            Toast.makeText(this, "Gagal membaca file: " + e.getMessage(), Toast.LENGTH_LONG).show();
        }
        web.evaluateJavascript("window.onExcelPicked && window.onExcelPicked(" + out + ")", null);
    }

    JSONObject readPicked(Uri u) throws Exception {
        String name = "file.xlsx";
        try (Cursor c = getContentResolver().query(u, new String[]{OpenableColumns.DISPLAY_NAME}, null, null, null)) {
            if (c != null && c.moveToFirst()) name = c.getString(0);
        }
        byte[] b = readBytes(getContentResolver().openInputStream(u));
        JSONObject o = new JSONObject();
        o.put("name", name);
        o.put("b64", Base64.encodeToString(b, Base64.NO_WRAP));
        return o;
    }

    // ---------- Jembatan ke JavaScript ----------

    class Bridge {
        final Context ctx;
        Bridge(Context c) { ctx = c; }

        @JavascriptInterface
        public String loadData() {
            try {
                File f = dataFile();
                if (!f.exists()) {
                    File prev = new File(getFilesDir(), "data.prev.json");
                    if (!prev.exists()) return "";
                    f = prev;
                }
                return readAll(new FileInputStream(f));
            } catch (Exception e) {
                return "";
            }
        }

        @JavascriptInterface
        public synchronized String saveData(String json) {
            try {
                File f = dataFile();
                File tmp = new File(getFilesDir(), "data.tmp");
                try (FileOutputStream o = new FileOutputStream(tmp)) {
                    o.write(json.getBytes(StandardCharsets.UTF_8));
                    o.getFD().sync();
                }
                if (f.exists()) {
                    File prev = new File(getFilesDir(), "data.prev.json");
                    prev.delete();
                    f.renameTo(prev);
                }
                if (!tmp.renameTo(f)) throw new Exception("rename");
                return "OK";
            } catch (Exception e) {
                return "ERR:" + e.getMessage();
            }
        }

        @JavascriptInterface
        public synchronized String writeExcel(String name, String b64) {
            try {
                return writeDocument(name, Base64.decode(b64, Base64.DEFAULT));
            } catch (Exception e) {
                return "ERR:" + e.getMessage();
            }
        }

        @JavascriptInterface
        public void pickExcel() {
            runOnUiThread(() -> {
                Intent i = new Intent(Intent.ACTION_OPEN_DOCUMENT);
                i.addCategory(Intent.CATEGORY_OPENABLE);
                i.setType("*/*");
                i.putExtra(Intent.EXTRA_MIME_TYPES, new String[]{XLSX, "application/vnd.ms-excel", "application/octet-stream"});
                i.putExtra(Intent.EXTRA_ALLOW_MULTIPLE, true);
                try {
                    startActivityForResult(i, REQ_PICK);
                } catch (Exception e) {
                    Toast.makeText(ctx, "Pemilih file tidak tersedia", Toast.LENGTH_SHORT).show();
                }
            });
        }

        @JavascriptInterface
        public void printPage(String title) {
            runOnUiThread(() -> {
                PrintManager pm = (PrintManager) getSystemService(Context.PRINT_SERVICE);
                PrintDocumentAdapter a = web.createPrintDocumentAdapter(title);
                pm.print(title, a, new PrintAttributes.Builder()
                        .setMediaSize(PrintAttributes.MediaSize.ISO_A4).build());
            });
        }

        @JavascriptInterface
        public void openUrl(String url) {
            runOnUiThread(() -> openExternal(url));
        }

        @JavascriptInterface
        public void requestApps() { sendApps(); }

        @JavascriptInterface
        public void launchApp(String pkg, String cls) {
            runOnUiThread(() -> {
                try {
                    Intent i = new Intent(Intent.ACTION_MAIN).addCategory(Intent.CATEGORY_LAUNCHER);
                    i.setComponent(new ComponentName(pkg, cls));
                    i.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK | Intent.FLAG_ACTIVITY_RESET_TASK_IF_NEEDED);
                    startActivity(i);
                } catch (Exception e) {
                    Intent i = getPackageManager().getLaunchIntentForPackage(pkg);
                    if (i != null) startActivity(i);
                    else Toast.makeText(ctx, "Aplikasi tidak bisa dibuka", Toast.LENGTH_SHORT).show();
                }
            });
        }

        @JavascriptInterface
        public void appInfo(String pkg) {
            runOnUiThread(() -> {
                try {
                    startActivity(new Intent(Settings.ACTION_APPLICATION_DETAILS_SETTINGS, Uri.parse("package:" + pkg)));
                } catch (Exception ignored) {}
            });
        }

        @JavascriptInterface
        public boolean isDefaultLauncher() { return isDefaultHome(); }

        @JavascriptInterface
        public void openHomeSettings() {
            runOnUiThread(() -> {
                try {
                    startActivity(new Intent(Settings.ACTION_HOME_SETTINGS));
                } catch (Exception e) {
                    startActivity(new Intent(Settings.ACTION_SETTINGS));
                }
            });
        }

        @JavascriptInterface
        public void setStatusBar(String color, boolean lightBg) {
            runOnUiThread(() -> {
                try {
                    getWindow().setStatusBarColor(Color.parseColor(color));
                    View dv = getWindow().getDecorView();
                    int f = dv.getSystemUiVisibility();
                    f = lightBg ? (f | View.SYSTEM_UI_FLAG_LIGHT_STATUS_BAR) : (f & ~View.SYSTEM_UI_FLAG_LIGHT_STATUS_BAR);
                    dv.setSystemUiVisibility(f);
                } catch (Exception ignored) {}
            });
        }

        @JavascriptInterface
        public void toast(String msg) {
            runOnUiThread(() -> Toast.makeText(ctx, msg, Toast.LENGTH_SHORT).show());
        }
    }
}
