package id.bejijong.dashboard;

import android.app.Activity;
import android.app.DownloadManager;
import android.content.ActivityNotFoundException;
import android.content.Intent;
import android.graphics.Color;
import android.net.Uri;
import android.os.Bundle;
import android.os.Environment;
import android.view.Gravity;
import android.view.View;
import android.view.ViewGroup;
import android.webkit.CookieManager;
import android.webkit.URLUtil;
import android.webkit.ValueCallback;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceError;
import android.webkit.WebResourceRequest;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.FrameLayout;
import android.widget.ProgressBar;
import android.widget.Toast;

import java.util.Locale;

/**
 * Pembungkus (WebView) untuk aplikasi web Kampung Majapahit Bejijong.
 * Semua tampilan dan data tetap berasal dari aplikasi web; APK ini hanya membukanya layar penuh dan menambah:
 * unggah berkas (impor Excel/CSV), unduhan (PDF/Excel/CSV), tautan luar di aplikasi lain, dan layar saat tidak ada internet.
 */
public class MainActivity extends Activity {
    private static final int KODE_PILIH_BERKAS = 4101;
    private static final String HALAMAN_OFFLINE = "file:///android_asset/offline.html";
    private static final String SKEMA_COBA_LAGI = "bejijong";

    private WebView web;
    private ProgressBar kemajuan;
    private ValueCallback<Uri[]> penerimaBerkas;
    private String hostAplikasi;
    private long terakhirTekanKembali;

    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        hostAplikasi = Uri.parse(BuildConfig.APP_URL).getHost();

        FrameLayout akar = new FrameLayout(this);
        akar.setBackgroundColor(getColor(R.color.krem));
        web = new WebView(this);
        web.setBackgroundColor(getColor(R.color.krem));
        akar.addView(web, new FrameLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.MATCH_PARENT));

        kemajuan = new ProgressBar(this, null, android.R.attr.progressBarStyleHorizontal);
        kemajuan.setMax(100);
        kemajuan.setProgressTintList(android.content.res.ColorStateList.valueOf(Color.parseColor("#D4AF37")));
        kemajuan.setVisibility(View.GONE);
        FrameLayout.LayoutParams lp = new FrameLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, (int) (3 * getResources().getDisplayMetrics().density));
        lp.gravity = Gravity.TOP;
        akar.addView(kemajuan, lp);
        setContentView(akar);

        WebSettings st = web.getSettings();
        st.setJavaScriptEnabled(true);
        st.setDomStorageEnabled(true);
        st.setMediaPlaybackRequiresUserGesture(true);
        st.setMixedContentMode(WebSettings.MIXED_CONTENT_NEVER_ALLOW);
        st.setAllowFileAccess(false);
        st.setAllowContentAccess(false);
        st.setSupportMultipleWindows(false);
        // Penanda agar aplikasi web tahu ia dibuka dari APK (Pengaturan > Tentang Aplikasi menampilkan kotak khusus).
        st.setUserAgentString(st.getUserAgentString() + " BejijongApp/" + BuildConfig.VERSION_NAME);
        CookieManager.getInstance().setAcceptCookie(true);
        CookieManager.getInstance().setAcceptThirdPartyCookies(web, true);

        web.setWebViewClient(new WebViewClient() {
            @Override
            public boolean shouldOverrideUrlLoading(WebView view, WebResourceRequest request) {
                return tanganiTautan(request.getUrl());
            }

            @Override
            public void onReceivedError(WebView view, WebResourceRequest request, WebResourceError error) {
                if (request.isForMainFrame()) {
                    view.loadUrl(HALAMAN_OFFLINE);
                }
            }
        });

        web.setWebChromeClient(new WebChromeClient() {
            @Override
            public void onProgressChanged(WebView view, int progres) {
                kemajuan.setProgress(progres);
                kemajuan.setVisibility(progres < 100 ? View.VISIBLE : View.GONE);
            }

            @Override
            public boolean onShowFileChooser(WebView view, ValueCallback<Uri[]> callback, FileChooserParams params) {
                if (penerimaBerkas != null) {
                    penerimaBerkas.onReceiveValue(null);
                }
                penerimaBerkas = callback;
                try {
                    startActivityForResult(params.createIntent(), KODE_PILIH_BERKAS);
                } catch (ActivityNotFoundException e) {
                    penerimaBerkas = null;
                    callback.onReceiveValue(null);
                    Toast.makeText(MainActivity.this, "Tidak ada aplikasi pemilih berkas di ponsel ini.", Toast.LENGTH_LONG).show();
                    return false;
                }
                return true;
            }
        });

        web.setDownloadListener((url, userAgent, contentDisposition, mimeType, contentLength) -> unduh(url, userAgent, contentDisposition, mimeType));

        if (savedInstanceState != null) {
            web.restoreState(savedInstanceState);
        } else {
            web.loadUrl(BuildConfig.APP_URL);
        }
    }

    /** Tautan ke alamat aplikasi atau layanan Streamlit tetap di dalam aplikasi; selain itu dibuka di aplikasi lain (browser, WhatsApp, telepon). */
    private boolean tanganiTautan(Uri uri) {
        String skema = uri.getScheme() == null ? "" : uri.getScheme().toLowerCase(Locale.ROOT);
        if (SKEMA_COBA_LAGI.equals(skema)) {   // tombol "Coba lagi" di halaman offline
            web.loadUrl(BuildConfig.APP_URL);
            return true;
        }
        if (skema.equals("https") && dalamAplikasi(uri.getHost())) {
            return false;
        }
        if (skema.equals("file") || skema.equals("about") || skema.equals("blob") || skema.equals("data")) {
            return false;
        }
        try {
            startActivity(new Intent(Intent.ACTION_VIEW, uri));
        } catch (ActivityNotFoundException e) {
            Toast.makeText(this, "Tidak ada aplikasi untuk membuka tautan ini.", Toast.LENGTH_SHORT).show();
        }
        return true;
    }

    private boolean dalamAplikasi(String host) {
        if (host == null) {
            return false;
        }
        host = host.toLowerCase(Locale.ROOT);
        return host.equals(hostAplikasi) || host.endsWith(".streamlit.app") || host.endsWith(".streamlit.io");
    }

    private void unduh(String url, String userAgent, String contentDisposition, String mimeType) {
        if (url.startsWith("blob:") || url.startsWith("data:")) {
            Toast.makeText(this, "Unduhan jenis ini belum didukung di aplikasi Android. Buka alamat aplikasi di Chrome untuk mengunduh.", Toast.LENGTH_LONG).show();
            return;
        }
        try {
            String nama = URLUtil.guessFileName(url, contentDisposition, mimeType);
            DownloadManager.Request req = new DownloadManager.Request(Uri.parse(url));
            req.setMimeType(mimeType);
            req.addRequestHeader("User-Agent", userAgent);
            String cookie = CookieManager.getInstance().getCookie(url);
            if (cookie != null) {
                req.addRequestHeader("Cookie", cookie);
            }
            req.setTitle(nama);
            req.setNotificationVisibility(DownloadManager.Request.VISIBILITY_VISIBLE_NOTIFY_COMPLETED);
            req.setDestinationInExternalPublicDir(Environment.DIRECTORY_DOWNLOADS, nama);
            ((DownloadManager) getSystemService(DOWNLOAD_SERVICE)).enqueue(req);
            Toast.makeText(this, "Mengunduh " + nama + " ke folder Download", Toast.LENGTH_SHORT).show();
        } catch (Exception e) {
            Toast.makeText(this, "Unduhan gagal dimulai.", Toast.LENGTH_LONG).show();
        }
    }

    @Override
    protected void onActivityResult(int requestCode, int resultCode, Intent data) {
        if (requestCode == KODE_PILIH_BERKAS) {
            if (penerimaBerkas != null) {
                penerimaBerkas.onReceiveValue(WebChromeClient.FileChooserParams.parseResult(resultCode, data));
                penerimaBerkas = null;
            }
            return;
        }
        super.onActivityResult(requestCode, resultCode, data);
    }

    @Override
    @SuppressWarnings("deprecation")
    public void onBackPressed() {
        if (web.canGoBack()) {
            web.goBack();
            return;
        }
        long sekarang = System.currentTimeMillis();
        if (sekarang - terakhirTekanKembali < 2000) {
            super.onBackPressed();
        } else {
            terakhirTekanKembali = sekarang;
            Toast.makeText(this, "Tekan sekali lagi untuk keluar", Toast.LENGTH_SHORT).show();
        }
    }

    @Override
    protected void onSaveInstanceState(Bundle outState) {
        super.onSaveInstanceState(outState);
        web.saveState(outState);
    }

    @Override
    protected void onResume() {
        super.onResume();
        web.onResume();
    }

    @Override
    protected void onPause() {
        web.onPause();
        CookieManager.getInstance().flush();
        super.onPause();
    }

    @Override
    protected void onDestroy() {
        if (penerimaBerkas != null) {
            penerimaBerkas.onReceiveValue(null);
            penerimaBerkas = null;
        }
        web.destroy();
        super.onDestroy();
    }
}
