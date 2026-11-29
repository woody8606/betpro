package uk.betpro.app;

import android.app.Activity;
import android.content.Intent;
import android.graphics.Color;
import android.net.Uri;
import android.os.Bundle;
import android.view.Gravity;
import android.view.View;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceError;
import android.webkit.WebResourceRequest;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.FrameLayout;
import android.widget.ProgressBar;
import android.widget.TextView;

/** BET PRO: aplicatia deschide botul (Streamlit) intr-o fereastra proprie. */
public class MainActivity extends Activity {
    private static final String URL = "https://betpro-laamkrsjryitxjuadqeyn2.streamlit.app/?embed_options=light_theme";
    private static final String HOST = "streamlit.app";
    private WebView web;
    private TextView splash;
    private ProgressBar bar;

    @Override
    protected void onCreate(Bundle state) {
        super.onCreate(state);
        FrameLayout root = new FrameLayout(this);
        root.setBackgroundColor(Color.parseColor("#1F388C"));

        web = new WebView(this);
        WebSettings s = web.getSettings();
        s.setJavaScriptEnabled(true);
        s.setDomStorageEnabled(true);
        s.setDatabaseEnabled(true);
        s.setLoadWithOverviewMode(true);
        s.setUseWideViewPort(true);
        s.setBuiltInZoomControls(true);
        s.setDisplayZoomControls(false);
        s.setCacheMode(WebSettings.LOAD_DEFAULT);
        web.setVisibility(View.INVISIBLE);

        splash = new TextView(this);
        splash.setText("⚽ BET PRO\n\nSe incarca botul...\n(prima data dimineata poate dura 30-60 de secunde)");
        splash.setTextColor(Color.WHITE);
        splash.setTextSize(20);
        splash.setGravity(Gravity.CENTER);
        splash.setPadding(48, 48, 48, 48);

        bar = new ProgressBar(this, null, android.R.attr.progressBarStyleHorizontal);
        bar.setMax(100);
        FrameLayout.LayoutParams lp = new FrameLayout.LayoutParams(FrameLayout.LayoutParams.MATCH_PARENT, 12, Gravity.TOP);

        root.addView(web);
        root.addView(splash);
        root.addView(bar, lp);
        setContentView(root);

        web.setWebChromeClient(new WebChromeClient() {
            @Override
            public void onProgressChanged(WebView v, int p) {
                bar.setProgress(p);
                bar.setVisibility(p >= 100 ? View.GONE : View.VISIBLE);
                if (p >= 60) {
                    web.setVisibility(View.VISIBLE);
                    splash.setVisibility(View.GONE);
                }
            }
        });
        web.setWebViewClient(new WebViewClient() {
            @Override
            public boolean shouldOverrideUrlLoading(WebView v, WebResourceRequest req) {
                Uri u = req.getUrl();
                String h = u.getHost() == null ? "" : u.getHost();
                if (h.endsWith(HOST) || h.endsWith("streamlit.io") || h.endsWith("streamlitusercontent.com")) {
                    return false;
                }
                try {
                    startActivity(new Intent(Intent.ACTION_VIEW, u));   // Betfair, YouTube etc. in aplicatia lor
                } catch (Exception ignored) { }
                return true;
            }

            @Override
            public void onReceivedError(WebView v, WebResourceRequest req, WebResourceError err) {
                if (req.isForMainFrame()) {
                    splash.setText("Fara internet sau botul doarme.\n\nApasa aici ca sa incerci din nou.");
                    splash.setVisibility(View.VISIBLE);
                    splash.setOnClickListener(x -> { splash.setText("Se incarca..."); web.reload(); });
                    web.setVisibility(View.INVISIBLE);
                }
            }
        });

        if (state != null) {
            web.restoreState(state);
        } else {
            web.loadUrl(URL);
        }
    }

    @Override
    protected void onSaveInstanceState(Bundle out) {
        super.onSaveInstanceState(out);
        web.saveState(out);
    }

    @Override
    public void onBackPressed() {
        if (web.canGoBack()) {
            web.goBack();
        } else {
            super.onBackPressed();
        }
    }
}
