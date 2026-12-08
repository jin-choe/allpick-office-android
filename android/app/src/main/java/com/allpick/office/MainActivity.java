package com.allpick.office;

import android.content.Intent;
import android.graphics.Color;
import android.os.Bundle;
import android.view.Gravity;
import android.view.View;
import android.view.ViewGroup;
import android.widget.FrameLayout;
import android.widget.LinearLayout;

import androidx.annotation.NonNull;
import androidx.core.graphics.Insets;
import androidx.core.view.ViewCompat;
import androidx.core.view.WindowInsetsCompat;

import com.getcapacitor.BridgeActivity;
import com.google.android.gms.ads.AdRequest;
import com.google.android.gms.ads.AdSize;
import com.google.android.gms.ads.AdView;
import com.google.android.gms.ads.LoadAdError;
import com.google.android.gms.ads.MobileAds;
import com.google.android.gms.ads.interstitial.InterstitialAd;
import com.google.android.gms.ads.interstitial.InterstitialAdLoadCallback;

public class MainActivity extends BridgeActivity {
    private AdView adView;
    private InterstitialAd interstitialAd;
    private int actionCountSinceInterstitial = 0;
    private long lastInterstitialShownAt = 0L;

    @Override
    public void onCreate(Bundle savedInstanceState) {
        registerPlugin(FileIntentPlugin.class);
        registerPlugin(AdMobBridgePlugin.class);
        super.onCreate(savedInstanceState);
        setupDockedBannerAd();
        preloadInterstitial();
        FileIntentPlugin.handleIncomingIntent(this, getIntent());
    }

    @Override
    protected void onNewIntent(Intent intent) {
        super.onNewIntent(intent);
        setIntent(intent);
        FileIntentPlugin.handleIncomingIntent(this, intent);
    }

    /**
     * Docks an AdMob banner cleanly below Capacitor's WebView inside a vertical LinearLayout
     * so bottom toolbars/sheet tabs are never covered, matching all other Allpick native apps.
     */
    private void setupDockedBannerAd() {
        try {
            MobileAds.initialize(this, status -> {});

            ViewGroup content = findViewById(android.R.id.content);
            if (content == null || content.getChildCount() == 0) return;

            View capacitorRoot = content.getChildAt(0);
            content.removeView(capacitorRoot);

            LinearLayout wrapper = new LinearLayout(this);
            wrapper.setOrientation(LinearLayout.VERTICAL);
            wrapper.setLayoutParams(new FrameLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.MATCH_PARENT
            ));

            LinearLayout.LayoutParams webParams = new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT,
                0,
                1.0f
            );
            wrapper.addView(capacitorRoot, webParams);

            FrameLayout adContainer = new FrameLayout(this);
            adContainer.setBackgroundColor(Color.parseColor("#F8FAFC"));
            LinearLayout.LayoutParams adContainerParams = new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.WRAP_CONTENT
            );
            wrapper.addView(adContainer, adContainerParams);

            // Apply bottom navigation bar inset to adContainer so banner never overlaps gesture bar
            ViewCompat.setOnApplyWindowInsetsListener(adContainer, (v, insets) -> {
                Insets nav = insets.getInsets(WindowInsetsCompat.Type.navigationBars());
                v.setPadding(0, 0, 0, nav.bottom);
                return insets;
            });

            AdView banner = new AdView(this);
            banner.setAdUnitId(BuildConfig.ADMOB_BANNER_ID);
            banner.setAdSize(AdSize.BANNER);
            FrameLayout.LayoutParams bannerParams = new FrameLayout.LayoutParams(
                ViewGroup.LayoutParams.WRAP_CONTENT,
                ViewGroup.LayoutParams.WRAP_CONTENT,
                Gravity.CENTER_HORIZONTAL
            );
            adContainer.addView(banner, bannerParams);
            banner.loadAd(new AdRequest.Builder().build());
            this.adView = banner;

            content.addView(wrapper);
        } catch (Throwable ignored) {
            // Never crash app startup if Play Services / Ads fails to initialize
        }
    }

    private void preloadInterstitial() {
        try {
            InterstitialAd.load(
                this,
                BuildConfig.ADMOB_INTERSTITIAL_ID,
                new AdRequest.Builder().build(),
                new InterstitialAdLoadCallback() {
                    @Override
                    public void onAdLoaded(@NonNull InterstitialAd ad) {
                        interstitialAd = ad;
                    }

                    @Override
                    public void onAdFailedToLoad(@NonNull LoadAdError error) {
                        interstitialAd = null;
                    }
                }
            );
        } catch (Throwable ignored) {
            interstitialAd = null;
        }
    }

    public void maybeShowPoliteInterstitial() {
        actionCountSinceInterstitial++;
        long now = System.currentTimeMillis();
        // Same polite frequency as existing Allpick apps: every 3rd open/save & >= 90s cooldown
        if (actionCountSinceInterstitial >= 3 && (now - lastInterstitialShownAt) > 90_000L) {
            if (interstitialAd != null) {
                InterstitialAd adToShow = interstitialAd;
                actionCountSinceInterstitial = 0;
                lastInterstitialShownAt = now;
                interstitialAd = null;
                adToShow.show(this);
                preloadInterstitial();
            } else {
                preloadInterstitial();
            }
        }
    }

    @Override
    public void onResume() {
        super.onResume();
        if (adView != null) adView.resume();
    }

    @Override
    public void onPause() {
        if (adView != null) adView.pause();
        super.onPause();
    }

    @Override
    public void onDestroy() {
        if (adView != null) adView.destroy();
        super.onDestroy();
    }
}
