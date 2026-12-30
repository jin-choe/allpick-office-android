package com.allpick.office;

import android.content.Intent;
import android.graphics.Color;
import android.os.Bundle;
import android.os.Handler;
import android.os.Looper;
import android.os.SystemClock;
import android.view.Gravity;
import android.view.View;
import android.view.ViewGroup;
import android.widget.FrameLayout;
import android.widget.LinearLayout;

import androidx.annotation.NonNull;
import androidx.annotation.Nullable;
import androidx.core.graphics.Insets;
import androidx.core.view.ViewCompat;
import androidx.core.view.WindowInsetsCompat;

import com.getcapacitor.BridgeActivity;
import com.google.android.gms.ads.AdError;
import com.google.android.gms.ads.AdRequest;
import com.google.android.gms.ads.AdSize;
import com.google.android.gms.ads.AdView;
import com.google.android.gms.ads.FullScreenContentCallback;
import com.google.android.gms.ads.LoadAdError;
import com.google.android.gms.ads.MobileAds;
import com.google.android.gms.ads.interstitial.InterstitialAd;
import com.google.android.gms.ads.interstitial.InterstitialAdLoadCallback;

import java.util.concurrent.atomic.AtomicBoolean;

public class MainActivity extends BridgeActivity {
    private static final long PRE_USE_COOLDOWN_MS = 30_000L;
    private static final long POST_USE_COOLDOWN_MS = 45_000L;
    private static final long PRE_USE_WAIT_TIMEOUT_MS = 2_200L;

    private final Handler mainHandler = new Handler(Looper.getMainLooper());
    private FrameLayout adContainer;
    private AdView adView;
    private InterstitialAd interstitialAd;
    private boolean isInterstitialLoading = false;
    private int interstitialRetryCount = 0;
    private long lastInterstitialShownElapsedMs = 0L;
    private Runnable pendingPreUseProceed = null;
    private Runnable pendingPreUseTimeout = null;
    private final Runnable preloadRetryRunnable = this::preloadInterstitial;

    private final AdFreeBillingManager.AdFreeListener adFreeListener = this::applyAdFreeState;

    @Override
    public void onCreate(Bundle savedInstanceState) {
        registerPlugin(FileIntentPlugin.class);
        registerPlugin(AdMobBridgePlugin.class);
        super.onCreate(savedInstanceState);
        AdFreeBillingManager.init(this);
        AdFreeBillingManager.addListener(adFreeListener);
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

            FrameLayout container = new FrameLayout(this);
            container.setBackgroundColor(Color.parseColor("#F8FAFC"));
            LinearLayout.LayoutParams adContainerParams = new LinearLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.WRAP_CONTENT
            );
            wrapper.addView(container, adContainerParams);
            this.adContainer = container;

            // Apply bottom navigation bar & IME inset to persistent root wrapper so BOTH free
            // (banner visible) and paid (banner GONE) users keep clean bottom inset above system bars.
            ViewCompat.setOnApplyWindowInsetsListener(wrapper, (v, insets) -> {
                Insets nav = insets.getInsets(WindowInsetsCompat.Type.navigationBars());
                Insets ime = insets.getInsets(WindowInsetsCompat.Type.ime());
                int bottom = Math.max(nav.bottom, ime.bottom);
                v.setPadding(0, 0, 0, bottom);
                return insets;
            });

            content.addView(wrapper);
            ViewCompat.requestApplyInsets(wrapper);
            applyAdFreeState(AdFreeBillingManager.isAdFree(this));
        } catch (Throwable ignored) {
            // Never crash app startup if Play Services / Ads fails to initialize
        }
    }

    private void applyAdFreeState(boolean isAdFree) {
        if (adContainer == null) return;
        if (isAdFree) {
            adContainer.setVisibility(View.GONE);
            if (adView != null) {
                adView.pause();
                adView.destroy();
                adView = null;
            }
            adContainer.removeAllViews();
            interstitialAd = null;
            mainHandler.removeCallbacks(preloadRetryRunnable);
            if (pendingPreUseProceed != null) {
                Runnable proceed = pendingPreUseProceed;
                clearPendingPreUse();
                proceed.run();
            }
            return;
        }
        adContainer.setVisibility(View.VISIBLE);
        if (adView == null) {
            try {
                AdView banner = new AdView(this);
                banner.setAdUnitId(BuildConfig.ADMOB_BANNER_ID);
                banner.setAdSize(AdSize.BANNER);
                FrameLayout.LayoutParams bannerParams = new FrameLayout.LayoutParams(
                    ViewGroup.LayoutParams.WRAP_CONTENT,
                    ViewGroup.LayoutParams.WRAP_CONTENT,
                    Gravity.CENTER_HORIZONTAL
                );
                adContainer.removeAllViews();
                adContainer.addView(banner, bannerParams);
                banner.loadAd(new AdRequest.Builder().build());
                this.adView = banner;
            } catch (Throwable ignored) {
            }
        }
        preloadInterstitial();
    }

    private void preloadInterstitial() {
        if (AdFreeBillingManager.isAdFree(this)) return;
        if (isInterstitialLoading || interstitialAd != null) return;
        isInterstitialLoading = true;
        try {
            InterstitialAd.load(
                getApplicationContext(),
                BuildConfig.ADMOB_INTERSTITIAL_ID,
                new AdRequest.Builder().build(),
                new InterstitialAdLoadCallback() {
                    @Override
                    public void onAdLoaded(@NonNull InterstitialAd ad) {
                        isInterstitialLoading = false;
                        interstitialRetryCount = 0;
                        if (AdFreeBillingManager.isAdFree(MainActivity.this)) {
                            interstitialAd = null;
                            if (pendingPreUseProceed != null) {
                                Runnable proceed = pendingPreUseProceed;
                                clearPendingPreUse();
                                proceed.run();
                            }
                            return;
                        }
                        interstitialAd = ad;
                        if (pendingPreUseProceed != null) {
                            Runnable proceed = pendingPreUseProceed;
                            clearPendingPreUse();
                            showLoadedInterstitialNow(proceed);
                        }
                    }

                    @Override
                    public void onAdFailedToLoad(@NonNull LoadAdError error) {
                        isInterstitialLoading = false;
                        interstitialAd = null;
                        if (pendingPreUseProceed != null) {
                            Runnable proceed = pendingPreUseProceed;
                            clearPendingPreUse();
                            proceed.run();
                        }
                        if (interstitialRetryCount < 3 && !AdFreeBillingManager.isAdFree(MainActivity.this)) {
                            interstitialRetryCount++;
                            long delayMs = 15_000L * interstitialRetryCount;
                            mainHandler.removeCallbacks(preloadRetryRunnable);
                            mainHandler.postDelayed(preloadRetryRunnable, delayMs);
                        }
                    }
                }
            );
        } catch (Throwable ignored) {
            isInterstitialLoading = false;
            interstitialAd = null;
        }
    }

    private void clearPendingPreUse() {
        if (pendingPreUseTimeout != null) {
            mainHandler.removeCallbacks(pendingPreUseTimeout);
            pendingPreUseTimeout = null;
        }
        pendingPreUseProceed = null;
    }

    private void showLoadedInterstitialNow(@NonNull Runnable onProceed) {
        AtomicBoolean completed = new AtomicBoolean(false);
        Runnable finishOnce = () -> {
            if (completed.compareAndSet(false, true)) {
                onProceed.run();
            }
        };
        InterstitialAd adToShow = interstitialAd;
        if (adToShow == null || isFinishing() || isDestroyed() || AdFreeBillingManager.isAdFree(this)) {
            finishOnce.run();
            return;
        }
        interstitialAd = null;
        lastInterstitialShownElapsedMs = SystemClock.elapsedRealtime();
        adToShow.setFullScreenContentCallback(new FullScreenContentCallback() {
            @Override
            public void onAdDismissedFullScreenContent() {
                preloadInterstitial();
                finishOnce.run();
            }

            @Override
            public void onAdFailedToShowFullScreenContent(@NonNull AdError adError) {
                preloadInterstitial();
                finishOnce.run();
            }
        });
        try {
            adToShow.show(this);
        } catch (Throwable ignored) {
            preloadInterstitial();
            finishOnce.run();
        }
    }

    /**
     * Pre-use interstitial: always plays on first document open/create (0s cooldown),
     * then respects a polite 30s cooldown. Waits up to 2.2s if an ad is currently loading.
     */
    public void showBeforeAction(@NonNull Runnable onProceed) {
        if (AdFreeBillingManager.isAdFree(this) || isFinishing() || isDestroyed()) {
            onProceed.run();
            return;
        }
        long now = SystemClock.elapsedRealtime();
        if (lastInterstitialShownElapsedMs != 0L && (now - lastInterstitialShownElapsedMs) < PRE_USE_COOLDOWN_MS) {
            preloadInterstitial();
            onProceed.run();
            return;
        }
        if (interstitialAd != null) {
            showLoadedInterstitialNow(onProceed);
            return;
        }
        clearPendingPreUse();
        AtomicBoolean completed = new AtomicBoolean(false);
        Runnable finishOnce = () -> {
            if (completed.compareAndSet(false, true)) {
                onProceed.run();
            }
        };
        pendingPreUseProceed = finishOnce;
        pendingPreUseTimeout = () -> {
            clearPendingPreUse();
            finishOnce.run();
        };
        mainHandler.postDelayed(pendingPreUseTimeout, PRE_USE_WAIT_TIMEOUT_MS);
        preloadInterstitial();
    }

    /**
     * Post-use interstitial: shows after save/export/close once the 45-second policy-safe cooldown has passed.
     */
    public void maybeShowPoliteInterstitial() {
        maybeShowPoliteInterstitial(null);
    }

    /**
     * Post-use interstitial with completion callback so Play In-App Review runs cleanly
     * only after any interstitial closes (or immediately if no ad is shown).
     */
    public void maybeShowPoliteInterstitial(@Nullable Runnable onAfterAd) {
        Runnable runAfter = () -> {
            if (onAfterAd != null && !isFinishing() && !isDestroyed()) {
                onAfterAd.run();
            }
        };
        if (AdFreeBillingManager.isAdFree(this) || isFinishing() || isDestroyed()) {
            runAfter.run();
            return;
        }
        long now = SystemClock.elapsedRealtime();
        if (lastInterstitialShownElapsedMs != 0L && (now - lastInterstitialShownElapsedMs) < POST_USE_COOLDOWN_MS) {
            preloadInterstitial();
            runAfter.run();
            return;
        }
        if (interstitialAd != null) {
            showLoadedInterstitialNow(runAfter);
        } else {
            preloadInterstitial();
            runAfter.run();
        }
    }

    @Override
    public void onResume() {
        super.onResume();
        AdFreeBillingManager.refreshPurchases(null);
        if (adView != null) adView.resume();
    }

    @Override
    public void onPause() {
        if (adView != null) adView.pause();
        super.onPause();
    }

    @Override
    public void onDestroy() {
        clearPendingPreUse();
        mainHandler.removeCallbacks(preloadRetryRunnable);
        AdFreeBillingManager.removeListener(adFreeListener);
        if (adView != null) adView.destroy();
        super.onDestroy();
    }
}
