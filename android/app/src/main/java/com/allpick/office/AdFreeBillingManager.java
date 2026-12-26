package com.allpick.office;

import android.app.Activity;
import android.content.Context;
import android.content.SharedPreferences;
import android.os.Handler;
import android.os.Looper;

import androidx.annotation.NonNull;
import androidx.annotation.Nullable;

import com.android.billingclient.api.AcknowledgePurchaseParams;
import com.android.billingclient.api.BillingClient;
import com.android.billingclient.api.BillingClientStateListener;
import com.android.billingclient.api.BillingFlowParams;
import com.android.billingclient.api.BillingResult;
import com.android.billingclient.api.PendingPurchasesParams;
import com.android.billingclient.api.ProductDetails;
import com.android.billingclient.api.Purchase;
import com.android.billingclient.api.PurchasesUpdatedListener;
import com.android.billingclient.api.QueryProductDetailsParams;
import com.android.billingclient.api.QueryPurchasesParams;

import java.util.Collections;
import java.util.List;
import java.util.concurrent.CopyOnWriteArrayList;

public final class AdFreeBillingManager {
    public static final String PRODUCT_ID_AD_FREE = "allpick_ad_free";
    public static final String BASE_PLAN_MONTHLY = "monthly";
    public static final String BASE_PLAN_YEARLY = "yearly";

    private static final String PREFS_NAME = "allpick_billing_prefs";
    private static final String KEY_IS_AD_FREE = "is_ad_free";

    private static final Handler mainHandler = new Handler(Looper.getMainLooper());
    private static final CopyOnWriteArrayList<AdFreeListener> listeners = new CopyOnWriteArrayList<>();

    private static Context appContext;
    private static BillingClient billingClient;
    private static volatile ProductDetails cachedProductDetails;
    private static volatile String monthlyOfferToken;
    private static volatile String yearlyOfferToken;
    private static volatile String monthlyPriceRaw = "";
    private static volatile String yearlyPriceRaw = "";
    private static volatile String monthlyPriceLabel = "$3.79 / mo";
    private static volatile String yearlyPriceLabel = "$22.99 / yr";
    private static volatile boolean isConnecting = false;

    public interface AdFreeListener {
        void onAdFreeChanged(boolean isAdFree);
    }

    public interface BooleanCallback {
        void onResult(boolean isAdFree);
    }

    public interface MessageCallback {
        void onResult(boolean ok, String code, String message);
    }

    private AdFreeBillingManager() {}

    public static void init(@NonNull Context context) {
        if (appContext == null) {
            appContext = context.getApplicationContext();
        }
        if (billingClient == null) {
            PurchasesUpdatedListener purchaseListener = (billingResult, purchases) -> {
                if (billingResult.getResponseCode() == BillingClient.BillingResponseCode.OK && purchases != null) {
                    handlePurchases(purchases, null);
                } else if (billingResult.getResponseCode() == BillingClient.BillingResponseCode.ITEM_ALREADY_OWNED) {
                    refreshPurchases(null);
                }
            };
            PendingPurchasesParams pendingParams = PendingPurchasesParams.newBuilder()
                .enableOneTimeProducts()
                .enablePrepaidPlans()
                .build();
            billingClient = BillingClient.newBuilder(appContext)
                .setListener(purchaseListener)
                .enablePendingPurchases(pendingParams)
                .build();
        }
        ensureConnected(null);
    }

    public static boolean isAdFree(@NonNull Context context) {
        SharedPreferences prefs = context.getApplicationContext()
            .getSharedPreferences(PREFS_NAME, Context.MODE_PRIVATE);
        return prefs.getBoolean(KEY_IS_AD_FREE, false);
    }

    private static void setAdFree(boolean adFree) {
        if (appContext == null) return;
        SharedPreferences prefs = appContext.getSharedPreferences(PREFS_NAME, Context.MODE_PRIVATE);
        boolean prev = prefs.getBoolean(KEY_IS_AD_FREE, false);
        prefs.edit().putBoolean(KEY_IS_AD_FREE, adFree).apply();
        if (prev != adFree) {
            mainHandler.post(() -> {
                for (AdFreeListener listener : listeners) {
                    listener.onAdFreeChanged(adFree);
                }
            });
        }
    }

    public static void addListener(@NonNull AdFreeListener listener) {
        listeners.addIfAbsent(listener);
    }

    public static void removeListener(@NonNull AdFreeListener listener) {
        listeners.remove(listener);
    }

    public static String getMonthlyPriceRaw() {
        return monthlyPriceRaw;
    }

    public static String getYearlyPriceRaw() {
        return yearlyPriceRaw;
    }

    public static String getMonthlyPriceLabel() {
        return monthlyPriceLabel;
    }

    public static String getYearlyPriceLabel() {
        return yearlyPriceLabel;
    }

    private static void ensureConnected(@Nullable Runnable onReady) {
        if (billingClient == null) return;
        if (billingClient.isReady()) {
            if (onReady != null) onReady.run();
            return;
        }
        if (isConnecting) return;
        isConnecting = true;
        try {
            billingClient.startConnection(new BillingClientStateListener() {
                @Override
                public void onBillingSetupFinished(@NonNull BillingResult billingResult) {
                    isConnecting = false;
                    if (billingResult.getResponseCode() == BillingClient.BillingResponseCode.OK) {
                        queryProductDetails();
                        refreshPurchases(null);
                        if (onReady != null) onReady.run();
                    }
                }

                @Override
                public void onBillingServiceDisconnected() {
                    isConnecting = false;
                }
            });
        } catch (Throwable ignored) {
            isConnecting = false;
        }
    }

    private static void queryProductDetails() {
        if (billingClient == null || !billingClient.isReady()) return;
        QueryProductDetailsParams.Product product = QueryProductDetailsParams.Product.newBuilder()
            .setProductId(PRODUCT_ID_AD_FREE)
            .setProductType(BillingClient.ProductType.SUBS)
            .build();
        QueryProductDetailsParams params = QueryProductDetailsParams.newBuilder()
            .setProductList(Collections.singletonList(product))
            .build();
        billingClient.queryProductDetailsAsync(params, (billingResult, queryResult) -> {
            List<ProductDetails> productDetailsList = queryResult != null ? queryResult.getProductDetailsList() : null;
            if (billingResult.getResponseCode() != BillingClient.BillingResponseCode.OK || productDetailsList == null) {
                return;
            }
            for (ProductDetails details : productDetailsList) {
                if (!PRODUCT_ID_AD_FREE.equals(details.getProductId())) continue;
                cachedProductDetails = details;
                List<ProductDetails.SubscriptionOfferDetails> offers = details.getSubscriptionOfferDetails();
                if (offers == null) continue;
                for (ProductDetails.SubscriptionOfferDetails offer : offers) {
                    List<ProductDetails.PricingPhase> phases = offer.getPricingPhases().getPricingPhaseList();
                    String formatted = phases.isEmpty() ? null : phases.get(phases.size() - 1).getFormattedPrice();
                    if (BASE_PLAN_MONTHLY.equals(offer.getBasePlanId())) {
                        monthlyOfferToken = offer.getOfferToken();
                        if (formatted != null && !formatted.isEmpty()) {
                            monthlyPriceRaw = formatted;
                            monthlyPriceLabel = formatted;
                        }
                    } else if (BASE_PLAN_YEARLY.equals(offer.getBasePlanId())) {
                        yearlyOfferToken = offer.getOfferToken();
                        if (formatted != null && !formatted.isEmpty()) {
                            yearlyPriceRaw = formatted;
                            yearlyPriceLabel = formatted;
                        }
                    }
                }
            }
        });
    }

    public static void refreshPurchases(@Nullable BooleanCallback callback) {
        if (billingClient == null || !billingClient.isReady()) {
            ensureConnected(() -> refreshPurchases(callback));
            if (callback != null && appContext != null) {
                mainHandler.post(() -> callback.onResult(isAdFree(appContext)));
            }
            return;
        }
        QueryPurchasesParams params = QueryPurchasesParams.newBuilder()
            .setProductType(BillingClient.ProductType.SUBS)
            .build();
        billingClient.queryPurchasesAsync(params, (billingResult, purchases) -> {
            if (billingResult.getResponseCode() == BillingClient.BillingResponseCode.OK && purchases != null) {
                handlePurchases(purchases, callback);
            } else if (callback != null && appContext != null) {
                mainHandler.post(() -> callback.onResult(isAdFree(appContext)));
            }
        });
    }

    private static void handlePurchases(@NonNull List<Purchase> purchases, @Nullable BooleanCallback callback) {
        boolean hasActive = false;
        for (Purchase purchase : purchases) {
            if (purchase.getPurchaseState() == Purchase.PurchaseState.PURCHASED
                && purchase.getProducts().contains(PRODUCT_ID_AD_FREE)) {
                hasActive = true;
                if (!purchase.isAcknowledged() && billingClient != null && billingClient.isReady()) {
                    AcknowledgePurchaseParams ackParams = AcknowledgePurchaseParams.newBuilder()
                        .setPurchaseToken(purchase.getPurchaseToken())
                        .build();
                    billingClient.acknowledgePurchase(ackParams, result -> {});
                }
            }
        }
        setAdFree(hasActive);
        final boolean resultValue = hasActive;
        if (callback != null) {
            mainHandler.post(() -> callback.onResult(resultValue));
        }
    }

    public static void launchSubscription(
        @NonNull Activity activity,
        @NonNull String basePlanId,
        @NonNull MessageCallback callback
    ) {
        init(activity);
        if (billingClient == null || !billingClient.isReady()) {
            ensureConnected(null);
            mainHandler.post(() -> callback.onResult(false, "connecting", "Connecting to Google Play Billing. Please try again in a moment."));
            return;
        }
        ProductDetails details = cachedProductDetails;
        String offerToken = BASE_PLAN_YEARLY.equals(basePlanId) ? yearlyOfferToken : monthlyOfferToken;
        if (details == null || offerToken == null || offerToken.isEmpty()) {
            queryProductDetails();
            mainHandler.post(() -> callback.onResult(false, "not_ready", "Preparing Google Play subscription plans. Please try again in a moment."));
            return;
        }
        BillingFlowParams.ProductDetailsParams productParams = BillingFlowParams.ProductDetailsParams.newBuilder()
            .setProductDetails(details)
            .setOfferToken(offerToken)
            .build();
        BillingFlowParams flowParams = BillingFlowParams.newBuilder()
            .setProductDetailsParamsList(Collections.singletonList(productParams))
            .build();
        BillingResult result = billingClient.launchBillingFlow(activity, flowParams);
        if (result.getResponseCode() == BillingClient.BillingResponseCode.OK) {
            mainHandler.post(() -> callback.onResult(true, "opened", "Opened Google Play checkout."));
        } else {
            mainHandler.post(() -> callback.onResult(false, "launch_failed", "Could not open Google Play checkout. (" + result.getResponseCode() + ")"));
        }
    }
}
