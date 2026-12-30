package com.allpick.office;

import android.app.Activity;
import android.content.Context;
import android.content.Intent;
import android.content.SharedPreferences;
import android.net.Uri;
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

import java.util.ArrayList;
import java.util.Collections;
import java.util.List;
import java.util.concurrent.CopyOnWriteArrayList;

public final class AdFreeBillingManager {
    public static final String PRODUCT_ID_AD_FREE = "allpick_ad_free";
    public static final String BASE_PLAN_MONTHLY = "monthly";
    public static final String BASE_PLAN_YEARLY = "yearly";

    private static final String PREFS_NAME = "allpick_billing_prefs";
    private static final String KEY_IS_AD_FREE = "is_ad_free";
    private static final long[] ACK_RETRY_DELAYS_MS = new long[] { 1_500L, 4_000L, 9_000L };
    private static final long PURCHASE_IN_FLIGHT_TIMEOUT_MS = 15_000L;

    private static volatile Handler mainHandler;
    private static final Object connectionLock = new Object();

    private static Handler getMainHandler() {
        Handler h = mainHandler;
        if (h == null) {
            synchronized (AdFreeBillingManager.class) {
                h = mainHandler;
                if (h == null) {
                    h = new Handler(Looper.getMainLooper());
                    mainHandler = h;
                }
            }
        }
        return h;
    }
    private static final List<ReadyCallback> pendingConnectCallbacks = new ArrayList<>();
    private static final CopyOnWriteArrayList<AdFreeListener> listeners = new CopyOnWriteArrayList<>();
    private static final CopyOnWriteArrayList<BillingEventListener> eventListeners = new CopyOnWriteArrayList<>();

    private static volatile Context appContext;
    private static volatile BillingClient billingClient;
    private static volatile ProductDetails cachedProductDetails;
    private static volatile String monthlyOfferToken;
    private static volatile String yearlyOfferToken;
    private static volatile String monthlyPriceRaw = "";
    private static volatile String yearlyPriceRaw = "";
    private static volatile String monthlyPriceLabel = "";
    private static volatile String yearlyPriceLabel = "";
    private static boolean isConnecting = false;
    private static volatile boolean purchaseInFlight = false;
    private static final Runnable purchaseInFlightResetRunnable = () -> purchaseInFlight = false;

    public interface AdFreeListener {
        void onAdFreeChanged(boolean isAdFree);
    }

    public interface BillingEventListener {
        void onBillingEvent(
            boolean isAdFree,
            @NonNull String eventCode,
            @NonNull String monthlyPriceRaw,
            @NonNull String yearlyPriceRaw
        );
    }

    public interface BooleanCallback {
        void onResult(boolean isAdFree);
    }

    public interface MessageCallback {
        void onResult(boolean ok, String code, String message);
    }

    private interface ReadyCallback {
        void onReady(boolean connected);
    }

    /** Pure immutable snapshot for JVM unit testing of Play Billing offer selection. */
    static final class OfferSnapshot {
        final String basePlanId;
        @Nullable final String offerId;
        final String offerToken;
        final String formattedPrice;

        OfferSnapshot(String basePlanId, @Nullable String offerId, String offerToken, String formattedPrice) {
            this.basePlanId = basePlanId;
            this.offerId = offerId;
            this.offerToken = offerToken;
            this.formattedPrice = formattedPrice;
        }
    }

    /** Pure immutable snapshot for JVM unit testing of Play Billing purchase evaluation. */
    static final class PurchaseSnapshot {
        final int purchaseState;
        final List<String> products;
        final boolean acknowledged;
        final String purchaseToken;

        PurchaseSnapshot(int purchaseState, List<String> products, boolean acknowledged, String purchaseToken) {
            this.purchaseState = purchaseState;
            this.products = products;
            this.acknowledged = acknowledged;
            this.purchaseToken = purchaseToken;
        }
    }

    /** Pure evaluation outcome for incoming/queried subscription purchases. */
    static final class EvaluationResult {
        final boolean hasPurchased;
        final boolean hasPending;
        final List<String> tokensToAcknowledge;

        EvaluationResult(boolean hasPurchased, boolean hasPending, List<String> tokensToAcknowledge) {
            this.hasPurchased = hasPurchased;
            this.hasPending = hasPending;
            this.tokensToAcknowledge = tokensToAcknowledge;
        }
    }

    private AdFreeBillingManager() {}

    @Nullable
    static OfferSnapshot selectPreferredOfferSnapshot(
        @Nullable List<OfferSnapshot> offers,
        @NonNull String basePlanId
    ) {
        if (offers == null || offers.isEmpty()) return null;
        OfferSnapshot fallback = null;
        for (OfferSnapshot offer : offers) {
            if (basePlanId.equals(offer.basePlanId)) {
                if (offer.offerId == null || offer.offerId.isEmpty()) {
                    return offer;
                }
                if (fallback == null) {
                    fallback = offer;
                }
            }
        }
        return fallback;
    }

    @Nullable
    private static ProductDetails.SubscriptionOfferDetails selectPreferredOffer(
        @Nullable List<ProductDetails.SubscriptionOfferDetails> offers,
        @NonNull String basePlanId
    ) {
        if (offers == null || offers.isEmpty()) return null;
        ProductDetails.SubscriptionOfferDetails fallback = null;
        for (ProductDetails.SubscriptionOfferDetails offer : offers) {
            if (basePlanId.equals(offer.getBasePlanId())) {
                if (offer.getOfferId() == null || offer.getOfferId().isEmpty()) {
                    return offer;
                }
                if (fallback == null) {
                    fallback = offer;
                }
            }
        }
        return fallback;
    }

    @NonNull
    static EvaluationResult evaluatePurchaseSnapshots(@Nullable List<PurchaseSnapshot> snapshots) {
        boolean hasPurchased = false;
        boolean hasPending = false;
        List<String> toAck = new ArrayList<>();
        if (snapshots != null) {
            for (PurchaseSnapshot p : snapshots) {
                if (p == null || p.products == null || !p.products.contains(PRODUCT_ID_AD_FREE)) {
                    continue;
                }
                if (p.purchaseState == Purchase.PurchaseState.PURCHASED) {
                    hasPurchased = true;
                    if (!p.acknowledged && p.purchaseToken != null && !p.purchaseToken.isEmpty()) {
                        toAck.add(p.purchaseToken);
                    }
                } else if (p.purchaseState == Purchase.PurchaseState.PENDING) {
                    hasPending = true;
                }
            }
        }
        return new EvaluationResult(hasPurchased, hasPending, toAck);
    }

    /**
     * Resolves next cached ad-free state on queryPurchasesAsync result.
     * - OK: grants if hasPurchased, revokes if neither purchased nor pending, preserves if pending.
     * - Non-OK (offline/service unavailable): preserves previously cached state.
     */
    static boolean resolveQueriedAdFreeState(
        int responseCode,
        boolean previousAdFree,
        @NonNull EvaluationResult eval
    ) {
        if (responseCode != BillingClient.BillingResponseCode.OK) {
            return previousAdFree;
        }
        if (eval.hasPurchased) {
            return true;
        }
        if (eval.hasPending) {
            return previousAdFree;
        }
        return false;
    }

    public static void init(@NonNull Context context) {
        synchronized (connectionLock) {
            if (appContext == null) {
                appContext = context.getApplicationContext();
            }
            if (billingClient == null) {
                PurchasesUpdatedListener purchaseListener = (billingResult, purchases) -> {
                    clearPurchaseInFlight();
                    int code = billingResult.getResponseCode();
                    if (code == BillingClient.BillingResponseCode.OK && purchases != null) {
                        handleUpdatedPurchases(purchases);
                    } else if (code == BillingClient.BillingResponseCode.ITEM_ALREADY_OWNED) {
                        refreshPurchases(isAdFree -> emitBillingEvent(isAdFree, "already_owned"));
                    } else if (code == BillingClient.BillingResponseCode.USER_CANCELED) {
                        // User intentionally dismissed checkout; stay silent
                    } else {
                        emitBillingEvent(
                            appContext != null && isAdFree(appContext),
                            "failed"
                        );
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
        }
        ensureConnected(null);
    }

    private static void clearPurchaseInFlight() {
        purchaseInFlight = false;
        getMainHandler().removeCallbacks(purchaseInFlightResetRunnable);
    }

    public static boolean isAdFree(@NonNull Context context) {
        SharedPreferences prefs = context.getApplicationContext()
            .getSharedPreferences(PREFS_NAME, Context.MODE_PRIVATE);
        return prefs.getBoolean(KEY_IS_AD_FREE, false);
    }

    private static void setAdFree(boolean adFree, @Nullable String eventCodeIfChangedOrForced, boolean forceEmit) {
        Context ctx = appContext;
        if (ctx == null) return;
        SharedPreferences prefs = ctx.getSharedPreferences(PREFS_NAME, Context.MODE_PRIVATE);
        boolean prev = prefs.getBoolean(KEY_IS_AD_FREE, false);
        prefs.edit().putBoolean(KEY_IS_AD_FREE, adFree).apply();
        if (prev != adFree) {
            getMainHandler().post(() -> {
                for (AdFreeListener listener : listeners) {
                    try {
                        listener.onAdFreeChanged(adFree);
                    } catch (Throwable ignored) {
                    }
                }
            });
        }
        if (forceEmit || prev != adFree) {
            emitBillingEvent(adFree, eventCodeIfChangedOrForced != null ? eventCodeIfChangedOrForced : "synced");
        }
    }

    private static void emitBillingEvent(boolean isAdFree, @NonNull String eventCode) {
        final String mRaw = monthlyPriceRaw != null ? monthlyPriceRaw : "";
        final String yRaw = yearlyPriceRaw != null ? yearlyPriceRaw : "";
        getMainHandler().post(() -> {
            for (BillingEventListener listener : eventListeners) {
                try {
                    listener.onBillingEvent(isAdFree, eventCode, mRaw, yRaw);
                } catch (Throwable ignored) {
                }
            }
        });
    }

    public static void addListener(@NonNull AdFreeListener listener) {
        listeners.addIfAbsent(listener);
    }

    public static void removeListener(@NonNull AdFreeListener listener) {
        listeners.remove(listener);
    }

    public static void addBillingEventListener(@NonNull BillingEventListener listener) {
        eventListeners.addIfAbsent(listener);
    }

    public static void removeBillingEventListener(@NonNull BillingEventListener listener) {
        eventListeners.remove(listener);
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

    private static void drainConnectCallbacks(boolean connected) {
        List<ReadyCallback> callbacks;
        synchronized (connectionLock) {
            isConnecting = false;
            callbacks = new ArrayList<>(pendingConnectCallbacks);
            pendingConnectCallbacks.clear();
        }
        for (ReadyCallback cb : callbacks) {
            try {
                cb.onReady(connected);
            } catch (Throwable ignored) {
            }
        }
    }

    private static void ensureConnected(@Nullable ReadyCallback onReady) {
        BillingClient client;
        synchronized (connectionLock) {
            client = billingClient;
            if (client == null) {
                if (onReady != null) onReady.onReady(false);
                return;
            }
            if (client.isReady()) {
                if (onReady != null) onReady.onReady(true);
                return;
            }
            if (onReady != null) {
                pendingConnectCallbacks.add(onReady);
            }
            if (isConnecting) {
                return;
            }
            isConnecting = true;
        }

        try {
            client.startConnection(new BillingClientStateListener() {
                @Override
                public void onBillingSetupFinished(@NonNull BillingResult billingResult) {
                    boolean ok = billingResult.getResponseCode() == BillingClient.BillingResponseCode.OK;
                    if (ok) {
                        queryProductDetails();
                        queryActivePurchases(null);
                    }
                    drainConnectCallbacks(ok);
                }

                @Override
                public void onBillingServiceDisconnected() {
                    drainConnectCallbacks(false);
                }
            });
        } catch (Throwable ignored) {
            drainConnectCallbacks(false);
        }
    }

    private static void queryProductDetails() {
        BillingClient client = billingClient;
        if (client == null || !client.isReady()) return;
        QueryProductDetailsParams.Product product = QueryProductDetailsParams.Product.newBuilder()
            .setProductId(PRODUCT_ID_AD_FREE)
            .setProductType(BillingClient.ProductType.SUBS)
            .build();
        QueryProductDetailsParams params = QueryProductDetailsParams.newBuilder()
            .setProductList(Collections.singletonList(product))
            .build();
        try {
            client.queryProductDetailsAsync(params, (billingResult, queryResult) -> {
                List<ProductDetails> productDetailsList = queryResult != null ? queryResult.getProductDetailsList() : null;
                if (billingResult.getResponseCode() != BillingClient.BillingResponseCode.OK || productDetailsList == null) {
                    return;
                }
                for (ProductDetails details : productDetailsList) {
                    if (!PRODUCT_ID_AD_FREE.equals(details.getProductId())) continue;
                    cachedProductDetails = details;
                    List<ProductDetails.SubscriptionOfferDetails> offers = details.getSubscriptionOfferDetails();
                    ProductDetails.SubscriptionOfferDetails monthlyOffer = selectPreferredOffer(offers, BASE_PLAN_MONTHLY);
                    ProductDetails.SubscriptionOfferDetails yearlyOffer = selectPreferredOffer(offers, BASE_PLAN_YEARLY);

                    if (monthlyOffer != null) {
                        monthlyOfferToken = monthlyOffer.getOfferToken();
                        List<ProductDetails.PricingPhase> phases = monthlyOffer.getPricingPhases().getPricingPhaseList();
                        if (!phases.isEmpty()) {
                            String formatted = phases.get(phases.size() - 1).getFormattedPrice();
                            if (formatted != null && !formatted.isEmpty()) {
                                monthlyPriceRaw = formatted;
                                monthlyPriceLabel = formatted;
                            }
                        }
                    }
                    if (yearlyOffer != null) {
                        yearlyOfferToken = yearlyOffer.getOfferToken();
                        List<ProductDetails.PricingPhase> phases = yearlyOffer.getPricingPhases().getPricingPhaseList();
                        if (!phases.isEmpty()) {
                            String formatted = phases.get(phases.size() - 1).getFormattedPrice();
                            if (formatted != null && !formatted.isEmpty()) {
                                yearlyPriceRaw = formatted;
                                yearlyPriceLabel = formatted;
                            }
                        }
                    }
                    boolean currentAdFree = appContext != null && isAdFree(appContext);
                    emitBillingEvent(currentAdFree, "prices_updated");
                    break;
                }
            });
        } catch (Throwable ignored) {
        }
    }

    public static void refreshPurchases(@Nullable BooleanCallback callback) {
        Context ctx = appContext;
        BillingClient client = billingClient;
        if (client == null || !client.isReady()) {
            ensureConnected(connected -> {
                if (connected) {
                    queryActivePurchases(callback);
                } else if (callback != null) {
                    boolean cached = ctx != null && isAdFree(ctx);
                    getMainHandler().post(() -> callback.onResult(cached));
                }
            });
            return;
        }
        queryActivePurchases(callback);
    }

    private static void queryActivePurchases(@Nullable BooleanCallback callback) {
        Context ctx = appContext;
        BillingClient client = billingClient;
        if (client == null || !client.isReady()) {
            if (callback != null) {
                boolean cached = ctx != null && isAdFree(ctx);
                getMainHandler().post(() -> callback.onResult(cached));
            }
            return;
        }
        QueryPurchasesParams params = QueryPurchasesParams.newBuilder()
            .setProductType(BillingClient.ProductType.SUBS)
            .build();
        try {
            client.queryPurchasesAsync(params, (billingResult, purchases) -> {
                boolean prev = ctx != null && isAdFree(ctx);
                List<PurchaseSnapshot> snapshots = toSnapshots(purchases);
                EvaluationResult eval = evaluatePurchaseSnapshots(snapshots);
                if (billingResult.getResponseCode() == BillingClient.BillingResponseCode.OK) {
                    for (String token : eval.tokensToAcknowledge) {
                        acknowledgeTokenWithRetry(token, 0);
                    }
                }
                boolean next = resolveQueriedAdFreeState(billingResult.getResponseCode(), prev, eval);
                setAdFree(next, "synced", false);
                if (callback != null) {
                    getMainHandler().post(() -> callback.onResult(next));
                }
            });
        } catch (Throwable ignored) {
            if (callback != null) {
                boolean cached = ctx != null && isAdFree(ctx);
                getMainHandler().post(() -> callback.onResult(cached));
            }
        }
    }

    private static void handleUpdatedPurchases(@NonNull List<Purchase> purchases) {
        Context ctx = appContext;
        boolean prev = ctx != null && isAdFree(ctx);
        EvaluationResult eval = evaluatePurchaseSnapshots(toSnapshots(purchases));
        if (eval.hasPurchased) {
            for (String token : eval.tokensToAcknowledge) {
                acknowledgeTokenWithRetry(token, 0);
            }
            setAdFree(true, "purchased", true);
        } else if (eval.hasPending) {
            // Preserve existing active status if any; notify JS that payment is pending approval
            emitBillingEvent(prev, "pending");
        }
    }

    private static List<PurchaseSnapshot> toSnapshots(@Nullable List<Purchase> purchases) {
        if (purchases == null || purchases.isEmpty()) return Collections.emptyList();
        List<PurchaseSnapshot> out = new ArrayList<>(purchases.size());
        for (Purchase p : purchases) {
            if (p != null) {
                out.add(new PurchaseSnapshot(
                    p.getPurchaseState(),
                    p.getProducts(),
                    p.isAcknowledged(),
                    p.getPurchaseToken()
                ));
            }
        }
        return out;
    }

    private static void acknowledgeTokenWithRetry(@NonNull String purchaseToken, int attempt) {
        BillingClient client = billingClient;
        if (client == null || !client.isReady()) {
            if (attempt < ACK_RETRY_DELAYS_MS.length) {
                getMainHandler().postDelayed(
                    () -> ensureConnected(connected -> {
                        if (connected) acknowledgeTokenWithRetry(purchaseToken, attempt + 1);
                    }),
                    ACK_RETRY_DELAYS_MS[attempt]
                );
            }
            return;
        }
        AcknowledgePurchaseParams ackParams = AcknowledgePurchaseParams.newBuilder()
            .setPurchaseToken(purchaseToken)
            .build();
        try {
            client.acknowledgePurchase(ackParams, result -> {
                if (result.getResponseCode() != BillingClient.BillingResponseCode.OK
                    && attempt < ACK_RETRY_DELAYS_MS.length) {
                    getMainHandler().postDelayed(
                        () -> acknowledgeTokenWithRetry(purchaseToken, attempt + 1),
                        ACK_RETRY_DELAYS_MS[attempt]
                    );
                }
            });
        } catch (Throwable ignored) {
            if (attempt < ACK_RETRY_DELAYS_MS.length) {
                getMainHandler().postDelayed(
                    () -> acknowledgeTokenWithRetry(purchaseToken, attempt + 1),
                    ACK_RETRY_DELAYS_MS[attempt]
                );
            }
        }
    }

    public static void launchSubscription(
        @NonNull Activity activity,
        @NonNull String basePlanId,
        @NonNull MessageCallback callback
    ) {
        init(activity);
        if (isAdFree(activity)) {
            getMainHandler().post(() -> callback.onResult(true, "already_owned", "Ad-Free PRO is already active."));
            return;
        }
        if (purchaseInFlight) {
            getMainHandler().post(() -> callback.onResult(false, "connecting", "Google Play checkout is already opening."));
            return;
        }
        BillingClient client = billingClient;
        if (client == null || !client.isReady()) {
            ensureConnected(null);
            getMainHandler().post(() -> callback.onResult(false, "connecting", "Connecting to Google Play Billing. Please try again in a moment."));
            return;
        }
        ProductDetails details = cachedProductDetails;
        String offerToken = BASE_PLAN_YEARLY.equals(basePlanId) ? yearlyOfferToken : monthlyOfferToken;
        if (details == null || offerToken == null || offerToken.isEmpty()) {
            queryProductDetails();
            getMainHandler().post(() -> callback.onResult(false, "not_ready", "Preparing Google Play subscription plans. Please try again in a moment."));
            return;
        }
        BillingFlowParams.ProductDetailsParams productParams = BillingFlowParams.ProductDetailsParams.newBuilder()
            .setProductDetails(details)
            .setOfferToken(offerToken)
            .build();
        BillingFlowParams flowParams = BillingFlowParams.newBuilder()
            .setProductDetailsParamsList(Collections.singletonList(productParams))
            .build();

        purchaseInFlight = true;
        getMainHandler().removeCallbacks(purchaseInFlightResetRunnable);
        getMainHandler().postDelayed(purchaseInFlightResetRunnable, PURCHASE_IN_FLIGHT_TIMEOUT_MS);

        try {
            BillingResult result = client.launchBillingFlow(activity, flowParams);
            int code = result.getResponseCode();
            if (code == BillingClient.BillingResponseCode.OK) {
                getMainHandler().post(() -> callback.onResult(true, "opened", "Opened Google Play checkout."));
            } else if (code == BillingClient.BillingResponseCode.ITEM_ALREADY_OWNED) {
                clearPurchaseInFlight();
                refreshPurchases(isAdFree -> emitBillingEvent(isAdFree, "already_owned"));
                getMainHandler().post(() -> callback.onResult(true, "already_owned", "Ad-Free PRO is already active."));
            } else if (code == BillingClient.BillingResponseCode.USER_CANCELED) {
                clearPurchaseInFlight();
                getMainHandler().post(() -> callback.onResult(false, "canceled", ""));
            } else {
                clearPurchaseInFlight();
                getMainHandler().post(() -> callback.onResult(false, "launch_failed", "Could not open Google Play checkout. (" + code + ")"));
            }
        } catch (Throwable t) {
            clearPurchaseInFlight();
            getMainHandler().post(() -> callback.onResult(false, "launch_failed", "Could not open Google Play checkout."));
        }
    }

    public static boolean openManageSubscription(@NonNull Activity activity) {
        String url = "https://play.google.com/store/account/subscriptions?sku="
            + PRODUCT_ID_AD_FREE + "&package=" + activity.getPackageName();
        try {
            Intent intent = new Intent(Intent.ACTION_VIEW, Uri.parse(url));
            intent.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK);
            activity.startActivity(intent);
            return true;
        } catch (Throwable ignored) {
            return false;
        }
    }
}
