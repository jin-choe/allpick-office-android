package com.allpick.office;

import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;

@CapacitorPlugin(name = "AdMobBridge")
public class AdMobBridgePlugin extends Plugin {
    @PluginMethod
    public void showBeforeAction(PluginCall call) {
        if (getActivity() instanceof MainActivity) {
            final MainActivity activity = (MainActivity) getActivity();
            activity.runOnUiThread(() -> activity.showBeforeAction(call::resolve));
            return;
        }
        call.resolve();
    }

    @PluginMethod
    public void notifyAction(PluginCall call) {
        boolean recordSuccess = Boolean.TRUE.equals(call.getBoolean("recordSuccess", false));
        if (getActivity() instanceof MainActivity) {
            final MainActivity activity = (MainActivity) getActivity();
            activity.runOnUiThread(() -> activity.maybeShowPoliteInterstitial(() -> {
                if (recordSuccess) {
                    AppFeedbackHelper.recordSuccessAndMaybePrompt(activity);
                }
            }));
        }
        call.resolve();
    }

    @PluginMethod
    public void openBugReport(PluginCall call) {
        String subjectSuffix = call.getString("subjectSuffix", "Bug Report / Feedback");
        String bodyHint = call.getString("bodyHint", "Please describe the issue or feedback below:");
        String chooserTitle = call.getString("chooserTitle", "Report a Bug / Feedback");
        String noEmailMsg = call.getString("noEmailMsg", "No email app found. Support email copied: " + AppFeedbackHelper.SUPPORT_EMAIL);
        if (!(getActivity() instanceof MainActivity)) {
            JSObject res = new JSObject();
            res.put("opened", false);
            res.put("copiedFallback", false);
            call.resolve(res);
            return;
        }
        final MainActivity activity = (MainActivity) getActivity();
        activity.runOnUiThread(() -> {
            String appName = activity.getString(R.string.app_name);
            boolean opened = AppFeedbackHelper.openBugReportEmail(
                activity,
                appName,
                subjectSuffix,
                bodyHint,
                chooserTitle,
                noEmailMsg
            );
            JSObject res = new JSObject();
            res.put("opened", opened);
            res.put("copiedFallback", !opened);
            call.resolve(res);
        });
    }

    @PluginMethod
    public void getBillingStatus(PluginCall call) {
        JSObject res = new JSObject();
        boolean isAdFree = getContext() != null && AdFreeBillingManager.isAdFree(getContext());
        res.put("isAdFree", isAdFree);
        res.put("productId", AdFreeBillingManager.PRODUCT_ID_AD_FREE);
        res.put("monthlyPriceRaw", AdFreeBillingManager.getMonthlyPriceRaw());
        res.put("yearlyPriceRaw", AdFreeBillingManager.getYearlyPriceRaw());
        res.put("monthlyPrice", AdFreeBillingManager.getMonthlyPriceLabel());
        res.put("yearlyPrice", AdFreeBillingManager.getYearlyPriceLabel());
        call.resolve(res);
    }

    @PluginMethod
    public void purchaseSubscription(PluginCall call) {
        String plan = call.getString("plan", AdFreeBillingManager.BASE_PLAN_MONTHLY);
        if (!(getActivity() instanceof MainActivity)) {
            JSObject res = new JSObject();
            res.put("ok", false);
            res.put("code", "android_only");
            res.put("message", "Google Play subscriptions are available in the Android app.");
            call.resolve(res);
            return;
        }
        final MainActivity activity = (MainActivity) getActivity();
        activity.runOnUiThread(() -> AdFreeBillingManager.launchSubscription(activity, plan, (ok, code, message) -> {
            JSObject res = new JSObject();
            res.put("ok", ok);
            res.put("code", code);
            res.put("message", message);
            res.put("isAdFree", AdFreeBillingManager.isAdFree(activity));
            call.resolve(res);
        }));
    }

    @PluginMethod
    public void restorePurchases(PluginCall call) {
        if (getContext() == null) {
            JSObject res = new JSObject();
            res.put("isAdFree", false);
            call.resolve(res);
            return;
        }
        AdFreeBillingManager.refreshPurchases(isAdFree -> {
            JSObject res = new JSObject();
            res.put("isAdFree", isAdFree);
            call.resolve(res);
        });
    }
}
