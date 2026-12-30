package com.allpick.office;

import android.app.Activity;
import android.content.ClipData;
import android.content.ClipboardManager;
import android.content.Context;
import android.content.Intent;
import android.content.SharedPreferences;
import android.net.Uri;
import android.os.Build;
import android.widget.Toast;

import androidx.annotation.NonNull;

import com.google.android.play.core.review.ReviewInfo;
import com.google.android.play.core.review.ReviewManager;
import com.google.android.play.core.review.ReviewManagerFactory;

import java.util.Locale;

/**
 * Handles Google Play official In-App Review (policy-compliant: no custom pre-gating,
 * triggered only after >= 2 successful document saves/exports with a 30-day local cooldown)
 * and one-tap diagnostic Bug Report / Feedback emails routed to contact@allpick.org.
 */
public final class AppFeedbackHelper {
    public static final String SUPPORT_EMAIL = "contact@allpick.org";
    public static final int MIN_SUCCESSES_FOR_REVIEW = 2;
    public static final long REVIEW_COOLDOWN_MS = 30L * 24L * 60L * 60L * 1000L;

    private static final String PREFS_NAME = "allpick_feedback_prefs";
    private static final String KEY_SUCCESS_COUNT = "success_action_count";
    private static final String KEY_LAST_REVIEW_PROMPT_MS = "last_review_prompt_ms";

    private AppFeedbackHelper() {}

    static boolean shouldPromptReview(int successCount, long lastPromptMs, long nowMs) {
        if (successCount < MIN_SUCCESSES_FOR_REVIEW) return false;
        if (lastPromptMs > 0L && (nowMs - lastPromptMs) < REVIEW_COOLDOWN_MS) return false;
        return true;
    }

    public static boolean recordSuccessAndMaybePrompt(@NonNull Activity activity) {
        return recordSuccessAndMaybePrompt(activity, System.currentTimeMillis());
    }

    static boolean recordSuccessAndMaybePrompt(@NonNull Activity activity, long nowMs) {
        SharedPreferences prefs = activity.getApplicationContext()
            .getSharedPreferences(PREFS_NAME, Context.MODE_PRIVATE);
        int nextCount = prefs.getInt(KEY_SUCCESS_COUNT, 0) + 1;
        long lastPromptMs = prefs.getLong(KEY_LAST_REVIEW_PROMPT_MS, 0L);

        if (!shouldPromptReview(nextCount, lastPromptMs, nowMs)) {
            prefs.edit().putInt(KEY_SUCCESS_COUNT, nextCount).apply();
            return false;
        }

        prefs.edit()
            .putInt(KEY_SUCCESS_COUNT, nextCount)
            .putLong(KEY_LAST_REVIEW_PROMPT_MS, nowMs)
            .apply();

        if (isRobolectric() || activity.isFinishing() || activity.isDestroyed()) {
            return true;
        }

        try {
            ReviewManager manager = ReviewManagerFactory.create(activity);
            manager.requestReviewFlow().addOnCompleteListener(task -> {
                if (task.isSuccessful() && !activity.isFinishing() && !activity.isDestroyed()) {
                    try {
                        ReviewInfo info = task.getResult();
                        if (info != null) {
                            manager.launchReviewFlow(activity, info);
                        }
                    } catch (Throwable ignored) {
                    }
                }
            });
        } catch (Throwable ignored) {
        }
        return true;
    }

    static Intent buildBugReportIntent(
        @NonNull Context context,
        @NonNull String appName,
        @NonNull String subjectSuffix,
        @NonNull String bodyHint
    ) {
        String diagnostics = bodyHint
            + "\n\n\n---\n"
            + "App: " + appName + " (" + context.getPackageName() + ")\n"
            + "Version: " + BuildConfig.VERSION_NAME + " (" + BuildConfig.VERSION_CODE + ")\n"
            + "Device: " + Build.MANUFACTURER + " " + Build.MODEL + "\n"
            + "Android: " + Build.VERSION.RELEASE + " (SDK " + Build.VERSION.SDK_INT + ")\n"
            + "Locale: " + Locale.getDefault().toLanguageTag();

        Intent intent = new Intent(Intent.ACTION_SENDTO, Uri.parse("mailto:"));
        intent.putExtra(Intent.EXTRA_EMAIL, new String[]{SUPPORT_EMAIL});
        intent.putExtra(Intent.EXTRA_SUBJECT, "[" + appName + " v" + BuildConfig.VERSION_NAME + "] " + subjectSuffix);
        intent.putExtra(Intent.EXTRA_TEXT, diagnostics);
        return intent;
    }

    public static boolean openBugReportEmail(
        @NonNull Activity activity,
        @NonNull String appName,
        @NonNull String subjectSuffix,
        @NonNull String bodyHint,
        @NonNull String chooserTitle,
        @NonNull String noEmailFallbackMsg
    ) {
        Intent intent = buildBugReportIntent(activity, appName, subjectSuffix, bodyHint);
        try {
            if (intent.resolveActivity(activity.getPackageManager()) != null) {
                Intent chooser = Intent.createChooser(intent, chooserTitle);
                activity.startActivity(chooser);
                return true;
            }
        } catch (Throwable ignored) {
        }
        copyEmailAndToast(activity, noEmailFallbackMsg);
        return false;
    }

    private static void copyEmailAndToast(@NonNull Activity activity, @NonNull String message) {
        try {
            ClipboardManager cm = (ClipboardManager) activity.getSystemService(Context.CLIPBOARD_SERVICE);
            if (cm != null) {
                cm.setPrimaryClip(ClipData.newPlainText("Allpick Support Email", SUPPORT_EMAIL));
            }
        } catch (Throwable ignored) {
        }
        Toast.makeText(activity, message, Toast.LENGTH_LONG).show();
    }

    private static boolean isRobolectric() {
        String fp = Build.FINGERPRINT;
        return fp != null && fp.toLowerCase(Locale.US).contains("robolectric");
    }
}
