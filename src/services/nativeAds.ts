import { Capacitor, registerPlugin, type PluginListenerHandle } from '@capacitor/core';

export type BillingMessageCode =
  | 'android_only'
  | 'connecting'
  | 'not_ready'
  | 'opened'
  | 'already_owned'
  | 'canceled'
  | 'launch_failed';

export type BillingEventCode =
  | 'purchased'
  | 'pending'
  | 'already_owned'
  | 'failed'
  | 'prices_updated'
  | 'synced';

export interface BillingStatus {
  isAdFree: boolean;
  productId: string;
  monthlyPriceRaw?: string;
  yearlyPriceRaw?: string;
  monthlyPrice: string;
  yearlyPrice: string;
  eventCode?: BillingEventCode;
}

export interface PurchaseResult {
  ok: boolean;
  code?: BillingMessageCode;
  message: string;
  isAdFree?: boolean;
}

export const SUPPORT_EMAIL = 'contact@allpick.org';

export interface BugReportOptions {
  subjectSuffix: string;
  bodyHint: string;
  chooserTitle: string;
  noEmailMsg: string;
}

interface AdMobBridgePlugin {
  showBeforeAction(): Promise<void>;
  notifyAction(options?: { recordSuccess?: boolean }): Promise<void>;
  openBugReport(options: BugReportOptions): Promise<{ opened: boolean; copiedFallback: boolean }>;
  getBillingStatus(): Promise<BillingStatus>;
  purchaseSubscription(options: { plan: 'monthly' | 'yearly' }): Promise<PurchaseResult>;
  restorePurchases(): Promise<BillingStatus>;
  openManageSubscription(): Promise<{ opened: boolean }>;
  addListener(
    eventName: 'billingStatusChanged',
    listenerFunc: (status: BillingStatus) => void,
  ): Promise<PluginListenerHandle>;
}

const AdMobBridge = registerPlugin<AdMobBridgePlugin>('AdMobBridge');

const DEFAULT_BILLING_STATUS: BillingStatus = {
  isAdFree: false,
  productId: 'allpick_ad_free',
  monthlyPriceRaw: '',
  yearlyPriceRaw: '',
  monthlyPrice: '',
  yearlyPrice: '',
};

/**
 * Plays a pre-use interstitial ad before the user opens or creates a document
 * (skips automatically if subscribed to Ad-Free PRO or on web).
 */
export async function showPreUseAd(): Promise<void> {
  if (!Capacitor.isNativePlatform()) return;
  try {
    await AdMobBridge.showBeforeAction();
  } catch {
    // Never block opening a document if native bridge fails
  }
}

/**
 * Notifies native AdMob manager after a document session finishes (save/export/close)
 * so post-use interstitial runs once the 45-second policy-safe cooldown has elapsed.
 * When recordSuccess is true (save/export), also records eligibility for Play In-App Review
 * (30-day cooldown, >= 2 successes) strictly after any interstitial closes.
 */
export function notifyAdAction(recordSuccess = false): void {
  if (!Capacitor.isNativePlatform()) return;
  AdMobBridge.notifyAction({ recordSuccess }).catch(() => {
    // Ignore when running outside native Android container
  });
}

/**
 * Opens a pre-filled diagnostic bug report / feedback email to contact@allpick.org.
 * Uses native Android chooser + clipboard fallback toast inside Capacitor, and mailto:/clipboard on web.
 */
export async function openNativeBugReport(
  options: BugReportOptions,
): Promise<{ opened: boolean; webCopied: boolean }> {
  if (Capacitor.isNativePlatform()) {
    try {
      const res = await AdMobBridge.openBugReport(options);
      return { opened: Boolean(res?.opened), webCopied: false };
    } catch {
      return { opened: false, webCopied: false };
    }
  }
  const subject = encodeURIComponent(`[AllPick Office] ${options.subjectSuffix}`);
  const body = encodeURIComponent(`${options.bodyHint}\n\n\n---\nApp: AllPick Office (Web)`);
  try {
    window.location.href = `mailto:${SUPPORT_EMAIL}?subject=${subject}&body=${body}`;
    return { opened: true, webCopied: false };
  } catch {
    try {
      await navigator.clipboard?.writeText(SUPPORT_EMAIL);
    } catch {
      // Ignore clipboard permission errors
    }
    return { opened: false, webCopied: true };
  }
}

export async function getBillingStatus(): Promise<BillingStatus> {
  if (!Capacitor.isNativePlatform()) return DEFAULT_BILLING_STATUS;
  try {
    return await AdMobBridge.getBillingStatus();
  } catch {
    return DEFAULT_BILLING_STATUS;
  }
}

export async function purchaseAdFree(plan: 'monthly' | 'yearly'): Promise<PurchaseResult> {
  if (!Capacitor.isNativePlatform()) {
    return {
      ok: false,
      code: 'android_only',
      message: 'Google Play subscriptions are available in the Android app.',
    };
  }
  try {
    return await AdMobBridge.purchaseSubscription({ plan });
  } catch {
    return {
      ok: false,
      code: 'not_ready',
      message: 'Preparing Google Play subscription plans. Please try again in a moment.',
    };
  }
}

export async function restoreAdFreePurchases(): Promise<boolean> {
  if (!Capacitor.isNativePlatform()) return false;
  try {
    const res = await AdMobBridge.restorePurchases();
    return Boolean(res?.isAdFree);
  } catch {
    return false;
  }
}

export async function openManageSubscription(): Promise<boolean> {
  if (Capacitor.isNativePlatform()) {
    try {
      const res = await AdMobBridge.openManageSubscription();
      return Boolean(res?.opened);
    } catch {
      return false;
    }
  }
  try {
    window.open(
      'https://play.google.com/store/account/subscriptions?sku=allpick_ad_free&package=com.allpick.office',
      '_blank',
      'noopener,noreferrer',
    );
    return true;
  } catch {
    return false;
  }
}

export async function listenBillingStatusChanged(
  onUpdate: (status: BillingStatus) => void,
): Promise<(() => void) | null> {
  if (!Capacitor.isNativePlatform()) return null;
  try {
    const handle = await AdMobBridge.addListener('billingStatusChanged', onUpdate);
    return () => {
      handle.remove().catch(() => {});
    };
  } catch {
    return null;
  }
}
