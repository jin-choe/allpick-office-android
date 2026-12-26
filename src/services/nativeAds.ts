import { Capacitor, registerPlugin } from '@capacitor/core';

export type BillingMessageCode =
  | 'android_only'
  | 'connecting'
  | 'not_ready'
  | 'opened'
  | 'launch_failed';

export interface BillingStatus {
  isAdFree: boolean;
  productId: string;
  monthlyPriceRaw?: string;
  yearlyPriceRaw?: string;
  monthlyPrice: string;
  yearlyPrice: string;
}

export interface PurchaseResult {
  ok: boolean;
  code?: BillingMessageCode;
  message: string;
  isAdFree?: boolean;
}

interface AdMobBridgePlugin {
  showBeforeAction(): Promise<void>;
  notifyAction(): Promise<void>;
  getBillingStatus(): Promise<BillingStatus>;
  purchaseSubscription(options: { plan: 'monthly' | 'yearly' }): Promise<PurchaseResult>;
  restorePurchases(): Promise<{ isAdFree: boolean }>;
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
 */
export function notifyAdAction(): void {
  if (!Capacitor.isNativePlatform()) return;
  AdMobBridge.notifyAction().catch(() => {
    // Ignore when running outside native Android container
  });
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
