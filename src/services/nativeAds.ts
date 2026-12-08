import { Capacitor, registerPlugin } from '@capacitor/core';

export interface BillingStatus {
  isAdFree: boolean;
  productId: string;
  monthlyPrice: string;
  yearlyPrice: string;
}

export interface PurchaseResult {
  ok: boolean;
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
  monthlyPrice: '₩5,000 / 월',
  yearlyPrice: '₩30,000 / 년',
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
      message: 'Android 앱에서 Google Play 정기결제로 구독할 수 있습니다.',
    };
  }
  try {
    return await AdMobBridge.purchaseSubscription({ plan });
  } catch {
    return {
      ok: false,
      message: 'Google Play 구독 상품을 준비 중입니다. 잠시 후 다시 시도해 주세요.',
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
