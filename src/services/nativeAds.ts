import { Capacitor, registerPlugin } from '@capacitor/core';

interface AdMobBridgePlugin {
  notifyAction(): Promise<void>;
}

const AdMobBridge = registerPlugin<AdMobBridgePlugin>('AdMobBridge');

/**
 * Notifies native AdMob manager of a user document action (open/save) so
 * polite interstitial ads follow the same 3-action / 90-second cooldown policy
 * as all other Allpick Android apps. No-op on web.
 */
export function notifyAdAction(): void {
  if (!Capacitor.isNativePlatform()) return;
  AdMobBridge.notifyAction().catch(() => {
    // Ignore when running outside native Android container
  });
}
