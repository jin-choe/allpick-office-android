package com.allpick.office;

import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;

@CapacitorPlugin(name = "AdMobBridge")
public class AdMobBridgePlugin extends Plugin {
    @PluginMethod
    public void notifyAction(PluginCall call) {
        if (getActivity() instanceof MainActivity) {
            final MainActivity activity = (MainActivity) getActivity();
            activity.runOnUiThread(activity::maybeShowPoliteInterstitial);
        }
        call.resolve();
    }
}
