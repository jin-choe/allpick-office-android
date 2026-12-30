package com.allpick.office;

import com.android.billingclient.api.BillingClient;
import com.android.billingclient.api.Purchase;

import org.junit.Test;

import java.util.Arrays;
import java.util.Collections;
import java.util.List;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertFalse;
import static org.junit.Assert.assertNotNull;
import static org.junit.Assert.assertNull;
import static org.junit.Assert.assertTrue;

public class AdFreeBillingLogicTest {

    @Test
    public void constantsMatchPlayConsoleProductAndBasePlans() {
        assertEquals("allpick_ad_free", AdFreeBillingManager.PRODUCT_ID_AD_FREE);
        assertEquals("monthly", AdFreeBillingManager.BASE_PLAN_MONTHLY);
        assertEquals("yearly", AdFreeBillingManager.BASE_PLAN_YEARLY);
    }

    @Test
    public void selectPreferredOffer_prefersBasePlanWithoutPromoOfferId() {
        List<AdFreeBillingManager.OfferSnapshot> offers = Arrays.asList(
            new AdFreeBillingManager.OfferSnapshot("monthly", "promo_trial", "tok_promo", "₩0"),
            new AdFreeBillingManager.OfferSnapshot("monthly", null, "tok_base_monthly", "₩5,000"),
            new AdFreeBillingManager.OfferSnapshot("monthly", "winback_offer", "tok_winback", "₩2,500"),
            new AdFreeBillingManager.OfferSnapshot("yearly", null, "tok_base_yearly", "₩30,000")
        );

        AdFreeBillingManager.OfferSnapshot monthly =
            AdFreeBillingManager.selectPreferredOfferSnapshot(offers, "monthly");
        AdFreeBillingManager.OfferSnapshot yearly =
            AdFreeBillingManager.selectPreferredOfferSnapshot(offers, "yearly");
        AdFreeBillingManager.OfferSnapshot missing =
            AdFreeBillingManager.selectPreferredOfferSnapshot(offers, "weekly");

        assertNotNull(monthly);
        assertEquals("tok_base_monthly", monthly.offerToken);
        assertNotNull(yearly);
        assertEquals("tok_base_yearly", yearly.offerToken);
        assertNull(missing);
    }

    @Test
    public void evaluatePurchaseSnapshots_handlesPurchasedPendingAndAckQueue() {
        List<AdFreeBillingManager.PurchaseSnapshot> purchasedUnacked = Collections.singletonList(
            new AdFreeBillingManager.PurchaseSnapshot(
                Purchase.PurchaseState.PURCHASED,
                Collections.singletonList("allpick_ad_free"),
                false,
                "token_123"
            )
        );
        AdFreeBillingManager.EvaluationResult resPurchased =
            AdFreeBillingManager.evaluatePurchaseSnapshots(purchasedUnacked);
        assertTrue(resPurchased.hasPurchased);
        assertFalse(resPurchased.hasPending);
        assertEquals(Collections.singletonList("token_123"), resPurchased.tokensToAcknowledge);

        List<AdFreeBillingManager.PurchaseSnapshot> pendingOnly = Collections.singletonList(
            new AdFreeBillingManager.PurchaseSnapshot(
                Purchase.PurchaseState.PENDING,
                Collections.singletonList("allpick_ad_free"),
                false,
                "token_pending"
            )
        );
        AdFreeBillingManager.EvaluationResult resPending =
            AdFreeBillingManager.evaluatePurchaseSnapshots(pendingOnly);
        assertFalse(resPending.hasPurchased);
        assertTrue(resPending.hasPending);
        assertTrue(resPending.tokensToAcknowledge.isEmpty());
    }

    @Test
    public void resolveQueriedAdFreeState_revokesOnEmptyOkAndPreservesWhenOffline() {
        AdFreeBillingManager.EvaluationResult empty =
            AdFreeBillingManager.evaluatePurchaseSnapshots(Collections.emptyList());
        AdFreeBillingManager.EvaluationResult pending =
            AdFreeBillingManager.evaluatePurchaseSnapshots(Collections.singletonList(
                new AdFreeBillingManager.PurchaseSnapshot(
                    Purchase.PurchaseState.PENDING,
                    Collections.singletonList("allpick_ad_free"),
                    false,
                    "tok_p"
                )
            ));

        assertFalse(AdFreeBillingManager.resolveQueriedAdFreeState(
            BillingClient.BillingResponseCode.OK, true, empty
        ));
        assertTrue(AdFreeBillingManager.resolveQueriedAdFreeState(
            BillingClient.BillingResponseCode.SERVICE_UNAVAILABLE, true, empty
        ));
        assertTrue(AdFreeBillingManager.resolveQueriedAdFreeState(
            BillingClient.BillingResponseCode.OK, true, pending
        ));
        assertFalse(AdFreeBillingManager.resolveQueriedAdFreeState(
            BillingClient.BillingResponseCode.OK, false, pending
        ));
    }
}
