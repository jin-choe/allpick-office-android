package com.allpick.office;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertFalse;
import static org.junit.Assert.assertTrue;

import org.junit.Test;

public class AppFeedbackHelperTest {

    @Test
    public void reviewThresholdAnd30DayCooldownAreEnforced() {
        long dayMs = 24L * 60L * 60L * 1000L;
        long t0 = 1_700_000_000_000L;

        // Fewer than 2 successful actions -> never prompt
        assertFalse(AppFeedbackHelper.shouldPromptReview(0, 0L, t0));
        assertFalse(AppFeedbackHelper.shouldPromptReview(1, 0L, t0));

        // 2nd successful action with no prior prompt -> eligible
        assertTrue(AppFeedbackHelper.shouldPromptReview(2, 0L, t0));

        // Within 30-day cooldown -> blocked
        assertFalse(AppFeedbackHelper.shouldPromptReview(5, t0, t0 + 29L * dayMs));

        // After 30-day cooldown -> eligible again
        assertTrue(AppFeedbackHelper.shouldPromptReview(5, t0, t0 + 30L * dayMs));

        assertEquals("contact@allpick.org", AppFeedbackHelper.SUPPORT_EMAIL);
    }
}
