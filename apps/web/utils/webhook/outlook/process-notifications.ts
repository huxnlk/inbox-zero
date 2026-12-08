import { after } from "next/server";
import { processHistoryForUser } from "@/utils/webhook/outlook/process-history";
import { processOutlookLifecycleNotification } from "@/app/api/outlook/webhook/process-lifecycle";
import type { Logger } from "@/utils/logger";
import type { OutlookWebhookNotification } from "@/utils/webhook/outlook/types";
import { handleWebhookError } from "@/utils/webhook/error-handler";
import { runWithBackgroundLoggerFlush } from "@/utils/logger-flush";
import {
  cleanupWebhookAccountOnRateLimitSkip,
  getWebhookEmailAccount,
} from "@/utils/webhook/validate-webhook-account";
import { getEmailProviderRateLimitState } from "@/utils/email/rate-limit";
import { isMicrosoftProvider } from "@/utils/email/provider-types";
import { catchUpAfterOutlookRateLimit } from "@/utils/outlook/rate-limit-catch-up";
import { markOutlookRateLimitCatchUp } from "@/utils/redis/outlook-rate-limit-catch-up";

import { notifyMailboxChanged } from "@/utils/mailbox-push";

export async function processNotificationsAsync(
  notifications: OutlookWebhookNotification[],
  log: Logger,
  notifiedAccounts: Set<string>,
  retryOnFailure = false,
) {
  for (const notification of notifications) {
    const { subscriptionId } = notification;
    const logger = log.with({
      subscriptionId,
      ...(notification.resourceData?.id
        ? { messageId: notification.resourceData.id }
        : {}),
    });

    try {
      if (notification.lifecycleEvent) {
        await processOutlookLifecycleNotification({
          notification,
          logger,
        });
        continue;
      }

      if (!notification.resourceData) {
        logger.warn("Skipping Outlook notification without resource data");
        continue;
      }

      const { resourceData } = notification;

      logger.info("Processing notification", {
        changeType: notification.changeType,
      });

      const emailAccount = await getWebhookEmailAccount(
        { watchEmailsSubscriptionId: subscriptionId },
        logger,
      );
      if (emailAccount && !notifiedAccounts.has(emailAccount.id)) {
        notifiedAccounts.add(emailAccount.id);
        // One notification per account per webhook, without waiting on Apple
        // or delaying later notifications in this batch.
        after(() =>
          notifyMailboxChanged({
            emailAccountId: emailAccount.id,
            logger,
          }),
        );
      }
      if (emailAccount && (await isOutlookRateLimited(emailAccount, logger))) {
        if (retryOnFailure) throw new Error("Outlook account is rate limited");
        continue;
      }

      await processHistoryForUser({
        preloadedEmailAccount: emailAccount,
        subscriptionId,
        resourceData,
        isNewMessage: notification.changeType === "created",
        retryOnFailure,
        logger,
      });

      if (emailAccount) {
        after(() =>
          runWithBackgroundLoggerFlush({
            logger,
            task: () => catchUpAfterOutlookRateLimit({ emailAccount, logger }),
            extra: { operation: "outlook-rate-limit-catch-up" },
          }),
        );
      }
    } catch (error) {
      const emailAccount = await getWebhookEmailAccount(
        { watchEmailsSubscriptionId: subscriptionId },
        logger,
      ).catch((error) => {
        logger.error("Error getting email account", { error });
        return null;
      });

      if (emailAccount?.email) {
        await handleWebhookError(error, {
          email: emailAccount.email,
          emailAccountId: emailAccount.id,
          url: "/api/outlook/webhook",
          logger,
        });
      } else {
        logger.error("Error processing notification (no email account found)", {
          error,
        });
      }
      if (retryOnFailure) throw error;
    }
  }
}

async function isOutlookRateLimited(
  emailAccount: NonNullable<Awaited<ReturnType<typeof getWebhookEmailAccount>>>,
  logger: Logger,
) {
  const activeRateLimit = await getEmailProviderRateLimitState({
    emailAccountId: emailAccount.id,
    logger,
  });
  if (!isMicrosoftProvider(activeRateLimit?.provider)) return false;

  await markOutlookRateLimitCatchUp({
    emailAccountId: emailAccount.id,
    since: new Date(),
    logger,
  });

  await cleanupWebhookAccountOnRateLimitSkip(emailAccount, logger).catch(
    (error) => {
      logger.warn("Failed to cleanup webhook account during rate-limit skip", {
        error: error instanceof Error ? error.message : error,
      });
    },
  );
  logger.warn("Skipping Outlook notification due to active rate limit", {
    emailAccountId: emailAccount.id,
    retryAt: activeRateLimit.retryAt.toISOString(),
    rateLimitSource: activeRateLimit.source,
  });
  return true;
}
