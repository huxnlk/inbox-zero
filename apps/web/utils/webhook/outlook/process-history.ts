import { extractErrorInfo } from "@/utils/outlook/retry";
import {
  ActionType,
  ExecutedActionStatus,
  ExecutedRuleStatus,
} from "@/generated/prisma/enums";
import { retryFailedRuleActions } from "@/utils/ai/choose-rule/retry-failed-actions";
import { NextResponse } from "next/server";
import * as Sentry from "@sentry/nextjs";
import {
  captureException,
  checkCommonErrors,
  isHandledUserKeyError,
  isInvalidGrantError,
} from "@/utils/error";
import { createEmailProvider } from "@/utils/email/provider";
import type { OutlookResourceData } from "@/utils/webhook/outlook/types";
import { processHistoryItem } from "@/utils/webhook/process-history-item";
import { withMessageProcessingLock } from "@/utils/redis/message-processing";
import {
  validateWebhookAccount,
  getWebhookEmailAccount,
} from "@/utils/webhook/validate-webhook-account";
import type { Logger } from "@/utils/logger";
import { logErrorWithDedupe } from "@/utils/log-error-with-dedupe";
import { learnFromOutlookLabelRemoval } from "@/utils/webhook/outlook/learn-label-removal";
import prisma from "@/utils/prisma";
import { withRateLimitRecording } from "@/utils/email/rate-limit";
import { isEmailProviderRateLimitError } from "@/utils/email/is-provider-rate-limit-error";
import { markOutlookRateLimitCatchUp } from "@/utils/redis/outlook-rate-limit-catch-up";
export async function processHistoryForUser({
  preloadedEmailAccount,
  subscriptionId,
  emailAddress,
  resourceData,
  isNewMessage = false,
  retryOnFailure = false,
  recovery = false,
  logger,
}: {
  preloadedEmailAccount?: Awaited<
    ReturnType<typeof getWebhookEmailAccount>
  > | null;
  subscriptionId?: string;
  emailAddress?: string;
  resourceData: OutlookResourceData;
  isNewMessage?: boolean;
  retryOnFailure?: boolean;
  recovery?: boolean;
  logger: Logger;
}) {
  let emailAccount = preloadedEmailAccount ?? null;

  if (preloadedEmailAccount === undefined && subscriptionId) {
    emailAccount = await getWebhookEmailAccount(
      {
        watchEmailsSubscriptionId: subscriptionId,
      },
      logger,
    );
  }

  if (!emailAccount && emailAddress) {
    emailAccount = await getWebhookEmailAccount(
      {
        email: emailAddress.toLowerCase(),
      },
      logger,
    );
  }

  logger = logger.with({
    emailAddress,
    email: emailAccount?.email,
    emailAccountId: emailAccount?.id,
    subscriptionId,
  });

  const validation = await validateWebhookAccount(emailAccount, logger);

  if (!validation.success) {
    if (retryOnFailure)
      throw new Error("Outlook account is unavailable for automation");
    // Validation function already logs the specific reason for failure
    return validation.response;
  }

  const {
    emailAccount: validatedEmailAccount,
    hasAutomationRules,
    hasAiAccess: userHasAiAccess,
  } = validation.data;

  Sentry.setTag("emailAccountId", validatedEmailAccount.id);
  Sentry.setUser({
    id: validatedEmailAccount.userId,
    email: validatedEmailAccount.email,
  });

  const accountProvider =
    validatedEmailAccount.account?.provider || "microsoft";

  const provider = await createEmailProvider({
    emailAccountId: validatedEmailAccount.id,
    provider: accountProvider,
    logger,
  });

  try {
    return await withRateLimitRecording(
      {
        emailAccountId: validatedEmailAccount.id,
        provider: accountProvider,
        logger,
        source: "outlook/webhook",
        onRateLimitRecorded: async (state, error) => {
          if (
            state ||
            isEmailProviderRateLimitError({ error, provider: "microsoft" })
          ) {
            await markOutlookRateLimitCatchUp({
              emailAccountId: validatedEmailAccount.id,
              since: new Date(),
              logger,
            });
          }
        },
      },
      async () => {
        // Outlook: Fetch message first to check folder before acquiring lock
        // This allows draft→sent transitions to be processed (draft webhook doesn't hold lock)
        const message = await provider
          .getMessage(resourceData.id)
          .catch((error) => {
            // A delayed event may refer to mail since deleted. Only a Graph
            // message lookup's explicit 404 is terminal; auth/throttles still retry.
            if (extractErrorInfo(error).status === 404) return null;
            throw error;
          });
        if (!message) return NextResponse.json({ gone: true });

        // Skip messages not in inbox or sent items folders (e.g., drafts, trash)
        const isInInbox = message.labelIds?.includes("INBOX") || false;
        const isInSentItems = message.labelIds?.includes("SENT") || false;

        if (!isInInbox && !isInSentItems) {
          logger.info("Skipping message not in inbox or sent items", {
            labelIds: message.labelIds,
            from: message.headers.from,
            to: message.headers.to,
            subject: message.subject,
          });
          return NextResponse.json({ ok: true });
        }

        const executions = message.threadId
          ? await prisma.executedRule.findMany({
              where: {
                emailAccountId: validatedEmailAccount.id,
                threadId: message.threadId,
                messageId: message.id,
              },
              include: { actionItems: true },
            })
          : [];
        if (
          retryOnFailure &&
          executions.some(
            (execution) =>
              execution.status !== ExecutedRuleStatus.ERROR &&
              execution.status !== ExecutedRuleStatus.APPLIED &&
              execution.status !== ExecutedRuleStatus.SKIPPED,
          )
        ) {
          throw new Error("Outlook execution is incomplete");
        }
        const failed = executions.filter(
          (execution) => execution.status === ExecutedRuleStatus.ERROR,
        );
        if (retryOnFailure && failed.length) {
          for (const execution of failed) {
            const status = await retryFailedRuleActions({
              client: provider,
              executedRuleId: execution.id,
              message,
              emailAccount: validatedEmailAccount,
              logger,
            });
            if (
              status !== ExecutedRuleStatus.APPLIED &&
              status !== ExecutedRuleStatus.SKIPPED
            ) {
              throw new Error(
                "Existing Outlook execution needs reconciliation",
              );
            }
          }
          // Do not interpret a pre-retry Inbox snapshot as a new filing correction.
          return NextResponse.json({ retried: true });
        }
        const successfullyFiled = executions.some(
          (execution) =>
            execution.status === ExecutedRuleStatus.APPLIED &&
            execution.actionItems.some(
              (action) =>
                action.executionStatus === ExecutedActionStatus.SUCCEEDED &&
                (action.type === ActionType.MOVE_FOLDER ||
                  action.type === ActionType.LABEL),
            ),
        );
        // Filing corrections are separate from deduplicating an automated action.
        if (successfullyFiled && isInInbox) {
          // Another handler may have filed after our first message lookup.
          const current = await provider.getMessage(message.id);
          if (!current.labelIds?.includes("INBOX"))
            return NextResponse.json({ ok: true });
          await learnFromOutlookLabelRemoval({
            message: current,
            emailAccountId: validatedEmailAccount.id,
            logger,
          });
          return NextResponse.json({ correctionProcessed: true });
        }

        const result = await withMessageProcessingLock(
          {
            userEmail: validatedEmailAccount.email,
            messageId: message.id,
          },
          async () => {
            // Pass pre-fetched message to avoid refetching
            await processHistoryItem(
              { messageId: message.id, message },
              {
                provider,
                isNewMessage,
                retryOnFailure,
                recovery,
                emailAccount: {
                  ...validatedEmailAccount,
                  account: { provider: accountProvider },
                },
                hasAutomationRules,
                hasAiAccess: userHasAiAccess,
                rules: validatedEmailAccount.rules,
                logger,
              },
            );
          },
        );
        if (result.skipped && !result.completed && retryOnFailure)
          throw new Error("Outlook message is being processed; retry later");
        if (result.skipped)
          logger.info("Skipping. Message already being processed.");

        return NextResponse.json({ ok: true });
      },
    );
  } catch (error) {
    if (retryOnFailure) throw error;
    if (isInvalidGrantError(error)) {
      logger.warn("Invalid grant");
      return NextResponse.json({ ok: true });
    }

    const apiError = checkCommonErrors(error, "/api/outlook/webhook", logger);
    if (apiError) {
      return NextResponse.json({ ok: true });
    }

    // The user was already told to fix their own AI key, model or billing.
    if (isHandledUserKeyError(error)) {
      logger.warn("Error processing webhook with user AI key", { error });
      return NextResponse.json({ ok: true });
    }

    captureException(error, {
      emailAccountId: validatedEmailAccount.id,
      userEmail: validatedEmailAccount.email,
      extra: { emailAddress, subscriptionId, resourceData },
    });
    await logErrorWithDedupe({
      logger,
      message: "Error processing webhook",
      error,
      context: {
        resourceData,
      },
      dedupeKeyParts: {
        scope: "outlook/webhook",
        emailAccountId: validatedEmailAccount.id,
        operation: "process-history-for-user",
      },
    });
    // returning 200 here, as otherwise Microsoft will keep retrying
    return NextResponse.json({ error: true });
  }
}
