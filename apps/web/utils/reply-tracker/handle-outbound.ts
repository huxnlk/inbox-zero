import type { EmailAccountWithAI } from "@/utils/llms/types";
import type { ParsedMessage } from "@/utils/types";
import type { EmailProvider } from "@/utils/email/types";
import type { Logger } from "@/utils/logger";
import { captureException } from "@/utils/error";
import { handleOutboundReply } from "./outbound";
import { cleanupThreadAIDrafts, trackSentDraftStatus } from "./draft-tracking";
import { clearFollowUpLabel } from "@/utils/follow-up/labels";
import { excludeRepliedSendersFromColdEmail } from "@/utils/cold-email/exclude-replied-sender";
import { learnFromReplyToFiledThread } from "@/utils/rule/learn-from-reply";
import { logReplyTrackerError } from "./error-logging";
import {
  acquireOutboundMessageLock,
  isOutboundMessageProcessed,
  clearOutboundMessageLock,
  markOutboundMessageProcessed,
} from "@/utils/redis/message-processing";

export async function handleOutboundMessage({
  emailAccount,
  message,
  provider,
  logger,
}: {
  emailAccount: EmailAccountWithAI;
  message: ParsedMessage;
  provider: EmailProvider;
  logger: Logger;
}) {
  logger = logger.with({
    email: emailAccount.email,
    messageId: message.id,
    threadId: message.threadId,
  });
  const identity = { emailAccountId: emailAccount.id, messageId: message.id };
  const lockToken = await acquireOutboundMessageLock(identity);
  if (!lockToken) {
    if (await isOutboundMessageProcessed(identity)) return;
    throw new Error("Outbound message processing is active; retry later");
  }

  try {
    await excludeRepliedSendersFromColdEmail({
      emailAccountId: emailAccount.id,
      message,
      provider,
      logger,
    });
    await learnFromReplyToFiledThread({
      emailAccountId: emailAccount.id,
      userEmail: emailAccount.email,
      message,
      provider,
      logger,
    });
    const results = await Promise.allSettled([
      trackSentDraftStatus({
        emailAccountId: emailAccount.id,
        message,
        provider,
        logger,
      }),
      handleOutboundReply({ emailAccount, message, provider, logger }),
    ]);
    const errors: unknown[] = [];
    for (const [index, result] of results.entries()) {
      if (result.status !== "rejected") continue;
      errors.push(result.reason);
      await logReplyTrackerError({
        logger,
        emailAccountId: emailAccount.id,
        scope: "handle-outbound",
        message: "Outbound tracking failed",
        operation:
          index === 0 ? "track-sent-draft-status" : "handle-outbound-reply",
        error: result.reason,
        capture: true,
      });
    }
    if (errors.length)
      throw new AggregateError(
        errors,
        "Outbound tracking failed; retry required",
      );
    // Learning and tracking must finish before deduplicating this sent message.
    if (!(await markOutboundMessageProcessed({ ...identity, lockToken }))) {
      throw new Error("Outbound completion lease expired; retry required");
    }
  } catch (error) {
    await clearOutboundMessageLock({ ...identity, lockToken }).catch(
      (clearError) => {
        logger.warn("Failed to clear outbound message lock", {
          error: clearError,
        });
      },
    );
    throw error;
  }

  // Cleanup is independent of the durable learning/tracking outcome.
  const cleanup = await Promise.allSettled([
    cleanupThreadAIDrafts({
      threadId: message.threadId,
      emailAccountId: emailAccount.id,
      provider,
      logger,
      excludeMessageId: message.id,
    }),
    clearFollowUpLabel({
      emailAccountId: emailAccount.id,
      threadId: message.threadId,
      provider,
      logger,
    }),
  ]);
  for (const result of cleanup) {
    if (result.status === "rejected") {
      logger.error("Outbound follow-up cleanup failed", {
        error: result.reason,
      });
      captureException(result.reason, { emailAccountId: emailAccount.id });
    }
  }
}
