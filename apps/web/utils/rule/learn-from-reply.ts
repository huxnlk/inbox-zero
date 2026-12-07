import {
  ActionType,
  ExecutedActionStatus,
  ExecutedRuleStatus,
} from "@/generated/prisma/enums";
import { isRuleGeneratedMessage } from "@/utils/ai/rule-generated-message";
import { internalDateToDate } from "@/utils/date";
import { extractEmailAddress } from "@/utils/email";
import type { EmailProvider } from "@/utils/email/types";
import type { Logger } from "@/utils/logger";
import prisma from "@/utils/prisma";
import { recordLabelRemovalLearning } from "@/utils/rule/record-label-removal-learning";
import type { ParsedMessage } from "@/utils/types";

// A reply long after the filing says nothing about whether the filing was right
// when it happened.
export const REPLY_CORRECTION_WINDOW_DAYS = 7;
const FORWARD_SUBJECT = /^\s*(fw|fwd)\s*:/i;

/**
 * Replying in a thread whose latest incoming message a rule filed away says the
 * filing was wrong: the message needed the user. It teaches the same lesson as
 * the user putting the message back in the Inbox, so it goes through the same
 * learning, which needs two such corrections for a sender before that sender
 * is excluded from the rule.
 */
export async function learnFromReplyToFiledThread({
  emailAccountId,
  userEmail,
  message,
  provider,
  logger,
}: {
  emailAccountId: string;
  userEmail: string;
  message: Pick<ParsedMessage, "id" | "threadId" | "internalDate" | "headers">;
  provider: Pick<EmailProvider, "getMessage">;
  logger: Logger;
}) {
  if (!message.threadId) return;

  // Forwarding a filed message (an FYI item on to Mae) is handling it, not
  // saying it should have stayed in the Inbox.
  if (FORWARD_SUBJECT.test(message.headers?.subject || "")) return;

  // Mail a rule sent on the user's behalf (a forward) is not the user acting.
  if (
    await isRuleGeneratedMessage({
      emailAccountId,
      threadId: message.threadId,
      messageId: message.id,
    })
  ) {
    return;
  }

  const sentAt = internalDateToDate(message.internalDate, {
    fallbackToNow: true,
  });

  // The latest filing in the thread before this reply: the message replied to.
  const filed = await prisma.executedRule.findFirst({
    where: {
      emailAccountId,
      threadId: message.threadId,
      messageId: { not: message.id },
      status: ExecutedRuleStatus.APPLIED,
      createdAt: {
        lte: sentAt,
        gte: new Date(
          sentAt.getTime() - REPLY_CORRECTION_WINDOW_DAYS * 24 * 60 * 60 * 1000,
        ),
      },
      ruleId: { not: null },
      actionItems: {
        some: {
          type: ActionType.MOVE_FOLDER,
          executionStatus: ExecutedActionStatus.SUCCEEDED,
        },
      },
    },
    orderBy: { createdAt: "desc" },
    select: {
      messageId: true,
      threadId: true,
      rule: { select: { id: true, systemType: true } },
    },
  });

  if (!filed?.rule) return;

  const filedMessage = await provider.getMessage(filed.messageId);
  const sender = extractEmailAddress(filedMessage.headers.from || "");
  if (!sender || sender.toLowerCase() === userEmail.toLowerCase()) return;

  logger.info("Reply to a filed thread, recording it as a correction", {
    ruleId: filed.rule.id,
  });

  await recordLabelRemovalLearning({
    sender,
    ruleId: filed.rule.id,
    systemType: filed.rule.systemType,
    messageId: filed.messageId,
    threadId: filed.threadId,
    emailAccountId,
    filingCorrected: true,
    logger,
  });
}
