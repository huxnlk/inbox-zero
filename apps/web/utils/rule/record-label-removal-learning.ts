import { subMinutes } from "date-fns/subMinutes";
import { addMinutes } from "date-fns/addMinutes";
import type { Prisma } from "@/generated/prisma/client";
import {
  ClassificationFeedbackEventType,
  GroupItemSource,
  GroupItemType,
  type SystemType,
} from "@/generated/prisma/enums";
import type { Logger } from "@/utils/logger";
import prisma from "@/utils/prisma";
import { saveClassificationFeedback } from "@/utils/rule/classification-feedback";
import {
  isEligibleForClassificationFeedback,
  shouldLearnFromLabelRemoval,
} from "@/utils/rule/consts";
import {
  removeAiLearnedPattern,
  saveLearnedPattern,
} from "@/utils/rule/learned-patterns";

// A user stripping a label from many emails at once is "stop labeling this",
// not a per-sender correction. Learning an exclusion from each one leaves
// later emails from those senders matching nothing.
export const BULK_LABEL_REMOVAL_THRESHOLD = 10;
export const BULK_LABEL_REMOVAL_WINDOW_MINUTES = 15;

export async function recordLabelRemovalLearning({
  sender,
  ruleId,
  systemType,
  messageId,
  threadId,
  emailAccountId,
  isBulkRemoval,
  filingCorrected,
  reviewOnly,
  logger,
}: {
  sender: string | null;
  ruleId: string | null | undefined;
  systemType: SystemType | null | undefined;
  messageId: string;
  threadId: string;
  emailAccountId: string;
  isBulkRemoval?: boolean;
  // The user undid this rule's filing: put the message back in the Inbox root,
  // or replied to it. Unlike stripping a label, this says the rule should not
  // have taken the message at all, so a custom rule may learn from it too.
  filingCorrected?: boolean;
  reviewOnly?: boolean;
  logger: Logger;
}) {
  if (!sender) {
    logger.info("No sender found, skipping learning");
    return;
  }

  if (!ruleId || !isEligibleForClassificationFeedback(systemType)) {
    logger.info("Label removal does not match a learnable rule", {
      systemType,
    });
    return;
  }

  if (!systemType && !reviewOnly) {
    // Removing a custom rule's label contradicts an inferred sender pattern,
    // but is not strong enough to create a sender exclusion.
    const removedCount = await removeAiLearnedPattern({
      emailAccountId,
      from: sender,
      ruleId,
    });
    logger.info("Processed custom rule label removal", { removedCount });
  }

  // Every removal is recorded as feedback so the AI sees it as a hint for the
  // sender's next email. Only a repeat removal becomes a deterministic exclusion.
  const feedback = await saveClassificationFeedback({
    emailAccountId,
    sender,
    ruleId,
    threadId,
    messageId,
    eventType: ClassificationFeedbackEventType.LABEL_REMOVED,
    logger,
  });

  // A custom rule's removed label is a hint only. A custom rule's filing that
  // the user undid is a correction, and a repeated one excludes the
  // sender from that rule, the same as for a learnable system rule.
  // Shared mailbox activity has no reliable actor. Preserve evidence for
  // review without adding or removing deterministic sender patterns.
  if (reviewOnly) return;
  const learnsExclusion = systemType
    ? shouldLearnFromLabelRemoval(systemType)
    : !!filingCorrected;
  if (!learnsExclusion) return;

  const windowStart = subMinutes(
    feedback.createdAt,
    BULK_LABEL_REMOVAL_WINDOW_MINUTES,
  );
  const windowEnd = addMinutes(
    feedback.createdAt,
    BULK_LABEL_REMOVAL_WINDOW_MINUTES,
  );

  // Gmail history pages and Outlook change notifications can both split one
  // sweep across many webhook calls, so also look at what was recorded recently.
  const recentRemovalsWhere = {
    emailAccountId,
    ruleId,
    eventType: ClassificationFeedbackEventType.LABEL_REMOVED,
    createdAt: { gte: windowStart, lte: windowEnd },
  } satisfies Prisma.ClassificationFeedbackWhereInput;
  const recentRemovals = await prisma.classificationFeedback.count({
    where: recentRemovalsWhere,
  });

  if (isBulkRemoval || recentRemovals >= BULK_LABEL_REMOVAL_THRESHOLD) {
    await retractSweepExclusions({
      emailAccountId,
      ruleId,
      feedback,
      windowStart,
    });
    logger.info("Skipping exclusion: recent removals look like a sweep", {
      systemType,
      recentRemovals,
    });
    return;
  }

  const earlierRemoval = await prisma.classificationFeedback.findFirst({
    where: {
      emailAccountId,
      ruleId,
      sender: sender.toLowerCase(),
      eventType: ClassificationFeedbackEventType.LABEL_REMOVED,
      messageId: { not: messageId },
      // A corrected filing must recur in another conversation: two replies in
      // one thread are one correction.
      ...(filingCorrected && { threadId: { not: threadId } }),
      createdAt: { lt: windowStart },
    },
    select: { id: true },
  });

  if (!earlierRemoval) {
    logger.info("First label removal for sender, recorded as feedback only", {
      systemType,
    });
    return;
  }

  logger.info("Learning sender exclusion from repeated label removal", {
    systemType,
  });
  logger.trace("Label removal sender", { from: sender });

  await saveLearnedPattern({
    emailAccountId,
    from: sender,
    ruleId,
    exclude: true,
    logger,
    messageId,
    threadId,
    reason: systemType ? "Label removed" : "Filing corrected",
    source: GroupItemSource.LABEL_REMOVED,
  });

  // Another handler can identify the sweep while this save is in flight.
  if (
    (await prisma.classificationFeedback.count({
      where: recentRemovalsWhere,
    })) >= BULK_LABEL_REMOVAL_THRESHOLD
  ) {
    await retractSweepExclusions({
      emailAccountId,
      ruleId,
      feedback,
      windowStart,
    });
  }
}

export function getBulkRemovedLabelIds(
  labelsRemoved: {
    message?: { id?: string | null } | null;
    labelIds?: string[] | null;
  }[],
) {
  const messageIdsByLabel = new Map<string, Set<string>>();

  for (const removal of labelsRemoved) {
    const messageId = removal.message?.id;
    if (!messageId) continue;

    for (const labelId of removal.labelIds || []) {
      const messageIds = messageIdsByLabel.get(labelId) ?? new Set<string>();
      messageIds.add(messageId);
      messageIdsByLabel.set(labelId, messageIds);
    }
  }

  return new Set(
    [...messageIdsByLabel]
      .filter(
        ([, messageIds]) => messageIds.size >= BULK_LABEL_REMOVAL_THRESHOLD,
      )
      .map(([labelId]) => labelId),
  );
}

async function retractSweepExclusions({
  emailAccountId,
  ruleId,
  feedback,
  windowStart,
}: {
  emailAccountId: string;
  ruleId: string;
  feedback: { createdAt: Date };
  windowStart: Date;
}) {
  // Bound retries to this sweep, and never retract user-authored or old patterns.
  const createdAt = {
    gte: windowStart,
    lte: addMinutes(feedback.createdAt, BULK_LABEL_REMOVAL_WINDOW_MINUTES),
  };
  const removals = await prisma.classificationFeedback.findMany({
    where: {
      emailAccountId,
      ruleId,
      eventType: ClassificationFeedbackEventType.LABEL_REMOVED,
      createdAt,
    },
    select: { messageId: true },
  });
  if (!removals.length) return;

  await prisma.groupItem.deleteMany({
    where: {
      group: { emailAccountId, rule: { is: { id: ruleId } } },
      source: GroupItemSource.LABEL_REMOVED,
      type: GroupItemType.FROM,
      exclude: true,
      messageId: { in: removals.map(({ messageId }) => messageId) },
      // The causative feedback is bounded above; an in-flight save may finish later.
      createdAt: { gte: windowStart },
    },
  });
}
