import {
  ExecutedActionStatus,
  ExecutedRuleStatus,
  ScheduledActionStatus,
} from "@/generated/prisma/enums";
import { isInboxRemovingAction } from "@/utils/ai/inbox-removing-action";
import prisma from "@/utils/prisma";

export async function assertInboxRemovalPrerequisites(executedRuleId: string) {
  const origin = await prisma.executedRule.findUnique({
    where: { id: executedRuleId },
  });
  if (!origin) throw new Error(`ExecutedRule ${executedRuleId} not found`);
  // runRules stamps every matched rule with the same batch time. Message IDs
  // alone would mix independent runs and accounts.
  const batch = await prisma.executedRule.findMany({
    where: {
      emailAccountId: origin.emailAccountId,
      messageId: origin.messageId,
      createdAt: origin.createdAt,
    },
    include: { actionItems: true, scheduledActions: true },
  });
  if (!batch.length) throw new Error("Inbox removal batch not found");
  for (const rule of batch) {
    if (
      rule.status === ExecutedRuleStatus.ERROR ||
      (rule.status === ExecutedRuleStatus.APPLYING &&
        rule.actionItems.length === 0 &&
        rule.scheduledActions.length === 0) ||
      rule.actionItems.some(
        (action) =>
          !isInboxRemovingAction(action.type) &&
          action.executionStatus !== ExecutedActionStatus.SUCCEEDED &&
          action.executionStatus !== ExecutedActionStatus.SKIPPED,
      ) ||
      rule.scheduledActions.some(
        (action) =>
          !isInboxRemovingAction(action.actionType) &&
          action.status !== ScheduledActionStatus.COMPLETED &&
          action.status !== ScheduledActionStatus.CANCELLED,
      )
    ) {
      throw new Error(
        "Inbox removal withheld: matched-batch prerequisites failed or remain unfinished; deliberate recovery is required",
      );
    }
  }
}
