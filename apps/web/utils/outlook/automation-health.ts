import {
  sentWritingStyleKey,
  type SentWritingStyleState,
} from "@/utils/ai/knowledge/sent-writing-style";
import prisma from "@/utils/prisma";
import { redis } from "@/utils/redis";
import { getQueueBackend } from "@/utils/queue/backend";
import { getOutlookQueueHealth } from "@/utils/queue/bullmq";
import {
  outlookReconciliationKey,
  type OutlookReconciliationCheckpoint,
} from "@/utils/outlook/reconcile";

// Operational metadata only: no subjects, bodies, tokens, or provider cursors.
export async function getOutlookAutomationHealth() {
  const issues: { code: string; accountId?: string; queue?: string }[] = [];
  if (getQueueBackend() !== "bullmq")
    issues.push({ code: "durable_queue_disabled" });
  const queues = await getOutlookQueueHealth();
  for (const queue of queues) {
    if (!queue.workers)
      issues.push({ code: "worker_unavailable", queue: queue.name });
    if (queue.counts.failed)
      issues.push({ code: "failed_jobs_need_review", queue: queue.name });
    if (
      queue.pendingAgeCoverageComplete === false ||
      queue.oldestPendingAgeMs > 15 * 60_000
    )
      issues.push({ code: "queue_backlog", queue: queue.name });
  }
  const accounts = await prisma.emailAccount.findMany({
    where: {
      account: { provider: "microsoft" },
      rules: { some: { enabled: true } },
    },
    select: {
      id: true,
      email: true,
      writingStyle: true,
      watchEmailsSubscriptionId: true,
      watchEmailsExpirationDate: true,
      account: { select: { disconnectedAt: true } },
    },
  });
  const accountHealth = await Promise.all(
    accounts.map(async (account) => {
      const accountIssue = (code: string) =>
        issues.push({ code, accountId: account.id });
      if (account.account?.disconnectedAt) accountIssue("account_disconnected");
      if (
        !account.watchEmailsSubscriptionId ||
        !account.watchEmailsExpirationDate ||
        !Number.isFinite(account.watchEmailsExpirationDate.getTime()) ||
        account.watchEmailsExpirationDate.getTime() - Date.now() < 60 * 60_000
      )
        accountIssue("subscription_missing_or_expiring");
      const checkpoints = await Promise.all(
        (["INBOX", "SENT"] as const).map(async (folder) => {
          const value = await redis.get<OutlookReconciliationCheckpoint>(
            outlookReconciliationKey(account.id, folder),
          );
          if (
            !value?.lastProgressAt ||
            !Number.isFinite(Date.parse(value.lastProgressAt)) ||
            Date.parse(value.lastProgressAt) > Date.now() + 60_000 ||
            Date.now() - Date.parse(value.lastProgressAt) > 15 * 60_000
          )
            accountIssue(`reconciliation_stale_${folder.toLowerCase()}`);
          return {
            folder,
            initialized: value?.initialized ?? false,
            pending: value?.pending ?? true,
            recoveryStartsAt: value?.after,
            lastProgressAt: value?.lastProgressAt,
            lastEnqueuedThroughAt: value?.lastCompletedAt,
          };
        }),
      );
      const cutoff = new Date(Date.now() - 24 * 60 * 60_000);
      // Historical failures are audit evidence. Do not cause endless service
      // restarts for a delivery already handled outside the mail system.
      const historicalErrors = await prisma.executedRule.count({
        where: {
          emailAccountId: account.id,
          status: "ERROR",
          createdAt: { lt: cutoff },
        },
      });
      const failedActions = await prisma.executedRule.count({
        where: {
          emailAccountId: account.id,
          OR: [
            {
              status: "ERROR",
              createdAt: { gte: cutoff },
            },
            {
              status: "APPLYING",
              updatedAt: { lt: new Date(Date.now() - 15 * 60_000) },
            },
          ],
        },
      });
      if (failedActions) accountIssue("failed_or_stuck_actions");
      const style = await redis.get<SentWritingStyleState>(
        sentWritingStyleKey(account.id),
      );
      if (
        account.writingStyle &&
        (!style?.checkedAt ||
          !Number.isFinite(Date.parse(style.checkedAt)) ||
          Date.parse(style.checkedAt) > Date.now() + 60_000 ||
          Date.now() - Date.parse(style.checkedAt) > 48 * 60 * 60_000)
      )
        accountIssue("writing_style_learning_stale");
      return {
        id: account.id,
        email: account.email,
        subscriptionExpiry: account.watchEmailsExpirationDate,
        checkpoints,
        failedActions,
        historicalErrors,
        writingStyleLearning: {
          status: style?.status ?? "not_checked",
          checkedAt: style?.checkedAt,
          learnedAt: style?.learnedAt,
          sampleCount: style?.sampleCount ?? 0,
        },
      };
    }),
  );
  if (!accounts.length)
    issues.push({ code: "no_automated_microsoft_accounts" });
  return {
    status: issues.length ? "attention" : "healthy",
    observedAt: new Date().toISOString(),
    issues,
    queues,
    accounts: accountHealth,
  };
}
