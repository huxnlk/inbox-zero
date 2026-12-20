import { refreshSentWritingStyle } from "@/utils/ai/knowledge/sent-writing-style";
import { needsRenewal } from "./review-status";
import { createManagedOutlookSubscription } from "@/utils/outlook/subscription-manager";
import { createEmailProvider } from "@/utils/email/provider";
import prisma from "@/utils/prisma";
import { redis } from "@/utils/redis";
import {
  acquireOwnedLock,
  clearOwnedLock,
  setCheckpointIfOwned,
} from "@/utils/redis/owned-lock";
import { enqueueBullmqHttpJob } from "@/utils/queue/bullmq";
import { enqueueOutlookReconciliation } from "@/utils/outlook/reconciliation-queue";
import { runWithBoundedConcurrency } from "@/utils/async";
import type { Logger } from "@/utils/logger";

export type OutlookReconciliationCheckpoint = {
  folderId: string;
  after: string;
  cursor?: string;
  initialized: boolean;
  lastProgressAt?: string;
  lastCompletedAt?: string;
  pending: boolean;
};
export const outlookReconciliationKey = (
  accountId: string,
  folder: "INBOX" | "SENT",
) => `outlook-reconciliation:${accountId}:${folder}`;

// The existing provider's unfiltered metadata delta avoids the date-filtered
// delta cap and catches old messages returned to Inbox, not just new deliveries.
export async function reconcileOutlookAccount(
  emailAccountId: string,
  logger: Logger,
) {
  const account = await prisma.emailAccount.findUniqueOrThrow({
    where: { id: emailAccountId },
    select: {
      id: true,
      email: true,
      watchEmailsExpirationDate: true,
      watchEmailsSubscriptionId: true,
      account: { select: { provider: true, disconnectedAt: true } },
    },
  });
  if (
    account.account.provider !== "microsoft" ||
    account.account.disconnectedAt
  )
    throw new Error("Microsoft account unavailable");
  const lockKey = `outlook-reconciliation-lock:${emailAccountId}`;
  const lockToken = await acquireOwnedLock({
    key: lockKey,
    processingTtlSeconds: 300,
  });
  if (!lockToken)
    throw new Error("Outlook reconciliation already active; retry later");
  const checkpointStore = (
    key: string,
    value: OutlookReconciliationCheckpoint,
  ) => setCheckpointIfOwned({ key, lockKey, lockToken, value });
  const renewalKey = `outlook-maintenance:${emailAccountId}`;
  let more = false;
  try {
    const maintenance = await redis.get<{ lastRenewedAt: string }>(renewalKey);
    const checked = Date.parse(maintenance?.lastRenewedAt ?? "");
    const expiry = account.watchEmailsExpirationDate?.getTime();
    if (
      !account.watchEmailsSubscriptionId ||
      needsRenewal(expiry, Date.now()) ||
      !Number.isFinite(checked) ||
      checked > Date.now() + 60_000 ||
      Date.now() - checked >= 6 * 60 * 60_000
    ) {
      const renewed = await createManagedOutlookSubscription({
        emailAccountId,
        logger,
      });
      if (!renewed?.subscriptionId)
        throw new Error("Microsoft subscription renewal failed");
      await setCheckpointIfOwned({
        key: renewalKey,
        lockKey,
        lockToken,
        value: { lastRenewedAt: new Date().toISOString() },
      });
    }
    const provider = await createEmailProvider({
      emailAccountId,
      provider: "microsoft",
      logger,
    });
    const folders = await provider.getFolderCounts();
    for (const folder of ["INBOX", "SENT"] as const) {
      const folderId = folders.find((item) => item.systemType === folder)?.id;
      if (!folderId) throw new Error("Required Microsoft folder unavailable");
      const key = outlookReconciliationKey(emailAccountId, folder);
      let checkpoint = await redis.get<OutlookReconciliationCheckpoint>(key);
      if (!checkpoint || checkpoint.folderId !== folderId) {
        // Bootstrap only recent previously unprocessed arrivals. This boundary
        // stays fixed across retries and is not advanced from a cached message.
        checkpoint = {
          folderId,
          after:
            checkpoint?.after ??
            new Date(Date.now() - 15 * 60 * 1000).toISOString(),
          initialized: false,
          pending: true,
        };
        await checkpointStore(key, checkpoint);
      }
      const response = await provider.syncLocalMail(
        {
          phase: "folder-changes",
          folderId,
          cursor: checkpoint.cursor,
          limit: 100,
        },
        { emailAccountId },
      );
      if (response.status === "reset-required") {
        await checkpointStore(key, {
          ...checkpoint,
          cursor: undefined,
          initialized: false,
          pending: true,
        });
        more = true;
        continue;
      }
      if (response.status !== "ok" || response.phase !== "folder-changes")
        throw new Error("Microsoft delta reconciliation paused");
      const page = response.result;
      const filedMessages =
        folder === "INBOX" && !checkpoint.initialized && page.messages.length
          ? await prisma.executedRule.findMany({
              where: {
                emailAccountId,
                messageId: { in: page.messages.map((message) => message.id) },
                status: "APPLIED",
                actionItems: {
                  some: {
                    executionStatus: "SUCCEEDED",
                    type: { in: ["MOVE_FOLDER", "LABEL"] },
                  },
                },
              },
              select: { messageId: true },
            })
          : [];
      const previouslyFiled = new Set(
        filedMessages.map((execution) => execution.messageId),
      );
      const messages = page.messages.filter((message) => {
        if (message.isDraft) return false;
        const received = message.receivedDateTime
          ? Date.parse(message.receivedDateTime)
          : Number.NaN;
        return (
          (folder === "INBOX" &&
            (checkpoint.initialized || previouslyFiled.has(message.id))) ||
          received >= Date.parse(checkpoint.after)
        );
      });
      const results = await runWithBoundedConcurrency({
        items: messages,
        concurrency: 3,
        run: async (message) => {
          const received = message.receivedDateTime
            ? Date.parse(message.receivedDateTime)
            : Number.NaN;
          await enqueueBullmqHttpJob({
            queueName: "outlook-webhooks",
            path: "/api/outlook/reconcile/message",
            body: {
              emailAccountId,
              messageId: message.id,
              recovery: received >= Date.parse(checkpoint.after),
            },
            jobOptions: {
              attempts: 12,
              backoff: { type: "exponential", delay: 30_000 },
            },
          });
        },
      });
      for (const result of results)
        if (result.result.status === "rejected") throw result.result.reason;
      // Commit only after every reference is durable. Poison actions stay visible in
      // the message queue without blocking other messages or the other mailbox.
      const observedAt = new Date().toISOString();
      await checkpointStore(key, {
        ...checkpoint,
        cursor: page.cursor,
        initialized: checkpoint.initialized || !page.hasMore,
        pending: page.hasMore,
        lastProgressAt: observedAt,
        ...(!page.hasMore ? { lastCompletedAt: observedAt } : {}),
      });
      more ||= page.hasMore;
    }
    if (more) await enqueueOutlookReconciliation(emailAccountId);
    else await refreshSentWritingStyle(emailAccountId, logger);
    return { continuationQueued: more };
  } finally {
    await clearOwnedLock({ key: lockKey, lockToken });
  }
}
