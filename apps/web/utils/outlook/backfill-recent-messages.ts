import { processHistoryForUser } from "@/utils/webhook/outlook/process-history";
import { createEmailProvider } from "@/utils/email/provider";
import {
  isProviderRateLimitModeError,
  type ProviderRateLimitModeError,
} from "@/utils/email/rate-limit-mode-error";
import type { EmailProvider } from "@/utils/email/types";
import type { Logger } from "@/utils/logger";
import prisma from "@/utils/prisma";
import type { ParsedMessage } from "@/utils/types";
import { runWithBoundedConcurrency } from "@/utils/async";

const OUTLOOK_RECONCILE_PAGE_SIZE = 50;
const OUTLOOK_RECONCILE_MESSAGE_CONCURRENCY = 5;

export async function backfillRecentOutlookMessages({
  emailAccountId,
  emailAddress,
  subscriptionId,
  after,
  maxMessages,
  pageToken,
  logger,
}: {
  emailAccountId: string;
  emailAddress: string;
  subscriptionId?: string;
  after: Date;
  maxMessages: number;
  pageToken?: string;
  logger: Logger;
}) {
  const provider = await createEmailProvider({
    emailAccountId,
    provider: "microsoft",
    logger,
  });

  const {
    messages: candidateMessages,
    pageCount,
    nextPageToken,
  } = await listRecentMessages({
    provider,
    after,
    maxMessages,
    pageToken,
  });

  if (!candidateMessages.length) {
    logger.info("No recent Outlook messages found for reconciliation", {
      after,
      maxMessages,
      pageCount,
    });
    return { processedCount: 0, candidateCount: 0, rateLimited: false };
  }

  const existingMessages = await prisma.executedRule.findMany({
    where: {
      emailAccountId,
      messageId: { in: candidateMessages.map((message) => message.id) },
    },
    select: { messageId: true },
  });
  const existingMessageIds = new Set(
    existingMessages.map((message) => message.messageId),
  );

  const unseenMessages = candidateMessages
    .filter((message) => !existingMessageIds.has(message.id))
    .sort(
      (left, right) =>
        new Date(left.date).getTime() - new Date(right.date).getTime(),
    );
  const unseenThreads = unseenMessages;

  logger.info("Reconciling recent Outlook messages", {
    after,
    maxMessages,
    pageCount,
    candidateCount: candidateMessages.length,
    unseenCount: unseenMessages.length,
    unseenThreadCount: unseenThreads.length,
    subscriptionId,
  });

  // Once the provider rate limits the account, every remaining call fails fast,
  // so skip the rest instead of logging one error per thread.
  let rateLimitError: ProviderRateLimitModeError | undefined;
  const results = await runWithBoundedConcurrency({
    items: unseenThreads,
    concurrency: OUTLOOK_RECONCILE_MESSAGE_CONCURRENCY,
    run: async (message) => {
      if (rateLimitError) throw rateLimitError;

      try {
        await processHistoryForUser({
          emailAddress,
          subscriptionId,
          resourceData: {
            id: message.id,
            conversationId: message.threadId,
          },
          logger: logger.with({ messageId: message.id }),
        });
      } catch (error) {
        if (isProviderRateLimitModeError(error)) rateLimitError ??= error;
        throw error;
      }
    },
  });

  let processedCount = 0;
  let failedCount = 0;
  let rateLimitedCount = 0;
  for (const { item: message, result } of results) {
    if (result.status === "fulfilled") {
      processedCount++;
      continue;
    }

    if (isProviderRateLimitModeError(result.reason)) {
      rateLimitedCount++;
      continue;
    }

    failedCount++;
    logger.error("Failed to process message during backfill", {
      messageId: message.id,
      error: result.reason,
    });
  }

  if (rateLimitError) {
    logger.warn(
      "Stopped Outlook backfill because the account is rate limited",
      {
        rateLimitedCount,
        retryAt: rateLimitError.retryAt,
      },
    );
  }

  logger.info("Finished reconciling recent Outlook messages", {
    after,
    maxMessages,
    pageCount,
    candidateCount: candidateMessages.length,
    unseenCount: unseenMessages.length,
    unseenThreadCount: unseenThreads.length,
    processedCount,
    subscriptionId,
  });

  if (failedCount) throw new Error("Outlook catch-up has unfinished messages");

  return {
    ...(nextPageToken ? { nextPageToken } : {}),
    processedCount,
    candidateCount: candidateMessages.length,
    rateLimited: Boolean(rateLimitError),
  };
}

async function listRecentMessages({
  provider,
  after,
  maxMessages,
  pageToken: initialPageToken,
}: {
  provider: EmailProvider;
  after: Date;
  maxMessages: number;
  pageToken?: string;
}) {
  const messages: ParsedMessage[] = [];
  const seenMessageIds = new Set<string>();
  let pageToken = initialPageToken;
  let pageCount = 0;

  while (messages.length < maxMessages) {
    const response = await provider.getMessagesWithPagination({
      after,
      maxResults: Math.min(
        OUTLOOK_RECONCILE_PAGE_SIZE,
        maxMessages - messages.length,
      ),
      pageToken,
    });
    pageCount++;

    for (const message of response.messages) {
      if (seenMessageIds.has(message.id)) continue;
      seenMessageIds.add(message.id);
      messages.push(message);
    }

    if (response.nextPageToken && !response.messages.length)
      throw new Error("Outlook returned an empty continuation page");
    pageToken = response.nextPageToken;
    if (!pageToken) break;
  }

  return { messages, pageCount, nextPageToken: pageToken };
}
