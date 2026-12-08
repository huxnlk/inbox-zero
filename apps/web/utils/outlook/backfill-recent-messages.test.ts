import { beforeEach, describe, expect, it, vi } from "vitest";
import { createTestLogger } from "@/__tests__/helpers";
import { backfillRecentOutlookMessages } from "@/utils/outlook/backfill-recent-messages";
import prisma from "@/utils/prisma";
import { createEmailProvider } from "@/utils/email/provider";
import { ProviderRateLimitModeError } from "@/utils/email/rate-limit-mode-error";
import { processHistoryForUser } from "@/utils/webhook/outlook/process-history";

vi.mock("@/utils/prisma", () => ({
  default: {
    executedRule: { findMany: vi.fn() },
    emailMessage: {
      findMany: vi.fn(),
    },
  },
}));
vi.mock("@/utils/email/provider", () => ({
  createEmailProvider: vi.fn(),
}));
vi.mock("@/utils/webhook/outlook/process-history", () => ({
  processHistoryForUser: vi.fn(),
}));

describe("backfillRecentOutlookMessages", () => {
  const logger = createTestLogger();

  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(prisma.executedRule.findMany).mockImplementation(
      prisma.emailMessage.findMany as never,
    );
  });

  it("processes unseen recent messages oldest first", async () => {
    vi.mocked(createEmailProvider).mockResolvedValue({
      getMessagesWithPagination: vi
        .fn()
        .mockResolvedValueOnce({
          messages: [
            {
              id: "newest-message",
              threadId: "thread-newest",
              date: "2026-04-16T09:00:00.000Z",
            },
            {
              id: "existing-message",
              threadId: "thread-existing",
              date: "2026-04-16T08:00:00.000Z",
            },
          ],
          nextPageToken: "next-page",
        })
        .mockResolvedValueOnce({
          messages: [
            {
              id: "oldest-message",
              threadId: "thread-oldest",
              date: "2026-04-16T07:00:00.000Z",
            },
          ],
        }),
    } as any);
    vi.mocked(prisma.emailMessage.findMany).mockResolvedValue([
      { messageId: "existing-message" },
    ] as any);

    const result = await backfillRecentOutlookMessages({
      emailAccountId: "email-account-id",
      emailAddress: "user@example.com",
      subscriptionId: "subscription-id",
      after: new Date("2026-04-15T00:00:00.000Z"),
      maxMessages: 5,
      logger,
    });

    expect(result).toEqual({
      processedCount: 2,
      candidateCount: 3,
      rateLimited: false,
    });
    expect(processHistoryForUser).toHaveBeenNthCalledWith(
      1,
      expect.objectContaining({
        emailAddress: "user@example.com",
        subscriptionId: "subscription-id",
        resourceData: {
          id: "oldest-message",
          conversationId: "thread-oldest",
        },
      }),
    );
    expect(processHistoryForUser).toHaveBeenNthCalledWith(
      2,
      expect.objectContaining({
        emailAddress: "user@example.com",
        subscriptionId: "subscription-id",
        resourceData: {
          id: "newest-message",
          conversationId: "thread-newest",
        },
      }),
    );
  });

  it("returns without processing when there are no recent messages", async () => {
    vi.mocked(createEmailProvider).mockResolvedValue({
      getMessagesWithPagination: vi.fn().mockResolvedValue({
        messages: [],
      }),
    } as any);

    const result = await backfillRecentOutlookMessages({
      emailAccountId: "email-account-id",
      emailAddress: "user@example.com",
      after: new Date("2026-04-15T00:00:00.000Z"),
      maxMessages: 5,
      logger,
    });

    expect(result).toEqual({
      processedCount: 0,
      candidateCount: 0,
      rateLimited: false,
    });
    expect(prisma.emailMessage.findMany).not.toHaveBeenCalled();
    expect(processHistoryForUser).not.toHaveBeenCalled();
  });

  it("processes every unseen message in a shared thread", async () => {
    vi.mocked(createEmailProvider).mockResolvedValue({
      getMessagesWithPagination: vi.fn().mockResolvedValue({
        messages: [
          {
            id: "newer-thread-message",
            threadId: "thread-shared",
            date: "2026-04-16T09:00:00.000Z",
          },
          {
            id: "oldest-thread-message",
            threadId: "thread-shared",
            date: "2026-04-16T07:00:00.000Z",
          },
          {
            id: "other-thread-message",
            threadId: "thread-other",
            date: "2026-04-16T08:00:00.000Z",
          },
        ],
      }),
    } as any);
    vi.mocked(prisma.emailMessage.findMany).mockResolvedValue([]);

    const result = await backfillRecentOutlookMessages({
      emailAccountId: "email-account-id",
      emailAddress: "user@example.com",
      after: new Date("2026-04-15T00:00:00.000Z"),
      maxMessages: 5,
      logger,
    });

    expect(result).toEqual({
      processedCount: 3,
      candidateCount: 3,
      rateLimited: false,
    });
    expect(processHistoryForUser).toHaveBeenCalledTimes(3);
    expect(processHistoryForUser).toHaveBeenNthCalledWith(
      1,
      expect.objectContaining({
        resourceData: {
          id: "oldest-thread-message",
          conversationId: "thread-shared",
        },
      }),
    );
    expect(processHistoryForUser).toHaveBeenNthCalledWith(
      2,
      expect.objectContaining({
        resourceData: {
          id: "other-thread-message",
          conversationId: "thread-other",
        },
      }),
    );
  });

  it("processes unseen messages with bounded concurrency", async () => {
    vi.mocked(createEmailProvider).mockResolvedValue({
      getMessagesWithPagination: vi.fn().mockResolvedValue({
        messages: Array.from({ length: 6 }, (_, index) => ({
          id: `message-${index + 1}`,
          threadId: `thread-${index + 1}`,
          date: `2026-04-16T0${index}:00:00.000Z`,
        })),
      }),
    } as any);
    vi.mocked(prisma.emailMessage.findMany).mockResolvedValue([]);

    let active = 0;
    let maxActive = 0;
    vi.mocked(processHistoryForUser).mockImplementation(async () => {
      active++;
      maxActive = Math.max(maxActive, active);
      await new Promise((resolve) => setTimeout(resolve, 0));
      active--;
    });

    const result = await backfillRecentOutlookMessages({
      emailAccountId: "email-account-id",
      emailAddress: "user@example.com",
      after: new Date("2026-04-15T00:00:00.000Z"),
      maxMessages: 6,
      logger,
    });

    expect(result).toEqual({
      processedCount: 6,
      candidateCount: 6,
      rateLimited: false,
    });
    expect(processHistoryForUser).toHaveBeenCalledTimes(6);
    expect(maxActive).toBe(5);
  });

  it("stops processing and logs once when the provider rate limits the account", async () => {
    vi.mocked(createEmailProvider).mockResolvedValue({
      getMessagesWithPagination: vi.fn().mockResolvedValue({
        messages: Array.from({ length: 12 }, (_, index) => ({
          id: `message-${index + 1}`,
          threadId: `thread-${index + 1}`,
          date: new Date(Date.UTC(2026, 3, 16, index)).toISOString(),
        })),
      }),
    } as any);
    vi.mocked(prisma.emailMessage.findMany).mockResolvedValue([]);
    vi.mocked(processHistoryForUser).mockImplementation(async (options) => {
      if (options.resourceData?.id === "message-2") {
        throw new ProviderRateLimitModeError({
          provider: "microsoft",
          retryAt: new Date("2026-04-16T12:00:00.000Z"),
        });
      }
    });
    const errorSpy = vi.spyOn(logger, "error");
    const warnSpy = vi.spyOn(logger, "warn");

    const result = await backfillRecentOutlookMessages({
      emailAccountId: "email-account-id",
      emailAddress: "user@example.com",
      after: new Date("2026-04-15T00:00:00.000Z"),
      maxMessages: 12,
      logger,
    });

    expect(result).toEqual({
      processedCount: 4,
      candidateCount: 12,
      rateLimited: true,
    });
    expect(processHistoryForUser).toHaveBeenCalledTimes(5);
    expect(errorSpy).not.toHaveBeenCalled();
    expect(warnSpy).toHaveBeenCalledTimes(1);
    expect(warnSpy).toHaveBeenCalledWith(
      "Stopped Outlook backfill because the account is rate limited",
      expect.objectContaining({
        rateLimitedCount: 8,
        retryAt: "2026-04-16T12:00:00.000Z",
      }),
    );
  });
});

describe("complete Outlook catch-up", () => {
  const logger = createTestLogger();
  beforeEach(() => {
    vi.resetAllMocks();
    vi.mocked(prisma.executedRule.findMany).mockResolvedValue([]);
    vi.mocked(prisma.emailMessage.findMany).mockResolvedValue([]);
  });
  it("carries continuation beyond one hundred messages and processes later messages in the same thread", async () => {
    const messages = Array.from({ length: 101 }, (_, i) => ({
      id: `msg-${i}`,
      threadId: "shared-thread",
      date: new Date(1_700_000_000_000 + i * 1000).toISOString(),
    }));
    const list = vi
      .fn()
      .mockResolvedValueOnce({
        messages: messages.slice(0, 50),
        nextPageToken: "page-2",
      })
      .mockResolvedValueOnce({
        messages: messages.slice(50, 100),
        nextPageToken: "page-3",
      })
      .mockResolvedValueOnce({ messages: messages.slice(100) });
    vi.mocked(createEmailProvider).mockResolvedValue({
      getMessagesWithPagination: list,
    } as never);
    const input = {
      emailAccountId: "account",
      emailAddress: "user@example.com",
      after: new Date(1_600_000_000_000),
      maxMessages: 100,
      logger,
    };
    const first = await backfillRecentOutlookMessages(input);
    expect(first).toMatchObject({
      processedCount: 100,
      candidateCount: 100,
      nextPageToken: "page-3",
    });
    const last = await backfillRecentOutlookMessages({
      ...input,
      pageToken: first.nextPageToken,
    });
    expect(last).toMatchObject({ processedCount: 1, candidateCount: 1 });
    expect(last.nextPageToken).toBeUndefined();
    expect(processHistoryForUser).toHaveBeenCalledTimes(101);
    expect(list).toHaveBeenLastCalledWith(
      expect.objectContaining({ pageToken: "page-3" }),
    );
  });
  it("does not treat a cached message as proof its automation completed", async () => {
    vi.mocked(prisma.emailMessage.findMany).mockResolvedValue([
      { messageId: "cached-only" },
    ] as never);
    vi.mocked(createEmailProvider).mockResolvedValue({
      getMessagesWithPagination: vi.fn().mockResolvedValue({
        messages: [
          {
            id: "cached-only",
            threadId: "thread",
            date: new Date().toISOString(),
          },
        ],
      }),
    } as never);
    await backfillRecentOutlookMessages({
      emailAccountId: "account",
      emailAddress: "user@example.com",
      after: new Date(0),
      maxMessages: 100,
      logger,
    });
    expect(processHistoryForUser).toHaveBeenCalledOnce();
  });
});
