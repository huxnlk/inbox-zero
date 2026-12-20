vi.mock("@/utils/ai/knowledge/sent-writing-style", () => ({
  refreshSentWritingStyle: vi.fn().mockResolvedValue(undefined),
}));
import { beforeEach, describe, expect, it, vi } from "vitest";
import { createTestLogger } from "@/__tests__/helpers";
import { reconcileOutlookAccount, outlookReconciliationKey } from "./reconcile";
const mocks = vi.hoisted(() => ({
  get: vi.fn(),
  set: vi.fn(),
  lock: vi.fn(),
  clear: vi.fn(),
  provider: vi.fn(),
  account: vi.fn(),
  enqueue: vi.fn(),
  continuation: vi.fn(),
  sync: vi.fn(),
  filed: vi.fn(),
  renew: vi.fn(),
}));
vi.mock("@/utils/prisma", () => ({
  default: {
    emailAccount: { findUniqueOrThrow: mocks.account },
    executedRule: { findMany: mocks.filed },
  },
}));
vi.mock("@/utils/redis", () => ({ redis: { get: mocks.get, set: mocks.set } }));
vi.mock("@/utils/redis/owned-lock", () => ({
  acquireOwnedLock: mocks.lock,
  clearOwnedLock: mocks.clear,
  setCheckpointIfOwned: ({ key, value }: any) => mocks.set(key, value),
}));
vi.mock("@/utils/email/provider", () => ({
  createEmailProvider: mocks.provider,
}));
vi.mock("@/utils/queue/bullmq", () => ({
  enqueueBullmqHttpJob: mocks.enqueue,
}));
vi.mock("@/utils/outlook/reconciliation-queue", () => ({
  enqueueOutlookReconciliation: mocks.continuation,
}));
vi.mock("@/utils/outlook/subscription-manager", () => ({
  createManagedOutlookSubscription: mocks.renew,
}));
describe("durable Microsoft reconciliation", () => {
  const logger = createTestLogger();
  beforeEach(() => {
    vi.resetAllMocks();
    mocks.account.mockResolvedValue({
      id: "te",
      watchEmailsSubscriptionId: "live",
      watchEmailsExpirationDate: new Date(Date.now() + 86_400_000),
      email: "te@example.com",
      account: { provider: "microsoft", disconnectedAt: null },
    });
    mocks.renew.mockResolvedValue({ subscriptionId: "subscription" });
    mocks.filed.mockResolvedValue([]);
    mocks.lock.mockResolvedValue("owned");
    mocks.get.mockImplementation(async (key) =>
      key.startsWith("outlook-maintenance:")
        ? { lastRenewedAt: new Date().toISOString() }
        : null,
    );
    mocks.provider.mockResolvedValue({
      getFolderCounts: async () => [
        { id: "in", systemType: "INBOX" },
        { id: "sent", systemType: "SENT" },
      ],
      syncLocalMail: mocks.sync,
    });
    mocks.sync.mockResolvedValue({
      status: "ok",
      phase: "folder-changes",
      result: { messages: [], cursor: "delta", hasMore: false },
    });
  });
  it("persists bootstrap boundary before Graph and excludes old historical mail", async () => {
    mocks.sync.mockResolvedValue({
      status: "ok",
      phase: "folder-changes",
      result: {
        messages: [
          { id: "old", receivedDateTime: "2020-01-01" },
          { id: "new", receivedDateTime: new Date().toISOString() },
        ],
        cursor: "next",
        hasMore: true,
      },
    });
    await reconcileOutlookAccount("te", logger);
    expect(mocks.set.mock.invocationCallOrder[0]).toBeLessThan(
      mocks.sync.mock.invocationCallOrder[0],
    );
    expect(mocks.enqueue).toHaveBeenCalledTimes(2);
    expect(mocks.enqueue).toHaveBeenCalledWith(
      expect.objectContaining({
        body: { emailAccountId: "te", messageId: "new", recovery: true },
      }),
    );
    expect(mocks.continuation).toHaveBeenCalledWith("te");
  });
  it("durably hands off old Inbox corrections after baseline but does not replay old Sent", async () => {
    mocks.get.mockImplementation(async (key) =>
      key.startsWith("outlook-maintenance:")
        ? { lastRenewedAt: new Date().toISOString() }
        : {
            folderId: key.endsWith("INBOX") ? "in" : "sent",
            after: new Date().toISOString(),
            initialized: true,
            pending: false,
            cursor: "baseline",
          },
    );
    mocks.sync.mockResolvedValue({
      status: "ok",
      phase: "folder-changes",
      result: {
        messages: [{ id: "old", receivedDateTime: "2020-01-01" }],
        cursor: "delta",
        hasMore: false,
      },
    });
    await reconcileOutlookAccount("te", logger);
    expect(mocks.enqueue).toHaveBeenCalledTimes(1);
    expect(mocks.enqueue).toHaveBeenCalledWith(
      expect.objectContaining({
        body: { emailAccountId: "te", messageId: "old", recovery: false },
      }),
    );
  });
  it("never advances cursor when durable message handoff fails", async () => {
    mocks.sync.mockResolvedValue({
      status: "ok",
      phase: "folder-changes",
      result: {
        messages: [{ id: "new", receivedDateTime: new Date().toISOString() }],
        cursor: "next",
        hasMore: true,
      },
    });
    mocks.enqueue.mockRejectedValue(new Error("Redis unavailable"));
    await expect(reconcileOutlookAccount("te", logger)).rejects.toThrow(
      "Redis unavailable",
    );
    expect(mocks.set).toHaveBeenCalledTimes(1);
    expect(mocks.clear).toHaveBeenCalledWith({
      key: "outlook-reconciliation-lock:te",
      lockToken: "owned",
    });
  });
  it("retains checkpoint on Graph pause", async () => {
    mocks.sync.mockResolvedValue({ status: "paused", retryAfterMs: 1000 });
    await expect(reconcileOutlookAccount("te", logger)).rejects.toThrow(
      "paused",
    );
    expect(mocks.set).toHaveBeenCalledTimes(1);
    expect(mocks.enqueue).not.toHaveBeenCalled();
  });
  it("resets an expired provider cursor without changing the recovery boundary", async () => {
    mocks.get.mockImplementation(async (key) =>
      key.startsWith("outlook-maintenance:")
        ? { lastRenewedAt: new Date().toISOString() }
        : {
            folderId: key.endsWith("INBOX") ? "in" : "sent",
            after: "2026-01-01",
            cursor: "expired",
            initialized: true,
          },
    );
    mocks.sync.mockResolvedValue({ status: "reset-required" });
    await reconcileOutlookAccount("te", logger);
    expect(mocks.set).toHaveBeenCalledWith(
      outlookReconciliationKey("te", "INBOX"),
      expect.objectContaining({
        after: "2026-01-01",
        initialized: false,
        cursor: undefined,
      }),
    );
    expect(mocks.continuation).toHaveBeenCalledWith("te");
  });
  it("recovers an old filing correction even when the delta token expired", async () => {
    mocks.filed.mockResolvedValue([{ messageId: "returned" }]);
    mocks.sync.mockResolvedValue({
      status: "ok",
      phase: "folder-changes",
      result: {
        messages: [
          { id: "returned", receivedDateTime: "2020-01-01" },
          { id: "historical", receivedDateTime: "2020-01-01" },
        ],
        cursor: "delta",
        hasMore: false,
      },
    });
    await reconcileOutlookAccount("te", logger);
    expect(mocks.enqueue).toHaveBeenCalledTimes(1);
    expect(mocks.enqueue).toHaveBeenCalledWith(
      expect.objectContaining({
        body: { emailAccountId: "te", messageId: "returned", recovery: false },
      }),
    );
  });
  it("reports per-account renewal failure and does not claim catch-up success", async () => {
    mocks.get.mockResolvedValue(null);
    mocks.renew.mockResolvedValue(null);
    await expect(reconcileOutlookAccount("te", logger)).rejects.toThrow(
      "renewal failed",
    );
    expect(mocks.sync).not.toHaveBeenCalled();
  });
  it.each([
    "bad",
    new Date(Date.now() + 86_400_000).toISOString(),
  ])("recovers an invalid maintenance timestamp %s", async (lastRenewedAt) => {
    mocks.get.mockImplementation(async (key) =>
      key.startsWith("outlook-maintenance:") ? { lastRenewedAt } : null,
    );
    await reconcileOutlookAccount("te", logger);
    expect(mocks.renew).toHaveBeenCalledTimes(1);
  });
  it("repairs an expiring subscription even with a fresh maintenance stamp", async () => {
    mocks.account.mockResolvedValueOnce({
      id: "second",
      watchEmailsSubscriptionId: "sub",
      watchEmailsExpirationDate: new Date(Date.now() + 120_000),
      account: { provider: "microsoft", disconnectedAt: null },
    });
    await reconcileOutlookAccount("second", logger);
    expect(mocks.renew).toHaveBeenCalledWith(
      expect.objectContaining({ emailAccountId: "second" }),
    );
  });
  it("does not overlap account sync jobs", async () => {
    mocks.lock.mockResolvedValue(null);
    await expect(reconcileOutlookAccount("te", logger)).rejects.toThrow(
      "already active",
    );
    expect(mocks.provider).not.toHaveBeenCalled();
  });
});
