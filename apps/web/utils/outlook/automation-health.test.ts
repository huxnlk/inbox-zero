import { beforeEach, describe, expect, it, vi } from "vitest";
import { getOutlookAutomationHealth } from "./automation-health";
const m = vi.hoisted(() => ({
  queues: vi.fn(),
  accounts: vi.fn(),
  count: vi.fn(),
  get: vi.fn(),
}));
vi.mock("@/utils/prisma", () => ({
  default: {
    emailAccount: { findMany: m.accounts },
    executedRule: { count: m.count },
  },
}));
vi.mock("@/utils/redis", () => ({ redis: { get: m.get } }));
vi.mock("@/utils/queue/backend", () => ({ getQueueBackend: () => "bullmq" }));
vi.mock("@/utils/queue/bullmq", () => ({ getOutlookQueueHealth: m.queues }));
vi.mock("@/utils/outlook/reconcile", () => ({
  outlookReconciliationKey: (id: string, folder: string) => id + folder,
}));
describe("Microsoft automation operational health", () => {
  beforeEach(() => {
    vi.resetAllMocks();
    m.queues.mockResolvedValue([
      {
        name: "outlook-webhooks",
        workers: 1,
        counts: { failed: 0 },
        oldestPendingAgeMs: 0,
      },
    ]);
    m.accounts.mockResolvedValue([
      {
        id: "a",
        email: "a@example.com",
        account: { disconnectedAt: null },
        watchEmailsSubscriptionId: "subscription",
        watchEmailsExpirationDate: new Date(Date.now() + 86_400_000),
      },
    ]);
    m.count.mockResolvedValue(0);
    m.get.mockResolvedValue({
      initialized: true,
      pending: false,
      lastProgressAt: new Date().toISOString(),
    });
  });
  it("accepts a quiet mailbox when server reconciliation is current", async () => {
    expect((await getOutlookAutomationHealth()).status).toBe("healthy");
  });
  it("keeps aged failures visible separately from retryable incidents", async () => {
    m.count.mockImplementation(async ({ where }) =>
      where.status === "ERROR" &&
      where.createdAt.lt &&
      where.emailAccountId === "a"
        ? 5
        : 0,
    );
    const health = await getOutlookAutomationHealth();
    expect(health.accounts[0]).toMatchObject({
      historicalErrors: 5,
      failedActions: 0,
    });
    expect(health.status).toBe("healthy");
  });
  it.each([
    "invalid",
    "2999-01-01",
  ])("rejects impossible progress %s", async (lastProgressAt) => {
    m.get.mockResolvedValue({ lastProgressAt });
    expect((await getOutlookAutomationHealth()).status).toBe("attention");
  });
  it("does not hide failed durable work behind a current checkpoint", async () => {
    m.queues.mockResolvedValue([
      {
        name: "outlook-webhooks",
        workers: 1,
        counts: { failed: 1 },
        oldestPendingAgeMs: 0,
      },
    ]);
    expect((await getOutlookAutomationHealth()).issues).toContainEqual({
      code: "failed_jobs_need_review",
      queue: "outlook-webhooks",
    });
  });
  it("reports stale recovery and missing workers independently", async () => {
    m.get.mockResolvedValue({ lastProgressAt: "2020-01-01" });
    m.queues.mockResolvedValue([
      {
        name: "outlook-webhooks",
        workers: 0,
        counts: {},
        oldestPendingAgeMs: 0,
      },
    ]);
    const health = await getOutlookAutomationHealth();
    expect(health.status).toBe("attention");
    expect(health.issues.map((issue) => issue.code)).toEqual(
      expect.arrayContaining([
        "worker_unavailable",
        "reconciliation_stale_inbox",
        "reconciliation_stale_sent",
      ]),
    );
  });
});
