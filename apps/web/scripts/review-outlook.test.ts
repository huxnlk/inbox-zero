import { beforeEach, expect, it, vi } from "vitest";
import { collect } from "./review-outlook";
const mock = vi.hoisted(() => ({
  owner: vi.fn(),
  account: vi.fn(),
  first: vi.fn(),
  feedback: vi.fn(),
  evaluations: vi.fn(),
  graph: vi.fn(),
}));
vi.mock("@/utils/prisma", () => ({
  default: {
    emailAccount: { findUniqueOrThrow: mock.owner },
    account: { findUniqueOrThrow: mock.account },
    rule: { findFirstOrThrow: mock.first },
    classificationFeedback: { findMany: mock.feedback },
    threadTracker: { findMany: async () => [] },
    executedRule: { findMany: mock.evaluations },
  },
}));
vi.mock("@/utils/outlook/oauth", () => ({ fetchMicrosoftGraph: mock.graph }));
const args = ["user@example.org", "user", "response"];
const owner = { id: "user", mail: args[0] };
const row = {
  subject: "Private subject",
  id: "m",
  conversationId: "c",
  parentFolderId: "elsewhere",
  receivedDateTime: new Date(Date.now() - 10_000).toISOString(),
  isDraft: false,
  flag: { flagStatus: "notFlagged" },
  importance: "normal",
  categories: [],
  hasAttachments: false,
  isRead: true,
  toRecipients: [{ emailAddress: { address: args[0] } }],
  ccRecipients: [],
  bccRecipients: [],
};
const auth = {
  provider: "microsoft",
  providerAccountId: "user",
  access_token: "synthetic",
};
beforeEach(() => {
  vi.resetAllMocks();
  mock.owner.mockResolvedValue({ id: "local", accountId: "connection" });
  mock.account.mockResolvedValue(auth);
  mock.first.mockResolvedValue({
    createdAt: new Date(Date.now() - 86_400_000),
  });
  mock.feedback.mockResolvedValue([]);
  mock.evaluations.mockResolvedValue([
    {
      messageId: "m",
      threadId: "c",
      createdAt: new Date(Date.now() - 9000),
      status: "SKIPPED",
      actionItems: [],
    },
  ]);
  mock.graph.mockImplementation(async (path: string) =>
    Response.json(
      path.startsWith("/me?")
        ? owner
        : path.startsWith("/me/mailFolders/")
          ? { id: path }
          : { value: [row] },
    ),
  );
});
it("runs isolated with only scoped reads, no model calls or message data in diagnostics", async () => {
  const result = await collect(args);
  expect(result.digest.displaced).toEqual(["m"]);
  expect(JSON.stringify(result)).not.toContain(args[0]);
  expect(JSON.stringify(result)).not.toContain("synthetic");
  for (const [, request] of mock.graph.mock.calls) {
    expect(request.method).toBe("GET");
    expect(request.redirect).toBe("error");
    expect(request.headers.Prefer).toContain("ImmutableId");
  }
  for (const fn of [mock.evaluations, mock.feedback, mock.first])
    expect(fn.mock.calls[0][0].where.emailAccountId).toBe("local");
});
it("fails before reading Graph for a disconnected or unexpected account", async () => {
  for (const other of [
    { disconnectedAt: new Date() },
    { providerAccountId: "another" },
    { provider: "other" },
  ]) {
    mock.account.mockResolvedValue({ ...auth, ...other });
    await expect(collect(args)).rejects.toThrow();
  }
  expect(mock.graph).not.toHaveBeenCalled();
});
it("does not attempt a refresh or publish a partial result on provider failure", async () => {
  mock.graph.mockResolvedValue(new Response(null, { status: 401 }));
  await expect(collect(args)).rejects.toThrow();
  expect(mock.graph).toHaveBeenCalledTimes(1);
  expect(mock.evaluations).not.toHaveBeenCalled();
});
it("refuses an incomplete database sample", async () => {
  mock.evaluations.mockResolvedValue(new Array(20_001));
  await expect(collect(args)).rejects.toThrow("truncated");
});
it("retains delivery errors during restart replay", async () => {
  mock.evaluations.mockResolvedValue([
    {
      messageId: "m",
      threadId: "c",
      createdAt: new Date(Date.now() - 9000),
      status: "ERROR",
      actionItems: [
        { type: "FORWARD", executionStatus: "FAILED", sentMessageIds: [] },
      ],
    },
  ]);
  const first = await collect(args);
  expect(first.forwards).toEqual([
    { message: "m", state: "failed", repeat: false },
  ]);
  expect((await collect(args)).errors).toEqual(first.errors);
});
it("projects subjects only into the authenticated review", async () => {
  expect(JSON.stringify(await collect(args))).not.toContain(row.subject);
  const result = await collect(args, { id: "local", userId: "owner" });
  expect(result.entries.m).toMatchObject({ subject: row.subject, thread: "c" });
  expect(mock.owner.mock.calls.at(-1)?.[0].where).toMatchObject({
    id: "local",
    userId: "owner",
  });
});
