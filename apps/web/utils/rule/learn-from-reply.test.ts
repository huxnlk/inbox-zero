import { beforeEach, describe, expect, it, vi } from "vitest";
import prisma from "@/utils/__mocks__/prisma";
import { isRuleGeneratedMessage } from "@/utils/ai/rule-generated-message";
import { recordLabelRemovalLearning } from "@/utils/rule/record-label-removal-learning";
import { getMockParsedMessage } from "@/__tests__/mocks/email-provider.mock";
import { createTestLogger } from "@/__tests__/helpers";
import { learnFromReplyToFiledThread } from "./learn-from-reply";

vi.mock("@/utils/prisma");
vi.mock("@/utils/ai/rule-generated-message", () => ({
  isRuleGeneratedMessage: vi.fn().mockResolvedValue(false),
}));
vi.mock("@/utils/rule/record-label-removal-learning", () => ({
  recordLabelRemovalLearning: vi.fn().mockResolvedValue(undefined),
}));

const logger = createTestLogger();
const sentAt = new Date("2026-12-07T05:00:00Z");

const reply = {
  id: "reply-1",
  threadId: "thread-1",
  internalDate: String(sentAt.getTime()),
  headers: { subject: "RE: Site visit" },
} as any;

function provider(from = "Jay Reddy <jreddy@example.com>") {
  const inbound = getMockParsedMessage({
    id: "inbound-1",
    internalDate: String(sentAt.getTime() - 60_000),
    labelIds: ["INBOX"],
    headers: { from, "message-id": "<inbound-1@example.com>" } as any,
  });
  return {
    getMessage: vi.fn().mockResolvedValue(inbound),
    getThread: vi
      .fn()
      .mockResolvedValue({ id: "thread-1", messages: [inbound] }),
    isSentMessage: vi.fn((m: any) => m.labelIds?.includes("SENT") ?? false),
  };
}

const filed = {
  messageId: "inbound-1",
  threadId: "thread-1",
  rule: { id: "rule-fyi", systemType: null },
};

describe("learnFromReplyToFiledThread", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(isRuleGeneratedMessage).mockResolvedValue(false);
    prisma.executedRule.findFirst.mockImplementation(async (args: any) =>
      typeof args.where.messageId === "string" &&
      args.where.messageId !== filed.messageId
        ? null
        : (filed as any),
    );
  });

  it("records the reply as a correction of the latest filing in the thread", async () => {
    const p = provider();

    await learnFromReplyToFiledThread({
      emailAccountId: "account-1",
      userEmail: "robbie@example.com",
      message: reply,
      provider: p,
      logger,
    });

    expect(prisma.executedRule.findFirst).toHaveBeenCalledWith(
      expect.objectContaining({
        where: expect.objectContaining({
          emailAccountId: "account-1",
          threadId: "thread-1",
          messageId: { not: "reply-1" },
          createdAt: {
            lte: sentAt,
            gte: new Date("2026-11-30T05:00:00Z"),
          },
        }),
        orderBy: { createdAt: "desc" },
      }),
    );
    expect(p.getThread).toHaveBeenCalledWith("thread-1", { complete: true });
    expect(recordLabelRemovalLearning).toHaveBeenCalledWith(
      expect.objectContaining({
        sender: "jreddy@example.com",
        ruleId: "rule-fyi",
        systemType: null,
        messageId: "inbound-1",
        threadId: "thread-1",
        emailAccountId: "account-1",
        filingCorrected: true,
      }),
    );
  });

  it("does nothing when no message in the thread was filed before the reply", async () => {
    prisma.executedRule.findFirst.mockResolvedValue(null);
    const p = provider();

    await learnFromReplyToFiledThread({
      emailAccountId: "account-1",
      userEmail: "robbie@example.com",
      message: reply,
      provider: p,
      logger,
    });

    expect(p.getThread).not.toHaveBeenCalled();
    expect(recordLabelRemovalLearning).not.toHaveBeenCalled();
  });

  it("ignores mail a rule sent, such as an automatic forward", async () => {
    vi.mocked(isRuleGeneratedMessage).mockResolvedValue(true);

    await learnFromReplyToFiledThread({
      emailAccountId: "account-1",
      userEmail: "robbie@example.com",
      message: reply,
      provider: provider(),
      logger,
    });

    expect(prisma.executedRule.findFirst).not.toHaveBeenCalled();
    expect(recordLabelRemovalLearning).not.toHaveBeenCalled();
  });

  it("ignores a forward of the filed message", async () => {
    await learnFromReplyToFiledThread({
      emailAccountId: "account-1",
      userEmail: "robbie@example.com",
      message: { ...reply, headers: { subject: "FW: Site visit" } },
      provider: provider(),
      logger,
    });

    expect(prisma.executedRule.findFirst).not.toHaveBeenCalled();
    expect(recordLabelRemovalLearning).not.toHaveBeenCalled();
  });

  it("does not learn against the user's own address", async () => {
    await learnFromReplyToFiledThread({
      emailAccountId: "account-1",
      userEmail: "Robbie@Example.com",
      message: reply,
      provider: provider("robbie@example.com"),
      logger,
    });

    expect(recordLabelRemovalLearning).not.toHaveBeenCalled();
  });
  it("does not penalize an older filing when the reply concerns newer unfiled mail", async () => {
    const p = provider();
    const thread = await p.getThread();
    thread.messages.push(
      getMockParsedMessage({
        id: "inbound-2",
        internalDate: String(sentAt.getTime() - 1000),
        labelIds: ["INBOX"],
        headers: {
          from: "other@example.com",
          "message-id": "<inbound-2@example.com>",
        } as any,
      }),
    );
    await learnFromReplyToFiledThread({
      emailAccountId: "account-1",
      userEmail: "robbie@example.com",
      message: reply,
      provider: p,
      logger,
    });
    expect(recordLabelRemovalLearning).not.toHaveBeenCalled();
  });
  it("uses a genuine reply reference rather than unrelated later thread mail", async () => {
    const p = provider();
    const thread = await p.getThread();
    thread.messages.push(
      getMockParsedMessage({
        id: "inbound-2",
        internalDate: String(sentAt.getTime() - 1000),
        labelIds: ["INBOX"],
        headers: {
          from: "other@example.com",
          "message-id": "<inbound-2@example.com>",
        } as any,
      }),
    );
    await learnFromReplyToFiledThread({
      emailAccountId: "account-1",
      userEmail: "robbie@example.com",
      message: {
        ...reply,
        headers: { ...reply.headers, "in-reply-to": "<inbound-1@example.com>" },
      },
      provider: p,
      logger,
    });
    expect(recordLabelRemovalLearning).toHaveBeenCalledTimes(1);
  });
  it("does not infer a filing correction from an unknown reply reference", async () => {
    await learnFromReplyToFiledThread({
      emailAccountId: "account-1",
      userEmail: "robbie@example.com",
      message: {
        ...reply,
        headers: { ...reply.headers, "in-reply-to": "<other@example.com>" },
      },
      provider: provider(),
      logger,
    });
    expect(recordLabelRemovalLearning).not.toHaveBeenCalled();
  });
  it("learns an explicit reply to an older filed message when a later filing exists", async () => {
    prisma.executedRule.findFirst
      .mockResolvedValueOnce({ ...filed, messageId: "inbound-2" } as any)
      .mockResolvedValueOnce(filed as any);
    const p = provider();
    const thread = await p.getThread();
    thread.messages.push(
      getMockParsedMessage({
        id: "inbound-2",
        internalDate: String(sentAt.getTime() - 1000),
        labelIds: ["INBOX"],
        headers: {
          from: "other@example.com",
          "message-id": "<inbound-2@example.com>",
        } as any,
      }),
    );
    await learnFromReplyToFiledThread({
      emailAccountId: "account-1",
      userEmail: "robbie@example.com",
      message: {
        ...reply,
        headers: { ...reply.headers, "in-reply-to": "<inbound-1@example.com>" },
      },
      provider: p,
      logger,
    });
    expect(recordLabelRemovalLearning).toHaveBeenCalledWith(
      expect.objectContaining({
        messageId: "inbound-1",
        ruleId: filed.rule.id,
      }),
    );
  });
  it("does not guess a reply target when the newest incoming timestamps tie", async () => {
    const p = provider();
    const thread = await p.getThread();
    thread.messages.push({
      ...thread.messages[0],
      id: "inbound-2",
      headers: {
        ...thread.messages[0].headers,
        "message-id": "<inbound-2@example.com>",
      },
    });
    await learnFromReplyToFiledThread({
      emailAccountId: "account-1",
      userEmail: "robbie@example.com",
      message: reply,
      provider: p,
      logger,
    });
    expect(recordLabelRemovalLearning).not.toHaveBeenCalled();
  });
  it("orders native Microsoft ISO dates before inferring the newest inbound reply target", async () => {
    const p = provider();
    const thread = await p.getThread();
    thread.messages[0].internalDate = new Date(
      sentAt.getTime() - 60_000,
    ).toISOString();
    thread.messages.push(
      getMockParsedMessage({
        id: "inbound-2",
        internalDate: new Date(sentAt.getTime() - 1000).toISOString(),
        labelIds: ["INBOX"],
        headers: { from: "other@example.com" } as any,
      }),
    );
    await learnFromReplyToFiledThread({
      emailAccountId: "account-1",
      userEmail: "robbie@example.com",
      message: { ...reply, internalDate: sentAt.toISOString() },
      provider: p,
      logger,
    });
    expect(recordLabelRemovalLearning).not.toHaveBeenCalled();
  });
});
