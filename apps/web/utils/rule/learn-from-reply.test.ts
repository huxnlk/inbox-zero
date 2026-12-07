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
  return {
    getMessage: vi
      .fn()
      .mockResolvedValue(
        getMockParsedMessage({ id: "inbound-1", headers: { from } as any }),
      ),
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
    prisma.executedRule.findFirst.mockResolvedValue(filed as any);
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
    expect(p.getMessage).toHaveBeenCalledWith("inbound-1");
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

    expect(p.getMessage).not.toHaveBeenCalled();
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
});
