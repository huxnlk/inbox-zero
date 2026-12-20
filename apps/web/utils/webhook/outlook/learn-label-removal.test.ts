import { beforeEach, describe, expect, it, vi } from "vitest";
import prisma from "@/utils/prisma";
import {
  removeAiLearnedPattern,
  saveLearnedPattern,
} from "@/utils/rule/learned-patterns";
import {
  ActionType,
  ExecutedActionStatus,
  ExecutedRuleStatus,
  SystemType,
} from "@/generated/prisma/enums";
import { getMockParsedMessage } from "@/__tests__/mocks/email-provider.mock";
import { learnFromOutlookLabelRemoval } from "@/utils/webhook/outlook/learn-label-removal";
import { createTestLogger } from "@/__tests__/helpers";

vi.mock("@/utils/prisma", () => ({
  default: {
    executedRule: {
      findMany: vi.fn().mockResolvedValue([]),
    },
    action: {
      findMany: vi.fn().mockResolvedValue([]),
    },
    classificationFeedback: {
      upsert: vi
        .fn()
        .mockResolvedValue({ createdAt: new Date("2026-01-01T12:00:00Z") }),
      findFirst: vi.fn().mockResolvedValue({ id: "earlier-removal" }),
      count: vi.fn().mockResolvedValue(0),
    },
  },
}));

vi.mock("@/utils/rule/learned-patterns", () => ({
  saveLearnedPattern: vi.fn().mockResolvedValue(undefined),
  removeAiLearnedPattern: vi.fn().mockResolvedValue(0),
}));

const logger = createTestLogger();

describe("learnFromOutlookLabelRemoval", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(prisma.classificationFeedback.findFirst).mockResolvedValue({
      id: "earlier-removal",
    } as any);
    vi.mocked(prisma.executedRule.findMany).mockResolvedValue([]);
    vi.mocked(prisma.action.findMany).mockResolvedValue([]);
    vi.mocked(saveLearnedPattern).mockResolvedValue(undefined);
  });

  it("records feedback without an exclusion on the first removal from a sender", async () => {
    vi.mocked(prisma.classificationFeedback.findFirst).mockResolvedValue(null);
    vi.mocked(prisma.executedRule.findMany).mockResolvedValue([
      {
        rule: { id: "rule-1", systemType: SystemType.NEWSLETTER },
        actionItems: [{ labelId: "label-newsletter", label: "Newsletter" }],
      },
    ] as any);

    await learnFromOutlookLabelRemoval({
      message: getMockParsedMessage({
        id: "message-123",
        threadId: "thread-123",
        labelIds: ["INBOX"],
        headers: {
          ...getMockParsedMessage().headers,
          from: "sender@example.com",
        },
      }),
      emailAccountId: "email-account-123",
      logger,
    });

    expect(prisma.classificationFeedback.upsert).toHaveBeenCalledWith(
      expect.objectContaining({
        create: expect.objectContaining({
          emailAccountId: "email-account-123",
          sender: "sender@example.com",
          ruleId: "rule-1",
          messageId: "message-123",
        }),
      }),
    );
    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("records review evidence when a previously applied label is removed", async () => {
    vi.mocked(prisma.executedRule.findMany).mockResolvedValue([
      {
        rule: {
          id: "rule-1",
          systemType: SystemType.NEWSLETTER,
        },
        actionItems: [{ labelId: "label-newsletter", label: "Newsletter" }],
      },
    ] as any);

    const message = getMockParsedMessage({
      id: "message-123",
      threadId: "thread-123",
      labelIds: ["INBOX"],
      headers: {
        ...getMockParsedMessage().headers,
        from: "sender@example.com",
      },
    });

    await learnFromOutlookLabelRemoval({
      message,
      emailAccountId: "email-account-123",
      logger,
    });

    expect(prisma.classificationFeedback.upsert).toHaveBeenCalledTimes(1);
    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("preserves the AI-learned pattern when a custom rule's label is removed", async () => {
    vi.mocked(prisma.executedRule.findMany).mockResolvedValue([
      {
        rule: { id: "rule-custom", systemType: null },
        actionItems: [
          { type: ActionType.LABEL, labelId: "label-custom", label: "Custom" },
        ],
      },
    ] as any);

    const message = getMockParsedMessage({
      id: "message-123",
      threadId: "thread-123",
      labelIds: ["INBOX"],
      headers: {
        ...getMockParsedMessage().headers,
        from: "sender@example.com",
      },
    });

    await learnFromOutlookLabelRemoval({
      message,
      emailAccountId: "email-account-123",
      logger,
    });

    expect(
      vi.mocked(prisma.executedRule.findMany).mock.calls[0][0]?.where,
    ).not.toHaveProperty("rule");
    expect(prisma.classificationFeedback.upsert).toHaveBeenCalledTimes(1);
    expect(removeAiLearnedPattern).not.toHaveBeenCalled();
    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("only considers successfully applied executions for removal learning", async () => {
    const message = getMockParsedMessage({
      id: "message-123",
      threadId: "thread-123",
      labelIds: ["INBOX"],
      headers: {
        ...getMockParsedMessage().headers,
        from: "sender@example.com",
      },
    });

    await learnFromOutlookLabelRemoval({
      message,
      emailAccountId: "email-account-123",
      logger,
    });

    expect(prisma.executedRule.findMany).toHaveBeenCalledWith(
      expect.objectContaining({
        select: expect.objectContaining({
          actionItems: expect.objectContaining({
            where: expect.objectContaining({
              executionStatus: ExecutedActionStatus.SUCCEEDED,
            }),
          }),
        }),
        where: expect.objectContaining({
          actionItems: expect.objectContaining({
            some: expect.objectContaining({
              executionStatus: ExecutedActionStatus.SUCCEEDED,
            }),
          }),
          status: ExecutedRuleStatus.APPLIED,
        }),
      }),
    );
  });

  it("records review evidence when a MOVE_FOLDER action no longer matches parent folder", async () => {
    vi.mocked(prisma.executedRule.findMany).mockResolvedValue([
      {
        rule: {
          id: "rule-1",
          systemType: SystemType.COLD_EMAIL,
        },
        actionItems: [
          {
            type: "MOVE_FOLDER",
            folderId: "folder-cold-email",
            labelId: null,
            label: null,
          },
        ],
      },
    ] as any);

    const message = getMockParsedMessage({
      id: "message-123",
      threadId: "thread-123",
      parentFolderId: "inbox",
      headers: {
        ...getMockParsedMessage().headers,
        from: "sender@example.com",
      },
    });

    await learnFromOutlookLabelRemoval({
      message,
      emailAccountId: "email-account-123",
      logger,
    });

    expect(prisma.classificationFeedback.upsert).toHaveBeenCalledTimes(1);
    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("records a correction when a custom folder rule's filing is put back in the Inbox", async () => {
    vi.mocked(prisma.executedRule.findMany).mockResolvedValue([
      {
        rule: { id: "rule-fyi", systemType: null },
        actionItems: [
          {
            type: ActionType.MOVE_FOLDER,
            folderId: "folder-fyi",
            labelId: null,
            label: null,
          },
        ],
      },
    ] as any);

    await learnFromOutlookLabelRemoval({
      message: getMockParsedMessage({
        id: "message-123",
        threadId: "thread-123",
        labelIds: ["INBOX"],
        parentFolderId: "inbox-folder-id",
        headers: {
          ...getMockParsedMessage().headers,
          from: "colleague@example.com",
        },
      }),
      emailAccountId: "email-account-123",
      logger,
    });

    expect(prisma.classificationFeedback.upsert).toHaveBeenCalledTimes(1);
    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("does not learn an exclusion for a custom folder rule when the message is not in the Inbox root", async () => {
    vi.mocked(prisma.executedRule.findMany).mockResolvedValue([
      {
        rule: { id: "rule-fyi", systemType: null },
        actionItems: [
          {
            type: ActionType.MOVE_FOLDER,
            folderId: "folder-fyi",
            labelId: null,
            label: null,
          },
        ],
      },
    ] as any);

    await learnFromOutlookLabelRemoval({
      message: getMockParsedMessage({
        id: "message-123",
        threadId: "thread-123",
        labelIds: ["SENT"],
        parentFolderId: "sent-folder-id",
        headers: {
          ...getMockParsedMessage().headers,
          from: "colleague@example.com",
        },
      }),
      emailAccountId: "email-account-123",
      logger,
    });

    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("does not learn when MOVE_FOLDER target still matches parent folder", async () => {
    vi.mocked(prisma.executedRule.findMany).mockResolvedValue([
      {
        rule: {
          id: "rule-1",
          systemType: SystemType.COLD_EMAIL,
        },
        actionItems: [
          {
            type: "MOVE_FOLDER",
            folderId: "folder-cold-email",
            labelId: null,
            label: null,
          },
        ],
      },
    ] as any);

    const message = getMockParsedMessage({
      id: "message-123",
      threadId: "thread-123",
      parentFolderId: "folder-cold-email",
      headers: {
        ...getMockParsedMessage().headers,
        from: "sender@example.com",
      },
    });

    await learnFromOutlookLabelRemoval({
      message,
      emailAccountId: "email-account-123",
      logger,
    });

    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("does not learn when label remains on message", async () => {
    vi.mocked(prisma.executedRule.findMany).mockResolvedValue([
      {
        rule: {
          id: "rule-1",
          systemType: SystemType.NEWSLETTER,
        },
        actionItems: [{ labelId: "label-newsletter", label: "Newsletter" }],
      },
    ] as any);

    const message = getMockParsedMessage({
      id: "message-123",
      threadId: "thread-123",
      labelIds: ["INBOX", "label-newsletter"],
      headers: {
        ...getMockParsedMessage().headers,
        from: "sender@example.com",
      },
    });

    await learnFromOutlookLabelRemoval({
      message,
      emailAccountId: "email-account-123",
      logger,
    });

    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("does not treat missing label snapshot as label removal", async () => {
    vi.mocked(prisma.executedRule.findMany).mockResolvedValue([
      {
        rule: {
          id: "rule-1",
          systemType: SystemType.NEWSLETTER,
        },
        actionItems: [{ labelId: "label-newsletter", label: "Newsletter" }],
      },
    ] as any);

    const message = getMockParsedMessage({
      id: "message-123",
      threadId: "thread-123",
      labelIds: undefined,
      headers: {
        ...getMockParsedMessage().headers,
        from: "sender@example.com",
      },
    });

    await learnFromOutlookLabelRemoval({
      message,
      emailAccountId: "email-account-123",
      logger,
    });

    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("does not learn for non-learnable rule types", async () => {
    vi.mocked(prisma.executedRule.findMany).mockResolvedValue([
      {
        rule: {
          id: "rule-1",
          systemType: SystemType.TO_REPLY,
        },
        actionItems: [{ labelId: "label-to-reply", label: "To Reply" }],
      },
    ] as any);

    const message = getMockParsedMessage({
      id: "message-123",
      threadId: "thread-123",
      labelIds: ["INBOX"],
      headers: {
        ...getMockParsedMessage().headers,
        from: "sender@example.com",
      },
    });

    await learnFromOutlookLabelRemoval({
      message,
      emailAccountId: "email-account-123",
      logger,
    });

    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("does not learn when neither labels nor folder state can prove removal", async () => {
    vi.mocked(prisma.executedRule.findMany).mockResolvedValue([
      {
        rule: {
          id: "rule-1",
          systemType: SystemType.NEWSLETTER,
        },
        actionItems: [
          {
            type: "MOVE_FOLDER",
            folderId: "folder-cold-email",
            labelId: null,
            label: null,
          },
        ],
      },
    ] as any);

    const message = getMockParsedMessage({
      id: "message-123",
      threadId: "thread-123",
      labelIds: undefined,
      parentFolderId: undefined,
      headers: {
        ...getMockParsedMessage().headers,
        from: "sender@example.com",
      },
    });

    await learnFromOutlookLabelRemoval({
      message,
      emailAccountId: "email-account-123",
      logger,
    });

    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("deduplicates learning calls by rule id", async () => {
    vi.mocked(prisma.executedRule.findMany).mockResolvedValue([
      {
        rule: {
          id: "rule-1",
          systemType: SystemType.NEWSLETTER,
        },
        actionItems: [{ labelId: "label-newsletter", label: "Newsletter" }],
      },
      {
        rule: {
          id: "rule-1",
          systemType: SystemType.NEWSLETTER,
        },
        actionItems: [{ labelId: "label-newsletter", label: "Newsletter" }],
      },
    ] as any);

    const message = getMockParsedMessage({
      id: "message-123",
      threadId: "thread-123",
      labelIds: ["INBOX"],
      headers: {
        ...getMockParsedMessage().headers,
        from: "sender@example.com",
      },
    });

    await learnFromOutlookLabelRemoval({
      message,
      emailAccountId: "email-account-123",
      logger,
    });

    expect(prisma.classificationFeedback.upsert).toHaveBeenCalledTimes(1);
    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("does not learn when name-only action resolves to an existing label id", async () => {
    vi.mocked(prisma.executedRule.findMany).mockResolvedValue([
      {
        rule: {
          id: "rule-1",
          systemType: SystemType.NEWSLETTER,
        },
        actionItems: [{ labelId: null, label: "Newsletter" }],
      },
    ] as any);
    vi.mocked(prisma.action.findMany).mockResolvedValue([
      {
        ruleId: "rule-1",
        label: "Newsletter",
        labelId: "label-newsletter",
      },
    ] as any);

    const message = getMockParsedMessage({
      id: "message-123",
      threadId: "thread-123",
      labelIds: ["INBOX", "label-newsletter"],
      headers: {
        ...getMockParsedMessage().headers,
        from: "sender@example.com",
      },
    });

    await learnFromOutlookLabelRemoval({
      message,
      emailAccountId: "email-account-123",
      logger,
    });

    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("skips learning for unresolved name-only actions", async () => {
    vi.mocked(prisma.executedRule.findMany).mockResolvedValue([
      {
        rule: {
          id: "rule-1",
          systemType: SystemType.NEWSLETTER,
        },
        actionItems: [{ labelId: null, label: "Newsletter" }],
      },
    ] as any);
    vi.mocked(prisma.action.findMany).mockResolvedValue([]);

    const message = getMockParsedMessage({
      id: "message-123",
      threadId: "thread-123",
      labelIds: ["INBOX", "label-newsletter-id"],
      headers: {
        ...getMockParsedMessage().headers,
        from: "sender@example.com",
      },
    });

    await learnFromOutlookLabelRemoval({
      message,
      emailAccountId: "email-account-123",
      logger,
    });

    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });
});
