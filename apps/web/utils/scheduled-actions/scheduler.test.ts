import { describe, it, expect, vi, beforeEach } from "vitest";
import { ActionType, ScheduledActionStatus } from "@/generated/prisma/enums";
import { cancelScheduledActions, scheduleDelayedActions } from "./scheduler";
import { canActionBeDelayed } from "@/utils/delayed-actions";
import prisma from "@/utils/__mocks__/prisma";

const { mockPublish, mockEnv } = vi.hoisted(() => ({
  mockPublish: vi.fn(),
  mockEnv: { QSTASH_TOKEN: "", NEXT_PUBLIC_BASE_URL: "https://example.test" },
}));
vi.mock("@upstash/qstash", () => ({
  Client: vi.fn(function () {
    return { publishJSON: mockPublish };
  }),
}));

vi.mock("@/utils/prisma");
vi.mock("@/env", () => ({
  env: mockEnv,
}));
vi.mock("@/utils/upstash", () => ({
  qstash: {
    messages: {
      delete: vi.fn().mockResolvedValue({}),
    },
  },
}));

describe("scheduler", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    mockEnv.QSTASH_TOKEN = "";
    prisma.$transaction.mockImplementation(async (operations) =>
      Promise.all(operations as never[]),
    );
  });

  it("persists all delayed prerequisites before publishing the first filing callback", async () => {
    mockEnv.QSTASH_TOKEN = "test-qstash";
    const persisted: string[] = [];
    prisma.scheduledAction.create.mockImplementation(async ({ data }) => {
      persisted.push(data.actionType);
      return { ...data, id: `scheduled-${persisted.length}` } as never;
    });
    mockPublish.mockImplementation(async () => {
      expect(persisted).toEqual([ActionType.ARCHIVE, ActionType.SEND_EMAIL]);
      return { messageId: "queued" };
    });
    prisma.$transaction.mockImplementation(async (operations) =>
      Promise.all(operations as never[]),
    );
    await scheduleDelayedActions({
      rules: [
        {
          executedRuleId: "batch-rule",
          actionItems: [
            { type: ActionType.ARCHIVE, delayInMinutes: 1 },
            { type: ActionType.SEND_EMAIL, delayInMinutes: 1 },
          ],
        },
      ],
      messageId: "message",
      threadId: "thread",
      emailAccountId: "account",
    });
    expect(mockPublish).toHaveBeenCalledTimes(2);
  });

  it("publishes only after delayed intents in every matched sibling rule are persisted", async () => {
    mockEnv.QSTASH_TOKEN = "test-qstash";
    const persisted: string[] = [];
    prisma.scheduledAction.create.mockImplementation(async ({ data }) => {
      persisted.push(`${data.executedRuleId}:${data.actionType}`);
      return { ...data, id: `scheduled-${persisted.length}` } as never;
    });
    prisma.$transaction.mockImplementation(async (operations) =>
      Promise.all(operations as never[]),
    );
    mockPublish.mockImplementation(async () => {
      expect(persisted).toEqual(["filing:ARCHIVE", "mixed:SEND_EMAIL"]);
      return { messageId: "queued" };
    });
    await scheduleDelayedActions({
      rules: [
        {
          executedRuleId: "filing",
          actionItems: [{ type: ActionType.ARCHIVE, delayInMinutes: 1 }],
        },
        {
          executedRuleId: "mixed",
          actionItems: [
            { type: ActionType.STAR },
            { type: ActionType.SEND_EMAIL, delayInMinutes: 1 },
          ],
        },
      ],
      messageId: "message",
      threadId: "thread",
      emailAccountId: "account",
    });
    expect(prisma.$transaction).toHaveBeenCalledOnce();
    expect(mockPublish).toHaveBeenCalledTimes(2);
    expect(prisma.$transaction.mock.invocationCallOrder[0]).toBeLessThan(
      mockPublish.mock.invocationCallOrder[0],
    );
  });

  it("never publishes earlier filing intents when later batch persistence fails", async () => {
    mockEnv.QSTASH_TOKEN = "test-qstash";
    prisma.scheduledAction.create
      .mockResolvedValueOnce({
        id: "filing",
        scheduledFor: new Date(),
      } as never)
      .mockRejectedValueOnce(new Error("persistence failed"));
    prisma.$transaction.mockImplementation(async (operations) =>
      Promise.all(operations as never[]),
    );
    await expect(
      scheduleDelayedActions({
        rules: [
          {
            executedRuleId: "filing",
            actionItems: [{ type: ActionType.ARCHIVE, delayInMinutes: 1 }],
          },
          {
            executedRuleId: "handoff",
            actionItems: [{ type: ActionType.SEND_EMAIL, delayInMinutes: 1 }],
          },
        ],
        messageId: "message",
        threadId: "thread",
        emailAccountId: "account",
      }),
    ).rejects.toThrow("persistence failed");
    expect(mockPublish).not.toHaveBeenCalled();
  });

  describe("canActionBeDelayed", () => {
    it("should return true for supported actions", () => {
      expect(canActionBeDelayed(ActionType.ARCHIVE)).toBe(true);
      expect(canActionBeDelayed(ActionType.LABEL)).toBe(true);
      expect(canActionBeDelayed(ActionType.MARK_READ)).toBe(true);
      expect(canActionBeDelayed(ActionType.REPLY)).toBe(true);
      expect(canActionBeDelayed(ActionType.SEND_EMAIL)).toBe(true);
      expect(canActionBeDelayed(ActionType.FORWARD)).toBe(true);
    });

    it("should return false for unsupported actions", () => {
      expect(canActionBeDelayed(ActionType.CALL_WEBHOOK)).toBe(false);
      expect(canActionBeDelayed(ActionType.DRAFT_EMAIL)).toBe(false);
      expect(canActionBeDelayed(ActionType.MARK_SPAM)).toBe(false);
      expect(canActionBeDelayed(ActionType.DIGEST)).toBe(false);
    });
  });

  describe("cancelScheduledActions", () => {
    it("should cancel scheduled actions for a specific rule", async () => {
      prisma.scheduledAction.findMany.mockResolvedValue([
        { id: "action-1", scheduledId: "qstash-msg-1" },
        { id: "action-2", scheduledId: "qstash-msg-2" },
      ] as any);
      prisma.scheduledAction.updateMany.mockResolvedValue({ count: 2 });

      const result = await cancelScheduledActions({
        messageId: "msg-123",
        emailAccountId: "account-123",
        ruleId: "rule-123",
      });

      expect(result).toBe(2);
      expect(prisma.scheduledAction.findMany).toHaveBeenCalledWith(
        expect.objectContaining({
          where: expect.objectContaining({
            emailAccountId: "account-123",
            messageId: "msg-123",
            status: ScheduledActionStatus.PENDING,
            executedRule: { ruleId: "rule-123" },
          }),
        }),
      );
      expect(prisma.scheduledAction.updateMany).toHaveBeenCalledWith(
        expect.objectContaining({
          where: expect.objectContaining({
            emailAccountId: "account-123",
            messageId: "msg-123",
            status: ScheduledActionStatus.PENDING,
            executedRule: { ruleId: "rule-123" },
          }),
          data: { status: ScheduledActionStatus.CANCELLED },
        }),
      );
    });

    it("should return zero when no actions to cancel", async () => {
      prisma.scheduledAction.findMany.mockResolvedValue([]);
      prisma.scheduledAction.updateMany.mockResolvedValue({ count: 0 });

      const result = await cancelScheduledActions({
        messageId: "msg-456",
        emailAccountId: "account-123",
        ruleId: "rule-456",
      });

      expect(result).toBe(0);
    });

    it("should include threadId when provided", async () => {
      prisma.scheduledAction.findMany.mockResolvedValue([
        { id: "action-1", scheduledId: "qstash-msg-1" },
      ] as any);
      prisma.scheduledAction.updateMany.mockResolvedValue({ count: 1 });

      await cancelScheduledActions({
        messageId: "msg-123",
        emailAccountId: "account-123",
        threadId: "thread-123",
        ruleId: "rule-123",
        reason: "Custom reason",
      });

      expect(prisma.scheduledAction.findMany).toHaveBeenCalledWith(
        expect.objectContaining({
          where: expect.objectContaining({ threadId: "thread-123" }),
        }),
      );
      expect(prisma.scheduledAction.updateMany).toHaveBeenCalledWith(
        expect.objectContaining({
          where: expect.objectContaining({ threadId: "thread-123" }),
        }),
      );
    });
  });

  describe("scheduled action payloads", () => {
    it("persists the folder and label targets for delayed actions", async () => {
      prisma.scheduledAction.create.mockResolvedValue({
        id: "scheduled-action-123",
      } as any);

      await scheduleDelayedActions({
        messageId: "msg-123",
        threadId: "thread-123",
        emailAccountId: "account-123",
        rules: [
          {
            executedRuleId: "rule-123",
            actionItems: [
              {
                type: ActionType.MOVE_FOLDER,
                delayInMinutes: 60,
                label: "Receipts",
                labelId: "Label_42",
                folderName: "Receipts",
                folderId: "folder-receipts",
              },
            ],
          },
        ],
      });

      expect(prisma.scheduledAction.create).toHaveBeenCalledWith({
        data: expect.objectContaining({
          labelId: "Label_42",
          folderName: "Receipts",
          folderId: "folder-receipts",
        }),
      });
    });

    it("persists selectedAttachments for delayed actions", async () => {
      prisma.scheduledAction.create.mockResolvedValue({
        id: "scheduled-action-123",
      } as any);

      await scheduleDelayedActions({
        messageId: "msg-123",
        threadId: "thread-123",
        emailAccountId: "account-123",
        rules: [
          {
            executedRuleId: "rule-123",
            actionItems: [
              {
                type: ActionType.REPLY,
                delayInMinutes: 15,
                content: "Follow up",
                selectedAttachments: [
                  {
                    fileId: "drive-file-1",
                    name: "proposal.pdf",
                    mimeType: "application/pdf",
                  },
                ],
              },
            ],
          },
        ],
      });

      expect(prisma.scheduledAction.create).toHaveBeenCalledWith({
        data: expect.objectContaining({
          executedRuleId: "rule-123",
          actionType: ActionType.REPLY,
          messageId: "msg-123",
          threadId: "thread-123",
          emailAccountId: "account-123",
          selectedAttachments: [
            {
              fileId: "drive-file-1",
              name: "proposal.pdf",
              mimeType: "application/pdf",
            },
          ],
        }),
      });
    });
  });
});
