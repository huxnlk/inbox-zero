import type { Prisma } from "@/generated/prisma/client";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
  ClassificationFeedbackEventType,
  GroupItemSource,
  SystemType,
} from "@/generated/prisma/enums";
import prisma from "@/utils/__mocks__/prisma";
import { saveClassificationFeedback } from "@/utils/rule/classification-feedback";
import {
  removeAiLearnedPattern,
  saveLearnedPattern,
} from "@/utils/rule/learned-patterns";
import {
  BULK_LABEL_REMOVAL_THRESHOLD,
  getBulkRemovedLabelIds,
  recordLabelRemovalLearning,
} from "./record-label-removal-learning";
import { createTestLogger } from "@/__tests__/helpers";

vi.mock("@/utils/prisma");
vi.mock("@/utils/rule/learned-patterns", () => ({
  saveLearnedPattern: vi.fn().mockResolvedValue(undefined),
  removeAiLearnedPattern: vi.fn().mockResolvedValue(0),
}));
vi.mock("@/utils/rule/classification-feedback", () => ({
  saveClassificationFeedback: vi
    .fn()
    .mockResolvedValue({ createdAt: new Date("2026-01-01T12:00:00Z") }),
}));

// Exercise the awaited results without emulating Prisma's fluent query client.
const countFeedback = vi.mocked<
  (args?: Prisma.ClassificationFeedbackCountArgs) => Promise<number>
>(prisma.classificationFeedback.count);
const firstFeedback = vi.mocked<
  (
    args?: Prisma.ClassificationFeedbackFindFirstArgs,
  ) => Promise<{ id: string } | null>
>(prisma.classificationFeedback.findFirst);
const deletePatterns = vi.mocked<
  (args?: Prisma.GroupItemDeleteManyArgs) => Promise<{ count: number }>
>(prisma.groupItem.deleteMany);
const logger = createTestLogger();

const removal = {
  sender: "Sender@example.com",
  ruleId: "rule-1",
  systemType: SystemType.NEWSLETTER,
  messageId: "message-2",
  threadId: "thread-2",
  emailAccountId: "email-account-1",
  logger,
};

const earlierRemoval = { id: "feedback-1" } as Awaited<
  ReturnType<typeof prisma.classificationFeedback.findFirst>
>;

describe("recordLabelRemovalLearning", () => {
  afterEach(() => {
    vi.useRealTimers();
  });
  beforeEach(() => {
    vi.clearAllMocks();
    prisma.classificationFeedback.count.mockResolvedValue(1);
    prisma.classificationFeedback.findFirst.mockResolvedValue(null);
    prisma.classificationFeedback.findMany.mockResolvedValue([]);
  });

  it("skips when sender is missing", async () => {
    await recordLabelRemovalLearning({ ...removal, sender: null });

    expect(saveClassificationFeedback).not.toHaveBeenCalled();
    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("skips conversation-status rules entirely", async () => {
    await recordLabelRemovalLearning({
      ...removal,
      systemType: SystemType.TO_REPLY,
    });

    expect(saveClassificationFeedback).not.toHaveBeenCalled();
    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("records feedback without an exclusion for custom rules", async () => {
    prisma.classificationFeedback.findFirst.mockResolvedValue(earlierRemoval);

    await recordLabelRemovalLearning({ ...removal, systemType: null });

    expect(removeAiLearnedPattern).toHaveBeenCalledWith({
      emailAccountId: removal.emailAccountId,
      from: removal.sender,
      ruleId: removal.ruleId,
    });

    expect(saveClassificationFeedback).toHaveBeenCalledWith(
      expect.objectContaining({
        ruleId: "rule-1",
        messageId: "message-2",
        eventType: ClassificationFeedbackEventType.LABEL_REMOVED,
      }),
    );
    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("keeps shared mailbox sweeps and repeated corrections in review", async () => {
    prisma.classificationFeedback.findFirst.mockResolvedValue(earlierRemoval);
    for (let i = 0; i < 12; i++)
      await recordLabelRemovalLearning({
        ...removal,
        systemType: null,
        threadId: String(i),
        messageId: String(i),
        filingCorrected: true,
        reviewOnly: true,
      });
    expect(saveClassificationFeedback).toHaveBeenCalledTimes(12);
    expect(removeAiLearnedPattern).not.toHaveBeenCalled();
    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });
  it("learns an exclusion for a custom rule whose filing was put back in the Inbox twice", async () => {
    prisma.classificationFeedback.findFirst.mockResolvedValue(earlierRemoval);

    await recordLabelRemovalLearning({
      ...removal,
      systemType: null,
      filingCorrected: true,
    });

    expect(saveClassificationFeedback).toHaveBeenCalledTimes(1);
    expect(saveLearnedPattern).toHaveBeenCalledWith(
      expect.objectContaining({
        from: "Sender@example.com",
        ruleId: "rule-1",
        exclude: true,
        reason: "Filing corrected",
        source: GroupItemSource.LABEL_REMOVED,
      }),
    );
    expect(prisma.classificationFeedback.findFirst).toHaveBeenCalledWith(
      expect.objectContaining({
        where: expect.objectContaining({
          threadId: { not: removal.threadId },
        }),
      }),
    );
  });

  it("records a custom rule's first return to the Inbox as feedback only", async () => {
    await recordLabelRemovalLearning({
      ...removal,
      systemType: null,
      filingCorrected: true,
    });

    expect(saveClassificationFeedback).toHaveBeenCalledTimes(1);
    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("does not learn from a custom rule's returns to the Inbox during a sweep", async () => {
    prisma.classificationFeedback.findFirst.mockResolvedValue(earlierRemoval);
    prisma.classificationFeedback.count.mockResolvedValue(
      BULK_LABEL_REMOVAL_THRESHOLD,
    );

    await recordLabelRemovalLearning({
      ...removal,
      systemType: null,
      filingCorrected: true,
    });

    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("still never learns from conversation-status rules returned to the Inbox", async () => {
    prisma.classificationFeedback.findFirst.mockResolvedValue(earlierRemoval);

    await recordLabelRemovalLearning({
      ...removal,
      systemType: SystemType.TO_REPLY,
      filingCorrected: true,
    });

    expect(saveClassificationFeedback).not.toHaveBeenCalled();
    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("removes a custom rule's inferred pattern even when saving feedback fails", async () => {
    const error = new Error("Feedback unavailable");
    vi.mocked(saveClassificationFeedback).mockRejectedValueOnce(error);

    await expect(
      recordLabelRemovalLearning({ ...removal, systemType: null }),
    ).rejects.toThrow(error);

    expect(removeAiLearnedPattern).toHaveBeenCalledWith({
      emailAccountId: removal.emailAccountId,
      from: removal.sender,
      ruleId: removal.ruleId,
    });
    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("records the first removal from a sender as feedback only", async () => {
    await recordLabelRemovalLearning(removal);

    expect(saveClassificationFeedback).toHaveBeenCalledTimes(1);
    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("learns an exclusion once the sender was removed on a separate occasion", async () => {
    vi.useFakeTimers({ toFake: ["Date"] });
    vi.setSystemTime(new Date("2026-01-01T12:00:00Z"));
    const windowStart = new Date("2026-01-01T11:45:00Z");
    prisma.classificationFeedback.findFirst.mockResolvedValue(earlierRemoval);

    await recordLabelRemovalLearning(removal);

    expect(prisma.classificationFeedback.count).toHaveBeenCalledWith(
      expect.objectContaining({
        where: expect.objectContaining({
          createdAt: {
            gte: windowStart,
            lte: new Date("2026-01-01T12:15:00Z"),
          },
        }),
      }),
    );
    expect(prisma.classificationFeedback.findFirst).toHaveBeenCalledWith(
      expect.objectContaining({
        where: expect.objectContaining({
          emailAccountId: "email-account-1",
          ruleId: "rule-1",
          sender: "sender@example.com",
          eventType: ClassificationFeedbackEventType.LABEL_REMOVED,
          messageId: { not: "message-2" },
          createdAt: { lt: windowStart },
        }),
      }),
    );
    expect(saveLearnedPattern).toHaveBeenCalledWith({
      emailAccountId: "email-account-1",
      from: "Sender@example.com",
      ruleId: "rule-1",
      exclude: true,
      logger,
      messageId: "message-2",
      threadId: "thread-2",
      reason: "Label removed",
      source: GroupItemSource.LABEL_REMOVED,
    });
  });

  it("does not turn same-occasion removals into an exclusion on a delayed retry", async () => {
    vi.useFakeTimers({ toFake: ["Date"] });
    vi.setSystemTime(new Date("2026-01-01T12:30:00Z"));
    const firstRemovalAt = new Date("2026-01-01T11:55:00Z");
    firstFeedback.mockImplementation(async (args) => {
      const cutoff = (args?.where?.createdAt as { lt: Date }).lt;
      return firstRemovalAt < cutoff ? earlierRemoval : null;
    });

    await recordLabelRemovalLearning(removal);

    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("retries exclusion learning after feedback was saved but learning failed", async () => {
    prisma.classificationFeedback.findFirst.mockResolvedValue(earlierRemoval);
    vi.mocked(saveLearnedPattern).mockRejectedValueOnce(
      new Error("Learning unavailable"),
    );

    await expect(recordLabelRemovalLearning(removal)).rejects.toThrow(
      "Learning unavailable",
    );
    await recordLabelRemovalLearning(removal);

    expect(saveLearnedPattern).toHaveBeenCalledTimes(2);
  });

  it("records feedback but does not learn when the removal is flagged as bulk", async () => {
    prisma.classificationFeedback.findFirst.mockResolvedValue(earlierRemoval);

    await recordLabelRemovalLearning({ ...removal, isBulkRemoval: true });

    expect(saveClassificationFeedback).toHaveBeenCalledTimes(1);
    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("includes sweep feedback saved by concurrent handlers after this removal", async () => {
    const laterRemovalAt = new Date("2026-01-01T12:00:01Z");
    prisma.classificationFeedback.findFirst.mockResolvedValue(earlierRemoval);
    countFeedback.mockImplementation(async (args) => {
      const bounds = args?.where?.createdAt as { gte: Date; lte?: Date };
      return bounds.lte && laterRemovalAt > bounds.lte
        ? 1
        : BULK_LABEL_REMOVAL_THRESHOLD;
    });

    await recordLabelRemovalLearning(removal);

    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("does not learn when recent removals for the rule look like a sweep", async () => {
    prisma.classificationFeedback.count.mockResolvedValue(
      BULK_LABEL_REMOVAL_THRESHOLD,
    );
    prisma.classificationFeedback.findFirst.mockResolvedValue(earlierRemoval);

    await recordLabelRemovalLearning(removal);

    expect(saveClassificationFeedback).toHaveBeenCalledTimes(1);
    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("retracts an exclusion learned before a split sweep reached its threshold", async () => {
    let learned = false;
    let count = 1;
    prisma.classificationFeedback.findFirst.mockResolvedValue(earlierRemoval);
    countFeedback.mockImplementation(async () => count);
    prisma.classificationFeedback.findMany.mockResolvedValue([
      { messageId: removal.messageId },
    ] as never);
    vi.mocked(saveLearnedPattern).mockImplementation(async () => {
      learned = true;
    });
    deletePatterns.mockImplementation(async () => {
      learned = false;
      return { count: 1 };
    });

    await recordLabelRemovalLearning(removal);
    expect(learned).toBe(true);
    count = BULK_LABEL_REMOVAL_THRESHOLD;
    await recordLabelRemovalLearning({ ...removal, messageId: "sweep-last" });

    expect(learned).toBe(false);
  });

  it("reconciles an early save that completes after another handler detects a sweep", async () => {
    let learned = false;
    let count = 1;
    let releaseSave!: () => void;
    let markSaveStarted!: () => void;
    const saveStarted = new Promise<void>((resolve) => {
      markSaveStarted = resolve;
    });
    const heldSave = new Promise<void>((resolve) => {
      releaseSave = resolve;
    });
    prisma.classificationFeedback.findFirst.mockResolvedValue(earlierRemoval);
    countFeedback.mockImplementation(async () => count);
    prisma.classificationFeedback.findMany.mockResolvedValue([
      { messageId: removal.messageId },
    ] as never);
    vi.mocked(saveLearnedPattern).mockImplementation(async () => {
      markSaveStarted();
      await heldSave;
      learned = true;
    });
    deletePatterns.mockImplementation(async () => {
      learned = false;
      return { count: 1 };
    });

    const earlyHandler = recordLabelRemovalLearning(removal);
    await saveStarted;
    count = BULK_LABEL_REMOVAL_THRESHOLD;
    await recordLabelRemovalLearning({ ...removal, messageId: "sweep-last" });
    releaseSave();
    await earlyHandler;

    expect(learned).toBe(false);
  });

  it("reconciles explicit bulk corrections with account, rule, provenance and time bounds", async () => {
    prisma.classificationFeedback.findMany.mockResolvedValue([
      { messageId: removal.messageId },
    ] as never);
    prisma.groupItem.deleteMany.mockResolvedValue({ count: 1 });

    await recordLabelRemovalLearning({ ...removal, isBulkRemoval: true });

    expect(prisma.groupItem.deleteMany).toHaveBeenCalledWith({
      where: {
        group: {
          emailAccountId: removal.emailAccountId,
          rule: { is: { id: removal.ruleId } },
        },
        source: GroupItemSource.LABEL_REMOVED,
        type: "FROM",
        exclude: true,
        messageId: { in: [removal.messageId] },
        createdAt: { gte: new Date("2026-01-01T11:45:00Z") },
      },
    });
    expect(saveLearnedPattern).not.toHaveBeenCalled();
  });

  it("retracts a causative exclusion whose save finishes beyond the sweep window", async () => {
    const lateSaveAt = new Date("2026-01-01T12:30:00Z");
    let count = 1;
    let learned = false;
    prisma.classificationFeedback.findFirst.mockResolvedValue(earlierRemoval);
    countFeedback.mockImplementation(async () => count);
    prisma.classificationFeedback.findMany.mockResolvedValue([
      { messageId: removal.messageId },
    ] as never);
    vi.mocked(saveLearnedPattern).mockImplementation(async () => {
      count = BULK_LABEL_REMOVAL_THRESHOLD;
      learned = true;
    });
    deletePatterns.mockImplementation(async (args) => {
      const bounds = args?.where?.createdAt as { gte: Date; lte?: Date };
      if (
        lateSaveAt >= bounds.gte &&
        (!bounds.lte || lateSaveAt <= bounds.lte)
      ) {
        learned = false;
      }
      return { count: learned ? 0 : 1 };
    });

    await recordLabelRemovalLearning(removal);

    expect(learned).toBe(false);
  });

  it("does not count unrelated future corrections when retrying valid old learning", async () => {
    const laterUnrelatedAt = new Date("2026-01-02T12:00:00Z");
    prisma.classificationFeedback.findFirst.mockResolvedValue(earlierRemoval);
    countFeedback.mockImplementation(async (args) => {
      const bounds = args?.where?.createdAt as { gte: Date; lte?: Date };
      return bounds.lte && laterUnrelatedAt > bounds.lte
        ? 1
        : BULK_LABEL_REMOVAL_THRESHOLD;
    });
    vi.mocked(saveLearnedPattern).mockResolvedValue(undefined);

    await recordLabelRemovalLearning(removal);

    expect(saveLearnedPattern).toHaveBeenCalledTimes(1);
    expect(prisma.groupItem.deleteMany).not.toHaveBeenCalled();
  });
});

describe("getBulkRemovedLabelIds", () => {
  it("flags only labels removed from many messages in one history page", () => {
    const labelsRemoved = [
      ...Array.from({ length: BULK_LABEL_REMOVAL_THRESHOLD }, (_, i) => ({
        message: { id: `message-${i}` },
        labelIds: ["label-bulk", i === 0 ? "label-single" : "INBOX"],
      })),
      { labelIds: ["label-few"] },
      { labelIds: ["label-few"] },
    ];

    const bulk = getBulkRemovedLabelIds(labelsRemoved);

    expect(bulk.has("label-bulk")).toBe(true);
    expect(bulk.has("label-few")).toBe(false);
    expect(bulk.has("label-single")).toBe(false);
  });

  it("does not treat repeated history entries for one message as a bulk cleanup", () => {
    const removals = Array.from(
      { length: BULK_LABEL_REMOVAL_THRESHOLD },
      () => ({
        message: { id: "message-1", threadId: "thread-1" },
        labelIds: ["label-1", "label-1"],
      }),
    );

    expect(getBulkRemovedLabelIds(removals).size).toBe(0);
  });

  it("ignores entries without label ids", () => {
    expect(getBulkRemovedLabelIds([{ labelIds: null }, {}]).size).toBe(0);
  });
});
