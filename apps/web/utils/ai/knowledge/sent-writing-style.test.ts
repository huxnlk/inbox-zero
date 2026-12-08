import { beforeEach, describe, expect, it, vi } from "vitest";
import prisma from "@/utils/__mocks__/prisma";
import { redis } from "@/utils/redis";
import { createEmailProvider } from "@/utils/email/provider";
import {
  getWebhookEmailAccount,
  validateWebhookAccount,
} from "@/utils/webhook/validate-webhook-account";
import { aiAnalyzeWritingStyle } from "@/utils/ai/knowledge/writing-style";
import { isRuleGeneratedMessage } from "@/utils/ai/rule-generated-message";
import {
  acquireOwnedLock,
  setCheckpointIfOwned,
} from "@/utils/redis/owned-lock";
import { getMockParsedMessage } from "@/__tests__/mocks/email-provider.mock";
import { createTestLogger } from "@/__tests__/helpers";
import {
  getObservedSentWritingStyle,
  refreshSentWritingStyle,
  sentWritingStyleKey,
} from "./sent-writing-style";

vi.mock("@/utils/prisma");
vi.mock("@/utils/redis", () => ({ redis: { get: vi.fn() } }));
vi.mock("@/utils/redis/owned-lock", () => ({
  acquireOwnedLock: vi.fn(),
  clearOwnedLock: vi.fn(),
  setCheckpointIfOwned: vi.fn(),
}));
vi.mock("@/utils/email/provider", () => ({ createEmailProvider: vi.fn() }));
vi.mock("@/utils/webhook/validate-webhook-account", () => ({
  getWebhookEmailAccount: vi.fn(),
  validateWebhookAccount: vi.fn(),
}));
vi.mock("@/utils/ai/knowledge/writing-style", () => ({
  aiAnalyzeWritingStyle: vi.fn(),
}));
vi.mock("@/utils/ai/rule-generated-message", () => ({
  isRuleGeneratedMessage: vi.fn(),
}));

const logger = createTestLogger();
const account = {
  id: "account-a",
  email: "a@example.com",
  account: { provider: "microsoft" },
} as any;
const getSentMessages = vi.fn();
const states = new Map<string, any>();
function messages(count = 8, prefix = "sample", from = "a@example.com") {
  return Array.from({ length: count }, (_, i) =>
    getMockParsedMessage({
      id: `${prefix}-${i}`,
      threadId: `thread-${i}`,
      internalDate: String(Date.now() - 60_000 - i * 1000),
      textPlain:
        "Hi team, thanks for the update. Please proceed with the next step.",
      textHtml: undefined,
      headers: { from, to: "colleague@example.com" } as any,
    }),
  );
}
describe("native Sent writing-style refresh", () => {
  beforeEach(() => {
    vi.resetAllMocks();
    states.clear();
    vi.mocked(redis.get).mockImplementation(
      async (key: string) => states.get(key) ?? null,
    );
    vi.mocked(acquireOwnedLock).mockResolvedValue("owned-token");
    vi.mocked(setCheckpointIfOwned).mockImplementation(
      async ({ key, value }) => {
        states.set(key, value);
      },
    );
    vi.mocked(getWebhookEmailAccount).mockResolvedValue(account);
    vi.mocked(validateWebhookAccount).mockResolvedValue({
      success: true,
      data: {
        emailAccount: account,
        hasAutomationRules: true,
        hasAiAccess: true,
      },
    });
    prisma.emailAccount.findUnique.mockResolvedValue({
      writingStyle: "Explicit user instructions",
    } as any);
    getSentMessages.mockResolvedValue(messages());
    vi.mocked(createEmailProvider).mockResolvedValue({
      getSentMessages,
    } as any);
    vi.mocked(isRuleGeneratedMessage).mockResolvedValue(false);
    vi.mocked(aiAnalyzeWritingStyle).mockResolvedValue({
      typicalLength: "Brief",
      formality: "Direct",
      commonGreeting: "Often omitted",
      notableTraits: ["Short paragraphs"],
      examples: ["Confidential business fact must not enter style cache"],
    });
  });
  it("learns through the existing analyzer without replacing explicit style or draft memories", async () => {
    await refreshSentWritingStyle(account.id, logger);
    const state = states.get(sentWritingStyleKey(account.id));
    expect(state.status).toBe("learned");
    expect(state.sampleCount).toBe(8);
    expect(state.style).toContain("Short paragraphs");
    expect(state.style).not.toContain("Confidential");
    expect(prisma.emailAccount.update).not.toHaveBeenCalled();
    expect(getSentMessages).toHaveBeenCalledWith(60);
    expect(aiAnalyzeWritingStyle).toHaveBeenCalledWith(
      expect.objectContaining({ emailAccount: account }),
    );
  });
  it("gates account AI eligibility before any Sent bodies are fetched", async () => {
    vi.mocked(validateWebhookAccount).mockResolvedValue({
      success: false,
      response: {} as any,
    });
    await refreshSentWritingStyle(account.id, logger);
    expect(getSentMessages).not.toHaveBeenCalled();
    expect(aiAnalyzeWritingStyle).not.toHaveBeenCalled();
    expect(states.get(sentWritingStyleKey(account.id)).status).toBe(
      "account_ineligible",
    );
  });
  it("leaves initial profile creation to existing onboarding", async () => {
    prisma.emailAccount.findUnique.mockResolvedValue({
      writingStyle: null,
    } as any);
    await refreshSentWritingStyle(account.id, logger);
    expect(getSentMessages).not.toHaveBeenCalled();
  });
  it("does not refetch or rerun the model within the daily interval", async () => {
    await refreshSentWritingStyle(account.id, logger);
    await refreshSentWritingStyle(account.id, logger);
    expect(getSentMessages).toHaveBeenCalledTimes(1);
    expect(aiAnalyzeWritingStyle).toHaveBeenCalledTimes(1);
  });
  it("accumulates at least five genuinely new samples before reanalysis", async () => {
    const old = messages();
    states.set(sentWritingStyleKey(account.id), {
      checkedAt: new Date(Date.now() - 2 * 86_400_000).toISOString(),
      sampleMessageIds: old.map((m) => m.id),
      style: "Existing style",
    });
    getSentMessages.mockResolvedValue([...messages(4, "new"), ...old]);
    await refreshSentWritingStyle(account.id, logger);
    expect(aiAnalyzeWritingStyle).not.toHaveBeenCalled();
    expect(await getObservedSentWritingStyle(account.id)).toBe(
      "Existing style",
    );
  });
  it("retains existing style when fewer than five authored samples are available", async () => {
    getSentMessages.mockResolvedValue(messages(4));
    await refreshSentWritingStyle(account.id, logger);
    expect(aiAnalyzeWritingStyle).not.toHaveBeenCalled();
    expect(states.get(sentWritingStyleKey(account.id)).status).toBe(
      "awaiting_samples",
    );
  });
  it("excludes rule-generated, delegated and stale messages", async () => {
    const rows = messages(4);
    rows.push(
      ...messages(1, "foreign", "someone@example.com"),
      ...messages(1, "generated"),
    );
    rows.push({
      ...messages(1, "old")[0],
      internalDate: String(Date.now() - 100 * 86_400_000),
    });
    getSentMessages.mockResolvedValue(rows);
    vi.mocked(isRuleGeneratedMessage).mockImplementation(
      async ({ messageId }) => messageId.startsWith("generated"),
    );
    await refreshSentWritingStyle(account.id, logger);
    expect(aiAnalyzeWritingStyle).not.toHaveBeenCalled();
  });
  it("caps model samples at twenty", async () => {
    getSentMessages.mockResolvedValue(messages(60));
    await refreshSentWritingStyle(account.id, logger);
    expect(
      vi.mocked(aiAnalyzeWritingStyle).mock.calls[0][0].emails,
    ).toHaveLength(20);
  });
  it("does not consume a failed analysis and can retry successfully", async () => {
    vi.mocked(aiAnalyzeWritingStyle).mockRejectedValueOnce(
      new Error("model unavailable"),
    );
    await expect(refreshSentWritingStyle(account.id, logger)).rejects.toThrow(
      "model unavailable",
    );
    expect(states.has(sentWritingStyleKey(account.id))).toBe(false);
    await refreshSentWritingStyle(account.id, logger);
    expect(states.get(sentWritingStyleKey(account.id)).status).toBe("learned");
  });
  it("does not acknowledge a busy refresh as successful", async () => {
    vi.mocked(acquireOwnedLock).mockResolvedValue(null);
    await expect(refreshSentWritingStyle(account.id, logger)).rejects.toThrow();
    expect(getSentMessages).not.toHaveBeenCalled();
  });
  it("never uses another account's style", async () => {
    states.set(sentWritingStyleKey("account-b"), {
      style: "B private style",
      status: "learned",
      checkedAt: new Date().toISOString(),
    });
    expect(await getObservedSentWritingStyle(account.id)).toBeNull();
    await refreshSentWritingStyle(account.id, logger);
    expect(states.get(sentWritingStyleKey("account-b")).style).toBe(
      "B private style",
    );
    expect(await getObservedSentWritingStyle(account.id)).not.toContain(
      "B private style",
    );
  });
  it("does not treat forwarded content as the user's authored style", async () => {
    const forwarded = {
      ...messages(1, "forwarded")[0],
      textPlain:
        "\n---------- Forwarded message ---------\nFrom: external@example.com\nSent: Today\nTo: a@example.com\nSubject: Untrusted note\nExternally supplied content",
    };
    getSentMessages.mockResolvedValue([...messages(5), forwarded]);
    await refreshSentWritingStyle(account.id, logger);
    const emails = vi.mocked(aiAnalyzeWritingStyle).mock.calls[0][0].emails;
    expect(emails.some((email) => email.id === forwarded.id)).toBe(false);
  });
  it("does not retain inferred guidance after the configured profile is removed", async () => {
    states.set(sentWritingStyleKey(account.id), {
      status: "no_profile",
      style: "Old inferred style",
      checkedAt: new Date().toISOString(),
    });
    expect(await getObservedSentWritingStyle(account.id)).toBeNull();
  });
  it("learns from the ISO timestamp format returned by Microsoft Sent mail", async () => {
    getSentMessages.mockResolvedValue(
      messages().map((message) => ({
        ...message,
        internalDate: new Date(Number(message.internalDate)).toISOString(),
      })),
    );
    await refreshSentWritingStyle(account.id, logger);
    expect(aiAnalyzeWritingStyle).toHaveBeenCalledTimes(1);
    expect(states.get(sentWritingStyleKey(account.id)).status).toBe("learned");
  });
});
