import { internalDateToDate } from "@/utils/date";
import { createEmailProvider } from "@/utils/email/provider";
import { extractEmailAddress } from "@/utils/email";
import { aiAnalyzeWritingStyle } from "@/utils/ai/knowledge/writing-style";
import { selectWritingStyleSampleMessages } from "@/utils/ai/knowledge/select-writing-style-samples";
import { isRuleGeneratedMessage } from "@/utils/ai/rule-generated-message";
import { getEmailForLLM } from "@/utils/get-email-from-message";
import {
  getWebhookEmailAccount,
  validateWebhookAccount,
} from "@/utils/webhook/validate-webhook-account";
import prisma from "@/utils/prisma";
import { redis } from "@/utils/redis";
import {
  acquireOwnedLock,
  clearOwnedLock,
  setCheckpointIfOwned,
} from "@/utils/redis/owned-lock";
import type { Logger } from "@/utils/logger";

export type SentWritingStyleState = {
  checkedAt: string;
  learnedAt?: string;
  status:
    | "learned"
    | "awaiting_samples"
    | "up_to_date"
    | "account_ineligible"
    | "no_profile";
  sampleMessageIds?: string[];
  sampleCount?: number;
  style?: string;
};

export const sentWritingStyleKey = (emailAccountId: string) =>
  `sent-writing-style:${emailAccountId}`;
const REFRESH_INTERVAL_MS = 24 * 60 * 60_000;
const MIN_NEW_SAMPLES = 5;

// Reuse the existing style analyzer; keep inferred style separate from explicit
// instructions and draft-edit memories. The existing durable account job retries failures.
export async function refreshSentWritingStyle(
  emailAccountId: string,
  logger: Logger,
) {
  const key = sentWritingStyleKey(emailAccountId);
  const recent = (state: SentWritingStyleState | null) =>
    state?.checkedAt &&
    Date.now() - Date.parse(state.checkedAt) < REFRESH_INTERVAL_MS;
  if (recent(await redis.get<SentWritingStyleState>(key))) return;
  const lockKey = `${key}:lock`;
  const lockToken = await acquireOwnedLock({
    key: lockKey,
    processingTtlSeconds: 300,
  });
  if (!lockToken) throw new Error("Sent style refresh is active; retry later");
  try {
    const previous = await redis.get<SentWritingStyleState>(key);
    if (recent(previous)) return;
    const save = (state: Omit<SentWritingStyleState, "checkedAt">) =>
      setCheckpointIfOwned({
        key,
        lockKey,
        lockToken,
        value: { ...state, checkedAt: new Date().toISOString() },
      });
    const emailAccount = await getWebhookEmailAccount(
      { id: emailAccountId },
      logger,
    );
    // Eligibility is checked before fetching any Sent bodies, including on retries.
    const validation = await validateWebhookAccount(emailAccount, logger);
    if (!validation.success || !emailAccount) {
      await save({ ...previous, status: "account_ineligible" });
      return;
    }
    const profile = await prisma.emailAccount.findUnique({
      where: { id: emailAccountId },
      select: { writingStyle: true },
    });
    if (!profile?.writingStyle?.trim()) {
      await save({ ...previous, status: "no_profile" });
      return;
    }
    const provider = await createEmailProvider({
      emailAccountId,
      provider: emailAccount.account.provider,
      logger,
    });
    const sent = await provider.getSentMessages(60);
    const samples = [];
    for (const message of selectWritingStyleSampleMessages(sent)) {
      const sentAt = internalDateToDate(message.internalDate, {
        fallbackToNow: false,
      }).getTime();
      if (
        !Number.isFinite(sentAt) ||
        sentAt < Date.now() - 90 * 24 * 60 * 60_000 ||
        sentAt > Date.now()
      )
        continue;
      if (message.headers["list-unsubscribe"]) continue;
      if (
        extractEmailAddress(message.headers.from).toLowerCase() !==
        emailAccount.email.toLowerCase()
      )
        continue;
      if (
        await isRuleGeneratedMessage({
          emailAccountId,
          messageId: message.id,
          threadId: message.threadId,
        })
      )
        continue;
      const sample = getEmailForLLM(message, {
        extractReply: true,
        removeForwarded: true,
        stripSignature: true,
      });
      if (!sample.content.trim()) continue;
      samples.push(sample);
      if (samples.length === 20) break;
    }
    const previousIds = new Set(previous?.sampleMessageIds ?? []);
    const newSamples = samples.filter((sample) => !previousIds.has(sample.id));
    if (
      samples.length < MIN_NEW_SAMPLES ||
      newSamples.length < MIN_NEW_SAMPLES
    ) {
      await save({
        ...previous,
        status:
          samples.length < MIN_NEW_SAMPLES ? "awaiting_samples" : "up_to_date",
        sampleCount: samples.length,
      });
      return;
    }
    const analysis = await aiAnalyzeWritingStyle({
      emails: samples,
      emailAccount,
    });
    if (!analysis)
      throw new Error("Sent writing-style analysis returned no result");
    // Store style characteristics only; quoted examples and business facts are not a style memory.
    const style = [
      `Typical length: ${analysis.typicalLength}`,
      `Formality: ${analysis.formality}`,
      `Greeting: ${analysis.commonGreeting}`,
      ...analysis.notableTraits.map((trait) => `- ${trait}`),
    ]
      .join("\n")
      .slice(0, 1500);
    await save({
      status: "learned",
      learnedAt: new Date().toISOString(),
      sampleMessageIds: samples.map((sample) => sample.id),
      sampleCount: samples.length,
      style,
    });
  } finally {
    await clearOwnedLock({ key: lockKey, lockToken });
  }
}

export async function getObservedSentWritingStyle(emailAccountId: string) {
  const state = await redis.get<SentWritingStyleState>(
    sentWritingStyleKey(emailAccountId),
  );
  return state?.status !== "account_ineligible" &&
    state?.status !== "no_profile" &&
    typeof state?.style === "string"
    ? state.style
    : null;
}
