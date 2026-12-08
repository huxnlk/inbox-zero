import { redis } from "@/utils/redis";
import { createScopedLogger } from "@/utils/logger";
import {
  acquireOwnedLock,
  clearOwnedLock,
  markOwnedLockProcessed,
} from "@/utils/redis/owned-lock";

const MESSAGE_PROCESSING_TTL_SECONDS = 60 * 5;
const MESSAGE_PROCESSED_STATUS = "processed";

const OUTBOUND_PROCESSING_TTL_SECONDS = 60 * 30;
const OUTBOUND_PROCESSED_TTL_SECONDS = 60 * 60 * 24 * 30;
const OUTBOUND_PROCESSED_STATUS = "processed";

export async function withMessageProcessingLock(
  { userEmail, messageId }: { userEmail: string; messageId: string },
  fn: () => Promise<unknown>,
): Promise<{ skipped: false } | { skipped: true; completed: boolean }> {
  const key = `processing-message:${userEmail}:${messageId}`;
  const lockToken = await acquireOwnedLock({
    key,
    processingTtlSeconds: MESSAGE_PROCESSING_TTL_SECONDS,
  });
  if (!lockToken) {
    return {
      skipped: true,
      completed: (await redis.get(key)) === MESSAGE_PROCESSED_STATUS,
    };
  }

  try {
    await fn();
    // Retries must distinguish finished work from an active owner.
    await markOwnedLockProcessed({
      key,
      lockToken,
      processedStatus: MESSAGE_PROCESSED_STATUS,
      processedTtlSeconds: MESSAGE_PROCESSING_TTL_SECONDS,
    });
    return { skipped: false };
  } catch (error) {
    try {
      await clearOwnedLock({ key, lockToken });
    } catch (clearError) {
      createScopedLogger("message-processing").warn(
        "Failed to clear message processing lock",
        { error: clearError },
      );
    }
    throw error;
  }
}

type OutboundMessageKey = {
  emailAccountId: string;
  messageId: string;
  lockToken?: string;
};

export async function acquireOutboundMessageLock({
  emailAccountId,
  messageId,
}: OutboundMessageKey): Promise<string | null> {
  return acquireOwnedLock({
    key: getOutboundMessageKey({ emailAccountId, messageId }),
    processingTtlSeconds: OUTBOUND_PROCESSING_TTL_SECONDS,
  });
}

export async function isOutboundMessageProcessed(identity: OutboundMessageKey) {
  return (
    (await redis.get(getOutboundMessageKey(identity))) ===
    OUTBOUND_PROCESSED_STATUS
  );
}

export async function markOutboundMessageProcessed({
  emailAccountId,
  messageId,
  lockToken,
}: OutboundMessageKey): Promise<boolean> {
  return markOwnedLockProcessed({
    key: getOutboundMessageKey({ emailAccountId, messageId }),
    lockToken,
    processedStatus: OUTBOUND_PROCESSED_STATUS,
    processedTtlSeconds: OUTBOUND_PROCESSED_TTL_SECONDS,
  });
}

export async function clearOutboundMessageLock({
  emailAccountId,
  messageId,
  lockToken,
}: OutboundMessageKey): Promise<boolean> {
  return clearOwnedLock({
    key: getOutboundMessageKey({ emailAccountId, messageId }),
    lockToken,
  });
}

function getOutboundMessageKey({
  emailAccountId,
  messageId,
}: OutboundMessageKey) {
  return `reply-tracker:outbound-message:${emailAccountId}:${messageId}`;
}
