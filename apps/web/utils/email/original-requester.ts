import { extractEmailAddress } from "@/utils/email";

/**
 * Reply-To for a forward. A forward is sent from the connected mailbox, so
 * without this the original sender is only visible in the quoted body.
 * Uses the message's own Reply-To when it has one, otherwise its From.
 *
 * This is transport routing only. Headers are unauthenticated metadata and
 * this is not identity verification. Returns undefined when neither header
 * holds an address, in which case no Reply-To is set.
 */
export function getForwardReplyTo(headers: {
  from?: string;
  "reply-to"?: string;
}): string | undefined {
  const replyTo = extractEmailAddress(headers["reply-to"] ?? "");
  if (replyTo) return replyTo;
  return extractEmailAddress(headers.from ?? "") || undefined;
}
