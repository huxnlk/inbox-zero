import { extractEmailAddress } from "@/utils/email";

/**
 * Address replies to a forwarded message should go to. A forward is sent from
 * the connected mailbox, so without a Reply-To the original requester is only
 * visible inside the quoted body. Prefer the sender's own Reply-To, then From.
 */
export function getOriginalRequesterAddress(headers: {
  from?: string;
  "reply-to"?: string;
}): string | undefined {
  const replyTo = extractEmailAddress(headers["reply-to"] ?? "");
  if (replyTo) return replyTo;
  return extractEmailAddress(headers.from ?? "") || undefined;
}
