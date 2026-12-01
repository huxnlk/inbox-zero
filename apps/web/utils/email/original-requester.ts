import { extractEmailAddress } from "@/utils/email";

export type OriginalRequester =
  | {
      status: "verified-header";
      address: string;
      /** Where the identity came from. Only the top-level From header is accepted. */
      source: "from";
      /** True when the body contains a "Forwarded message" block. Informational only; never used as identity. */
      embeddedForwardInBody: boolean;
    }
  | {
      status: "ambiguous";
      reason:
        | "missing-from"
        | "malformed-from"
        | "multiple-from"
        | "reply-to-differs";
      embeddedForwardInBody: boolean;
    };

const EMBEDDED_FORWARD = /^-{2,}\s*Forwarded message\s*-{2,}$/im;

/**
 * Original requester of a message that the forward action is about to forward.
 *
 * Trust model: identity comes only from the top-level From header of the
 * message fetched by the existing forward route (the envelope the mail
 * provider recorded). Text inside the body ("Forwarded message" blocks, a
 * spoofed "From:" line) and X-Forwarded-* / Resent-* headers are sender
 * controlled and are never read as identity. If From is missing, malformed,
 * lists several addresses, or Reply-To points somewhere else, the result is
 * explicitly "ambiguous" and no Reply-To is set on the forward.
 */
export function getOriginalRequester(message: {
  headers: { from?: string; "reply-to"?: string };
  textPlain?: string;
}): OriginalRequester {
  const embeddedForwardInBody = EMBEDDED_FORWARD.test(message.textPlain ?? "");
  const rawFrom = message.headers.from?.trim() ?? "";
  if (!rawFrom) return { status: "ambiguous", reason: "missing-from", embeddedForwardInBody };

  if (rawFrom.includes(",") && /<[^>]+>[^<]*,[^<]*<[^>]+>/.test(rawFrom)) {
    return { status: "ambiguous", reason: "multiple-from", embeddedForwardInBody };
  }
  const address = extractEmailAddress(rawFrom);
  if (!address || !/^[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+$/.test(address)) {
    return { status: "ambiguous", reason: "malformed-from", embeddedForwardInBody };
  }

  const replyTo = message.headers["reply-to"]?.trim();
  if (replyTo && extractEmailAddress(replyTo).toLowerCase() !== address.toLowerCase()) {
    return { status: "ambiguous", reason: "reply-to-differs", embeddedForwardInBody };
  }

  return { status: "verified-header", address, source: "from", embeddedForwardInBody };
}

export function getOriginalRequesterAddress(
  message: Parameters<typeof getOriginalRequester>[0],
): string | undefined {
  const result = getOriginalRequester(message);
  return result.status === "verified-header" ? result.address : undefined;
}
