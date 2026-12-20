import { createHmac } from "node:crypto";
import type { Message } from "@microsoft/microsoft-graph-types";
import PostalMime from "postal-mime";

export const REQUESTER_ATTACHMENT_NAME = "aatuti-requester-v1.json";
export const REQUESTER_ATTACHMENT_TYPE =
  "application/vnd.aatuti.requester+json";
export const MAX_REQUESTER_MIME_BYTES = 22 * 1024 * 1024;
const MAX_REQUESTER_ENVELOPE_BYTES = 40 * 1024 * 1024;

export type RequesterRoute = {
  mailbox: string;
  destination: string;
  tenantId: string;
  allowedDomains: string[];
  keyId: string;
  secret: string;
};

export function getRequesterRoute(
  config: string | undefined,
  to: string[],
  cc: string[],
  bcc: string[],
): RequesterRoute | undefined {
  if (!config) return;
  const routes: RequesterRoute[] = JSON.parse(config);
  if (!Array.isArray(routes))
    throw new Error("Invalid requester route configuration");
  for (const route of routes) {
    if (
      !address(route.mailbox) ||
      !address(route.destination) ||
      !/^[a-f0-9-]{36}$/i.test(route.tenantId) ||
      !Array.isArray(route.allowedDomains) ||
      !route.allowedDomains.length ||
      route.allowedDomains.some((domain) => !/^[a-z0-9.-]+$/.test(domain)) ||
      !/^[a-zA-Z0-9_-]{1,64}$/.test(route.keyId) ||
      typeof route.secret !== "string" ||
      route.secret.length < 32
    )
      throw new Error("Invalid requester route configuration");
  }
  const targets = new Set(
    [...to, ...cc, ...bcc].map((v) => v.trim().toLowerCase()),
  );
  const matches = routes.filter((route) =>
    targets.has(route.destination.trim().toLowerCase()),
  );
  if (matches.length && (to.length !== 1 || cc.length || bcc.length))
    throw new Error("Requester route requires one exclusive recipient");
  if (matches.length > 1)
    throw new Error("Ambiguous requester route configuration");
  return matches[0];
}

export function verifiedMicrosoftRequester(
  message: Message,
  route: RequesterRoute,
): string | undefined {
  const from = address(message.from?.emailAddress?.address);
  const sender = address(message.sender?.emailAddress?.address);
  if (
    !from ||
    sender !== from ||
    !route.allowedDomains.includes(from.split("@")[1])
  )
    return;
  // Read only the provider-fetched original, never headers from a caller or Reply-To.
  const one = (name: string) => {
    const values = message.internetMessageHeaders?.filter(
      (h) => h.name?.toLowerCase() === name,
    );
    return values?.length === 1 ? values[0].value?.trim() : undefined;
  };
  if (one("x-ms-exchange-organization-authas")?.toLowerCase() !== "internal")
    return;
  if (
    one("x-ms-exchange-crosstenant-id")?.toLowerCase() !==
    route.tenantId.toLowerCase()
  )
    return;
  if (
    !/^[a-z0-9.-]+\.prod\.outlook\.com$/i.test(
      one("x-ms-exchange-organization-authsource") ?? "",
    )
  )
    return;
  if (!message.internetMessageId || /[\r\n]/.test(message.internetMessageId))
    return;
  return from;
}

export async function createRequesterEnvelope({
  original,
  mime,
  route,
  mailbox,
  now = Date.now(),
}: {
  original: Message;
  mime: Buffer;
  route: RequesterRoute;
  mailbox: string;
  now?: number;
}): Promise<Buffer | undefined> {
  if (address(mailbox) !== route.mailbox) return;
  const requester = verifiedMicrosoftRequester(original, route);
  if (!requester) return;
  if (mime.length > MAX_REQUESTER_MIME_BYTES)
    throw new Error("Verified requester original exceeds the supported size");
  const parsed = await PostalMime.parse(mime);
  if (
    address(parsed.from?.address) !== requester ||
    parsed.messageId !== original.internetMessageId
  )
    return;
  const payload = Buffer.from(
    JSON.stringify({
      v: 1,
      kid: route.keyId,
      iat: Math.floor(now / 1000),
      forwarder: route.mailbox,
      recipient: route.destination,
      requester,
      source_id: original.internetMessageId,
      mime: mime.toString("base64"),
    }),
    "utf8",
  ).toString("base64");
  const signature = createHmac("sha256", route.secret)
    .update(`aatuti-forward-v1\n${payload}`)
    .digest("hex");
  const envelope = Buffer.from(JSON.stringify({ payload, signature }), "utf8");
  if (envelope.length > MAX_REQUESTER_ENVELOPE_BYTES)
    throw new Error("Verified requester envelope exceeds the supported size");
  return envelope;
}

function address(value: string | null | undefined): string | undefined {
  const normalized = value?.trim().toLowerCase();
  return normalized &&
    /^[a-z0-9.!#$%&'*+/=?^_`{|}~-]+@[a-z0-9.-]+$/.test(normalized)
    ? normalized
    : undefined;
}
