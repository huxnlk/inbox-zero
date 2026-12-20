import { decodeJwt } from "jose";
import type { Item, Decision } from "./mailbox-review";

// Display only. Graph has already authenticated this token and matched /me.
// Never authorize an operation from decoded claims or a cached scope string.
export function activePermissions(
  token: string,
  objectId: string,
  now: number,
) {
  try {
    const { oid, scp, exp } = decodeJwt(token);
    if (
      oid !== objectId ||
      typeof exp !== "number" ||
      exp * 1000 <= now ||
      typeof scp !== "string"
    )
      return null;
    const granted = new Set(scp.toLowerCase().split(/\s+/));
    return {
      readWrite: granted.has("mail.readwrite"),
      send: granted.has("mail.send"),
    };
  } catch {
    return null;
  }
}

export function needsRenewal(expiry: number | undefined, now: number) {
  return !expiry || !Number.isFinite(expiry) || expiry - now <= 3_600_000;
}

type Tracker = {
  threadId: string;
  messageId: string;
  type: "AWAITING" | "NEEDS_ACTION" | "NEEDS_REPLY";
  sentAt: Date;
};
export function followUps(
  items: Item[],
  decisions: Decision[],
  trackers: Tracker[],
  now: number,
  account: string,
) {
  const automatic = new Set(decisions.flatMap((d) => d.sent));
  const latest = new Map<string, Item>();
  const open = new Map<
    string,
    {
      id: string;
      thread: string;
      at: number;
      kind: Tracker["type"] | "REVIEW";
      due?: number;
    }
  >();
  for (const m of items) {
    if (m.folder === "discarded" || automatic.has(m.id)) continue;
    if (m.at > (latest.get(m.thread)?.at ?? -1)) latest.set(m.thread, m);
    if (m.flag || m.respond)
      open.set(m.id, {
        id: m.id,
        thread: m.thread,
        at: m.at,
        kind: "NEEDS_ACTION",
        due: m.due,
      });
  }
  for (const t of trackers) {
    const newer = latest.get(t.threadId);
    if (
      t.type !== "NEEDS_ACTION" &&
      newer &&
      newer.at > t.sentAt.getTime() &&
      (newer.folder === "sent") !== (t.type === "AWAITING")
    )
      continue;
    if (!open.has(t.messageId))
      open.set(t.messageId, {
        id: t.messageId,
        thread: t.threadId,
        at: t.sentAt.getTime(),
        kind: t.type,
      });
  }
  for (const m of latest.values()) {
    if (
      m.folder !== "inbox" ||
      !m.direct ||
      m.sender === account ||
      now - m.at < 86_400_000 ||
      open.has(m.id)
    )
      continue;
    open.set(m.id, { id: m.id, thread: m.thread, at: m.at, kind: "REVIEW" });
  }
  return [...open.values()].sort(
    (a, b) =>
      (a.due ?? Number.POSITIVE_INFINITY) -
        (b.due ?? Number.POSITIVE_INFINITY) || a.at - b.at,
  );
}
