// One mailbox per invocation. All results are review candidates, never commands.
export type Item = {
  id: string;
  thread: string;
  internet: string;
  at: number;
  folder: "inbox" | "sent" | "other" | "discarded";
  direct: boolean;
  read: boolean;
  flag: boolean;
  important: boolean;
  respond: boolean;
  attached: boolean;
  sender?: string;
  folderId?: string;
  recipient?: string;
  due?: number;
};
export type Decision = {
  message: string;
  thread: string;
  at: number;
  kind:
    | "retain"
    | "move"
    | "priority"
    | "forward"
    | "failed"
    | "error"
    | "pending";
  sent: string[];
  destination?: string;
  targetFolder?: string;
};
export type Correction = {
  rule: string;
  sender: string;
  thread: string;
  message: string;
  at: number;
};
export type Receipt = {
  account: string;
  destination: string;
  original: string;
  outer: string;
  verified: boolean;
};
const day = 86_400_000;

function proposals(corrections: Correction[], now: number) {
  const groups = new Map<string, Correction[]>();
  for (const event of corrections) {
    if (
      !event.rule ||
      !event.sender ||
      !event.thread ||
      !event.message ||
      !(event.at <= now && event.at >= now - 90 * day)
    )
      continue;
    const list = groups.get(event.rule) ?? [];
    list.push(event);
    groups.set(event.rule, list);
  }
  const result = [];
  for (const [rule, events] of groups) {
    events.sort((a, b) => a.at - b.at);
    // Treat connected bursts as one review session, including across midnight.
    let start = 0;
    const prior = new Map<string, Correction[]>();
    const proposed = new Set<string>();
    while (start < events.length) {
      let end = start + 1;
      while (
        end < events.length &&
        events[end].at - events[end - 1].at <= 30 * 60_000
      )
        end++;
      const batch = events.slice(start, end);
      if (batch.length < 10) {
        for (const e of batch) {
          const history = prior.get(e.sender) ?? [];
          const earlier = history.find(
            (x) =>
              x.thread !== e.thread &&
              x.message !== e.message &&
              e.at - x.at >= day,
          );
          if (earlier && !proposed.has(e.sender)) {
            result.push({
              rule,
              first: earlier.message,
              second: e.message,
              reviewAfter: e.at + 30 * day,
            });
            proposed.add(e.sender);
          }
        }
        for (const e of batch) {
          const history = prior.get(e.sender) ?? [];
          history.push(e);
          prior.set(e.sender, history);
        }
      }
      start = end;
    }
  }
  return result;
}

export function review({
  account,
  now,
  start,
  items,
  decisions,
  corrections,
  receipts,
}: {
  account: string;
  now: number;
  start: number;
  items: Item[];
  decisions: Decision[];
  corrections: Correction[];
  receipts: Receipt[];
}) {
  if (
    !account ||
    !Number.isFinite(now) ||
    !Number.isFinite(start) ||
    start >= now
  )
    throw new Error("Invalid scope");
  const byId = new Map<string, Item>();
  for (const m of items) {
    if (!m.id || !m.thread || byId.has(m.id) || !(m.at >= start && m.at < now))
      throw new Error("Invalid or repeated message");
    byId.set(m.id, m);
  }
  const applied = new Map<string, Set<string>>();
  const processed = new Set<string>();
  const movedAgain = new Set<string>();
  const generated = new Set<string>();
  const repeats = new Set<string>();
  const forwards = [];
  const errors = [];
  for (const d of [...decisions].sort((a, b) => a.at - b.at)) {
    if (!d.message || !d.thread || !Number.isFinite(d.at))
      throw new Error("Invalid decision");
    if (d.at >= now) continue;
    const kinds = applied.get(d.message) ?? new Set<string>();
    kinds.add(d.kind);
    applied.set(d.message, kinds);
    const original = byId.get(d.message);
    if (
      d.kind === "move" &&
      d.targetFolder &&
      original?.folderId &&
      d.targetFolder !== original.folderId
    )
      movedAgain.add(d.message);
    if (original?.internet) processed.add(original.internet);
    for (const id of d.sent) generated.add(id);
    if (d.kind === "failed" || d.kind === "error" || d.kind === "pending")
      errors.push({ message: d.message, at: d.at, kind: d.kind });
    if (d.kind !== "forward" && d.kind !== "failed") continue;
    const key = JSON.stringify([d.thread, d.destination]);
    const copy = d.sent.length === 1 ? byId.get(d.sent[0]) : undefined;
    const valid =
      copy?.folder === "sent" &&
      copy.internet &&
      d.destination &&
      copy.recipient === d.destination &&
      copy.at >= d.at - 60_000;
    const linked =
      valid &&
      receipts.some(
        (r) =>
          r.verified === true &&
          r.account === account &&
          r.original === d.message &&
          r.destination === d.destination &&
          r.outer === copy.internet,
      );
    const state =
      d.kind === "failed"
        ? "failed"
        : !valid
          ? "missing-sent"
          : linked
            ? "linked"
            : "sent-unconfirmed";
    forwards.push({ message: d.message, state, repeat: repeats.has(key) });
    repeats.add(key);
  }
  const lastSent = new Map<string, number>();
  for (const m of items)
    if (m.folder === "sent" && !generated.has(m.id))
      lastSent.set(m.thread, Math.max(m.at, lastSent.get(m.thread) ?? 0));
  const attention = [];
  const gaps = [];
  for (const m of items) {
    if (m.folder === "sent") continue;
    const kinds = applied.get(m.id);
    const laterSent = (lastSent.get(m.thread) ?? 0) > m.at;
    const reasons: string[] = [];
    if (!kinds) {
      const copy = !!m.internet && processed.has(m.internet);
      gaps.push({ id: m.id, copy });
      if (!copy) reasons.push("unmatched");
    }
    if (m.flag || m.respond) reasons.push("protected");
    if (m.important || kinds?.has("priority")) reasons.push("priority");
    if (m.due !== undefined && m.due <= now + 3 * day) reasons.push("due");
    if (m.direct && kinds && !kinds.has("move"))
      reasons.push("direct-retained");
    if (kinds?.has("move") && m.attached) reasons.push("filed-attachment");
    if (m.attached && movedAgain.has(m.id))
      reasons.push("attachment-relocated");
    if (m.folder === "other" && kinds?.has("retain") && !kinds.has("move"))
      reasons.push("retained-elsewhere");
    if (!reasons.length) continue;
    const rank =
      m.flag || m.respond || reasons.includes("due")
        ? 0
        : reasons.includes("priority")
          ? 1
          : laterSent
            ? 4
            : m.direct || !m.read
              ? 2
              : 3;
    attention.push({ id: m.id, rank, reasons, laterSent, at: m.at });
  }
  attention.sort(
    (a, b) => a.rank - b.rank || b.at - a.at || a.id.localeCompare(b.id),
  );
  // A digest is a view over the full evidence, never a destructive filter.
  // Keep protected messages individually. For routine items show the newest
  // relevant message in each conversation, with a separate attachment lane.
  const seen = new Set<string>();
  const digest = {
    protected: [] as string[],
    unread: [] as string[],
    displaced: [] as string[],
    attachments: [] as string[],
    team: [] as string[],
  };
  const overflow = {
    priority: [] as string[],
    unread: [] as string[],
    displaced: [] as string[],
    attachments: [] as string[],
    team: [] as string[],
  };
  const recent = new Map<string, number>();
  for (const m of items) {
    if (
      m.sender &&
      m.direct &&
      m.folder === "other" &&
      m.at >= now - 7 * day &&
      m.at > (lastSent.get(m.thread) ?? 0) &&
      applied.get(m.id)?.has("retain")
    ) {
      const key = JSON.stringify([m.sender, m.thread]);
      recent.set(key, (recent.get(key) ?? 0) + 1);
    }
  }
  const repeat = (id: string) => {
    const m = byId.get(id);
    return Number(
      (recent.get(JSON.stringify([m?.sender, m?.thread])) ?? 0) > 1,
    );
  };
  const represented = new Set<string>();
  for (const candidate of [...attention].sort(
    (a, b) =>
      Number(b.rank <= 1) - Number(a.rank <= 1) ||
      repeat(b.id) - repeat(a.id) ||
      Number(b.reasons.includes("attachment-relocated")) -
        Number(a.reasons.includes("attachment-relocated")) ||
      b.at - a.at,
  )) {
    const m = byId.get(candidate.id);
    if (!m) continue;
    if (candidate.rank === 1) {
      if (
        m.folder === "discarded" ||
        candidate.laterSent ||
        m.at < now - 7 * day ||
        seen.has(m.thread)
      ) {
        overflow.priority.push(m.id);
      } else {
        digest.protected.push(m.id);
        seen.add(m.thread);
      }
      continue;
    }
    if (candidate.rank === 0) {
      digest.protected.push(m.id);
      seen.add(m.thread);
      continue;
    }
    if (
      seen.has(m.thread) ||
      candidate.laterSent ||
      m.at < now - 7 * day ||
      m.folder === "discarded" ||
      candidate.reasons.includes("unmatched")
    )
      continue;
    const lane =
      !m.read && m.direct && m.folder === "inbox"
        ? "unread"
        : candidate.reasons.includes("filed-attachment")
          ? "attachments"
          : candidate.reasons.includes("retained-elsewhere")
            ? m.direct
              ? "displaced"
              : "team"
            : undefined;
    if (lane) {
      const source = JSON.stringify([lane, m.sender ?? m.id]);
      if (
        lane === "unread" ||
        (!represented.has(source) && digest[lane].length < 6)
      ) {
        digest[lane].push(m.id);
        represented.add(source);
      } else overflow[lane].push(m.id);
      seen.add(m.thread);
    }
  }
  return {
    digest,
    overflow,
    attention,
    gaps,
    forwards,
    errors,
    learning: proposals(corrections, now),
  };
}
