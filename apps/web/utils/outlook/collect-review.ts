// Explicit, read-only review. Never refresh authorization or change mail here.

import prisma from "@/utils/prisma";
import { fetchMicrosoftGraph } from "@/utils/outlook/oauth";
import { readWindow } from "@/utils/outlook/review-reader";
import { activePermissions, followUps, needsRenewal } from "./review-status";
import { review, type Decision } from "@/utils/outlook/mailbox-review";

export async function collect(
  args: string[],
  scope?: { id: string; userId: string },
) {
  const [address, providerId, respondCategory] = args;
  if (!address || !providerId || !respondCategory || args.length !== 3)
    throw new Error("Missing identity");
  const account = address.toLowerCase();
  const owner = await prisma.emailAccount.findUniqueOrThrow({
    where: { email: account, ...scope },
    select: {
      id: true,
      accountId: true,
      watchEmailsSubscriptionId: true,
      watchEmailsExpirationDate: true,
    },
  });
  const auth = await prisma.account.findUniqueOrThrow({
    where: { id: owner.accountId },
    select: {
      provider: true,
      providerAccountId: true,
      disconnectedAt: true,
      access_token: true,
    },
  });
  if (
    auth.provider !== "microsoft" ||
    auth.providerAccountId !== providerId ||
    auth.disconnectedAt ||
    !auth.access_token
  )
    throw new Error("Account unavailable");
  const firstRule = await prisma.rule.findFirstOrThrow({
    where: { emailAccountId: owner.id, enabled: true },
    orderBy: { createdAt: "asc" },
    select: { createdAt: true },
  });
  const now = Date.now(),
    start = Math.max(now - 30 * 86_400_000, firstRule.createdAt.getTime());
  const entries: Record<
    string,
    { subject: string; thread: string; at: number; read: boolean }
  > = Object.create(null);
  const items = await readWindow({
    entries: scope ? entries : undefined,
    account,
    providerId,
    start,
    now,
    respondCategory,
    get: async (path) => {
      const res = await fetchMicrosoftGraph(path, {
        method: "GET",
        redirect: "error",
        signal: AbortSignal.timeout(15_000),
        headers: {
          Authorization: `Bearer ${auth.access_token}`,
          Prefer: 'IdType="ImmutableId"',
        },
      });
      if (!res.ok) throw new Error("Provider unavailable");
      return res.json();
    },
  });
  const rows = await prisma.executedRule.findMany({
    where: {
      emailAccountId: owner.id,
      createdAt: { lt: new Date(now) },
      OR: [
        { createdAt: { gte: new Date(start) } },
        { status: { in: ["ERROR", "APPLYING"] } },
      ],
    },
    select: {
      messageId: true,
      threadId: true,
      createdAt: true,
      status: true,
      actionItems: {
        select: {
          type: true,
          executionStatus: true,
          sentMessageIds: true,
          folderId: true,
          to: true,
          cc: true,
          bcc: true,
        },
      },
    },
    take: 20_001,
  });
  const feedback = await prisma.classificationFeedback.findMany({
    where: {
      emailAccountId: owner.id,
      eventType: "LABEL_REMOVED",
      createdAt: { gte: new Date(now - 90 * 86_400_000), lt: new Date(now) },
    },
    select: {
      messageId: true,
      threadId: true,
      createdAt: true,
      sender: true,
      ruleId: true,
    },
    take: 10_001,
  });
  if (rows.length > 20_000 || feedback.length > 10_000)
    throw new Error("Review truncated");
  const decisions: Decision[] = [];
  for (const r of rows) {
    const base = {
      message: r.messageId,
      thread: r.threadId,
      at: r.createdAt.getTime(),
    };
    if (!r.actionItems.length)
      decisions.push({
        ...base,
        sent: [],
        kind:
          r.status === "ERROR"
            ? "error"
            : r.status === "APPLYING"
              ? "pending"
              : "retain",
      });
    for (const a of r.actionItems) {
      let kind: Decision["kind"] = "retain";
      if (
        a.executionStatus === "FAILED" ||
        (r.status === "ERROR" && a.executionStatus === null)
      )
        kind = a.type === "FORWARD" ? "failed" : "error";
      else if (!a.executionStatus) kind = "pending";
      else if (a.executionStatus === "SUCCEEDED") {
        if (a.type === "FORWARD") kind = "forward";
        if (a.type === "MOVE_FOLDER") kind = "move";
        if (a.type === "STAR") kind = "priority";
      }
      decisions.push({
        ...base,
        kind,
        sent: a.sentMessageIds,
        targetFolder: a.folderId ?? undefined,
        destination: a.cc || a.bcc ? undefined : a.to?.trim().toLowerCase(),
      });
    }
  }
  const corrections = feedback.map((r) => ({
    message: r.messageId,
    thread: r.threadId,
    at: r.createdAt.getTime(),
    sender: r.sender.toLowerCase(),
    rule: r.ruleId,
  }));
  const result = review({
    account,
    now,
    start,
    items,
    decisions,
    corrections,
    receipts: [],
  });
  const trackers = await prisma.threadTracker.findMany({
    where: { emailAccountId: owner.id, resolved: false },
    select: { threadId: true, messageId: true, sentAt: true, type: true },
    orderBy: { sentAt: "asc" },
    take: 5001,
  });
  if (trackers.length > 5000) throw new Error("Review truncated");
  const follow = followUps(items, decisions, trackers, now, account);
  const permissions = activePermissions(auth.access_token, providerId, now);
  const expires = owner.watchEmailsExpirationDate?.getTime();
  const subscription = {
    expires,
    attention: !owner.watchEmailsSubscriptionId || needsRenewal(expires, now),
  };
  if (scope) {
    for (const f of follow)
      entries[f.id] ??= { subject: "", thread: f.thread, at: f.at, read: true };
    const visible = new Set([
      ...follow.map((f) => f.id),
      ...result.attention.map((x) => x.id),
      ...result.gaps.map((x) => x.id),
      ...result.learning.flatMap((x) => [x.first, x.second]),
      ...result.forwards.map((x) => x.message),
      ...result.errors.map((x) => x.message),
    ]);
    for (const id of Object.keys(entries))
      if (!visible.has(id)) delete entries[id];
  }
  return {
    start,
    now,
    items: items.length,
    entries,
    follow,
    permissions,
    subscription,
    ...result,
  };
}
