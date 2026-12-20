import { load } from "cheerio";
import type {
  FileAttachment,
  Message,
  Recipient,
} from "@microsoft/microsoft-graph-types";
import type { OutlookClient } from "./client";
import {
  activeLogo,
  type DraftProfile,
  formatDraft,
  verifyProfile,
} from "./draft-profile";

type Recipients = Pick<
  Message,
  "toRecipients" | "ccRecipients" | "bccRecipients"
>;
const fields = ["toRecipients", "ccRecipients", "bccRecipients"] as const;
function addresses(items?: Recipient[] | null) {
  return (items ?? [])
    .map((x) => x.emailAddress?.address?.toLowerCase() ?? "")
    .sort();
}
export function verifyRecipients(expected: Recipients, actual: Recipients) {
  for (const name of fields)
    if (
      expected[name] !== undefined &&
      JSON.stringify(addresses(expected[name])) !==
        JSON.stringify(addresses(actual[name]))
    )
      throw new Error("Draft recipient mismatch");
}
export async function managedDraft(
  client: OutlookClient,
  p: DraftProfile,
  input: {
    html?: string;
    subject?: string;
    reply?: string;
    forward?: string;
    edit?: { id: string; version: string };
    recipients: Recipients;
  },
) {
  if (
    [input.edit, input.reply, input.forward].filter(Boolean).length > 1 ||
    (!input.edit && input.html === undefined)
  )
    throw new Error("Invalid draft request");
  if (
    input.subject &&
    p.avoid?.some((term) =>
      input.subject?.toLowerCase().includes(term.toLowerCase()),
    ) &&
    !input.reply &&
    !input.forward
  )
    throw new Error("Review subject wording");
  if (
    input.edit &&
    (!input.edit.id ||
      !input.edit.version.trim() ||
      input.edit.version.trim() === "*")
  )
    throw new Error("Draft version required");
  await verifyProfile(client, p);
  const graph = client.getClient();
  const source = input.reply || input.forward;
  const path = (id: string) => `/me/messages/${encodeURIComponent(id)}`;
  const expand =
    "attachments($select=id,isInline,name,size,microsoft.graph.fileAttachment/contentId)";
  const sourceMessage: Message | undefined = source
    ? await graph
        .api(path(source))
        .select(
          "conversationId,isRead,subject,from,replyTo,toRecipients,ccRecipients",
        )
        .expand(expand)
        .get()
    : undefined;
  if (
    source &&
    (!sourceMessage?.conversationId ||
      typeof sourceMessage.isRead !== "boolean")
  )
    throw new Error("Missing draft source");
  let kind: "reply" | "new" = source ? "reply" : "new";
  let id = input.edit?.id;
  let expectedThread = sourceMessage?.conversationId;
  const recipients = { ...input.recipients };
  const inspect = async (key: string): Promise<Message> =>
    graph
      .api(path(key))
      .select(
        "id,isDraft,conversationId,subject,body,toRecipients,ccRecipients,bccRecipients",
      )
      .expand(expand)
      .get();
  let files = input.forward ? fileList(sourceMessage) : [];
  let subject = input.subject;
  if (id) {
    const old = await inspect(id);
    if (old.isDraft !== true || !old.conversationId)
      throw new Error("Draft no longer editable");
    expectedThread = old.conversationId;
    files = fileList(old);
    subject ??= old.subject ?? undefined;
    for (const field of fields) recipients[field] ??= old[field] ?? [];
    const ids = inlineIds(old);
    const active = activeLogo(old.body?.content ?? "", p);
    if (active === p.reply.cid) kind = "reply";
    if (ids.filter((x) => x === active).length !== 1)
      throw new Error("Review existing signature before editing");
    if (kind === "reply") {
      verifyRecipients(recipients, old);
      if (input.subject !== undefined && input.subject !== old.subject)
        throw new Error("Keep the thread subject");
    }
  }
  const sig = p[kind];
  const content =
    input.html === undefined ? undefined : formatDraft(input.html, p, kind);
  const attachment = {
    "@odata.type": "#microsoft.graph.fileAttachment",
    name: `${sig.cid}.png`,
    contentId: sig.cid,
    isInline: true,
    contentType: "image/png",
    contentBytes: sig.png,
  };
  try {
    if (source) {
      const draft: Message = await graph
        .api(
          path(source) + (input.reply ? "/createReplyAll" : "/createForward"),
        )
        .post({});
      if (!draft.id || draft.conversationId !== expectedThread)
        throw new Error("Draft thread mismatch");
      id = draft.id;
      if (input.reply) {
        subject = draft.subject ?? undefined;
        const sender = sourceMessage?.replyTo?.length
          ? sourceMessage.replyTo
          : [sourceMessage?.from ?? {}];
        const participants = new Set(
          addresses([
            ...sender,
            ...(sourceMessage?.toRecipients ?? []),
            ...(sourceMessage?.ccRecipients ?? []),
          ]),
        );
        participants.delete(p.address.toLowerCase());
        const actual = addresses([
          ...(draft.toRecipients ?? []),
          ...(draft.ccRecipients ?? []),
        ]);
        if (
          !participants.size ||
          participants.has("") ||
          actual.length !== participants.size ||
          new Set(actual).size !== participants.size ||
          actual.some((a) => !participants.has(a)) ||
          draft.bccRecipients?.length
        )
          throw new Error("Draft recipient mismatch");
        verifyRecipients(recipients, draft);
        for (const field of fields) recipients[field] = draft[field] ?? [];
      }
      await graph.api(`${path(id)}/attachments`).post(attachment);
    }
    const patch: Message = {
      ...recipients,
      ...(input.reply
        ? {}
        : input.subject === undefined
          ? {}
          : { subject: input.subject }),
      ...(content === undefined
        ? {}
        : { body: { contentType: "html", content } }),
    };
    if (!id) {
      const created: Message = await graph
        .api("/me/messages")
        .post({ ...patch, attachments: [attachment] });
      id = created.id;
    } else {
      const req = graph.api(path(id));
      if (input.edit) req.header("If-Match", input.edit.version);
      await req.patch(patch);
    }
    if (!id) throw new Error("Draft id unavailable");
    const saved = await inspect(id);
    const html = saved.body?.content ?? "";
    if (
      (subject !== undefined && saved.subject !== subject) ||
      JSON.stringify(fileList(saved)) !== JSON.stringify(files) ||
      activeLogo(html, p) !== sig.cid ||
      (content !== undefined && bodyText(content) !== bodyText(html))
    )
      throw new Error("Draft content or attachment mismatch");
    if (
      saved.id !== id ||
      !saved.isDraft ||
      !saved.conversationId ||
      (expectedThread && saved.conversationId !== expectedThread) ||
      inlineIds(saved).filter((x) => x === sig.cid).length !== 1 ||
      !saved.body?.content?.includes(`cid:${sig.cid}`)
    )
      throw new Error("Draft readback failed");
    for (const field of fields) recipients[field] ??= [];
    verifyRecipients(recipients, saved);
    return { id };
  } finally {
    if (source && sourceMessage?.isRead === false)
      await graph.api(path(source)).patch({ isRead: false });
  }
}
function inlineIds(message: Message) {
  return (message.attachments ?? [])
    .filter((a) => a.isInline)
    .map((a: FileAttachment) => a.contentId);
}
function bodyText(html: string) {
  const $ = load(html);
  $("script,style").remove();
  return $("body").text().replace(/\s+/g, " ").trim();
}
function fileList(message?: Message) {
  if (
    !message ||
    "attachments@odata.nextLink" in message ||
    !Array.isArray(message.attachments)
  )
    throw new Error("Incomplete draft attachment list");
  return message.attachments
    .filter((a) => !a.isInline)
    .map((a) => JSON.stringify([a.name, a.size]))
    .sort();
}
