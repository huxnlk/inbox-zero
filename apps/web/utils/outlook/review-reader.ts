import { z } from "zod";
import type { Item } from "./mailbox-review";

const address = z.object({ emailAddress: z.object({ address: z.string() }) });
const page = z.object({
  value: z.array(
    z.object({
      id: z.string().min(1),
      subject: z.string().nullish(),
      conversationId: z.string().min(1),
      internetMessageId: z.string().nullish(),
      parentFolderId: z.string().min(1),
      receivedDateTime: z.string(),
      isDraft: z.boolean(),
      flag: z.object({
        flagStatus: z.string(),
        dueDateTime: z
          .object({ dateTime: z.string(), timeZone: z.string() })
          .nullish(),
      }),
      importance: z.string(),
      categories: z.array(z.string()),
      hasAttachments: z.boolean(),
      isRead: z.boolean(),
      toRecipients: z.array(address),
      ccRecipients: z.array(address),
      bccRecipients: z.array(address),
      from: address.nullish(),
    }),
  ),
  "@odata.nextLink": z.string().optional(),
});

export async function readWindow({
  get,
  account,
  providerId,
  start,
  now,
  respondCategory,
  entries,
}: {
  get: (path: string) => Promise<unknown>;
  account: string;
  providerId: string;
  start: number;
  now: number;
  respondCategory: string;
  entries?: Record<
    string,
    { subject: string; thread: string; at: number; read: boolean }
  >;
}) {
  const verify = async () => {
    const p = z
      .object({
        id: z.string().min(1),
        mail: z.string().nullish(),
        userPrincipalName: z.string().optional(),
      })
      .parse(await get("/me?$select=id,mail,userPrincipalName"));
    if (
      p.id !== providerId ||
      (p.mail || p.userPrincipalName)?.toLowerCase() !== account
    )
      throw new Error("Mailbox mismatch");
  };
  await verify();
  const folder = async (name: string) =>
    z
      .object({ id: z.string().min(1) })
      .parse(await get(`/me/mailFolders/${name}?$select=id`)).id;
  const inbox = await folder("inbox"),
    sent = await folder("sentitems");
  const deleted = await folder("deleteditems"),
    junk = await folder("junkemail");
  if (new Set([inbox, sent, deleted, junk]).size !== 4)
    throw new Error("Folder mismatch");
  const items: Item[] = [];
  const query = new URLSearchParams({
    $select:
      (entries ? "subject," : "") +
      "id,conversationId,internetMessageId,parentFolderId,receivedDateTime,isDraft,flag,importance,categories,hasAttachments,isRead,toRecipients,ccRecipients,bccRecipients,from",
    $filter: `receivedDateTime ge ${new Date(start).toISOString()} and receivedDateTime lt ${new Date(now).toISOString()}`,
    $orderby: "receivedDateTime desc",
    $top: "100",
  });
  let path = `/me/messages?${query.toString()}`;
  for (let n = 0; n < 100; n++) {
    const data = page.parse(await get(path));
    for (const m of data.value) {
      if (
        m.isDraft ||
        (m.parentFolderId !== sent &&
          m.from?.emailAddress.address.toLowerCase() === account)
      )
        continue;
      if (entries)
        entries[m.id] = {
          subject: m.subject ?? "",
          thread: m.conversationId,
          at: Date.parse(m.receivedDateTime),
          read: m.isRead,
        };
      const due = m.flag.dueDateTime;
      const utc =
        due?.timeZone === "UTC"
          ? Date.parse(`${due.dateTime.replace(/Z$/, "")}Z`)
          : undefined;
      items.push({
        id: m.id,
        folderId: m.parentFolderId,
        thread: m.conversationId,
        sender: m.from?.emailAddress.address.toLowerCase(),
        internet: m.internetMessageId ?? "",
        at: Date.parse(m.receivedDateTime),
        folder:
          m.parentFolderId === sent
            ? "sent"
            : m.parentFolderId === inbox
              ? "inbox"
              : m.parentFolderId === deleted || m.parentFolderId === junk
                ? "discarded"
                : "other",
        direct: m.toRecipients.some(
          (r) => r.emailAddress.address.toLowerCase() === account,
        ),
        recipient:
          m.toRecipients.length === 1 &&
          !m.ccRecipients.length &&
          !m.bccRecipients.length
            ? m.toRecipients[0].emailAddress.address.toLowerCase()
            : undefined,
        read: m.isRead,
        flag: m.flag.flagStatus === "flagged",
        due:
          m.flag.flagStatus === "flagged" && Number.isFinite(utc)
            ? utc
            : undefined,
        important: m.importance === "high",
        attached: m.hasAttachments,
        respond: m.categories.some(
          (c) => c.toLowerCase() === respondCategory.toLowerCase(),
        ),
      });
    }
    const next = data["@odata.nextLink"];
    if (!next) {
      await verify();
      return items;
    }
    const url = new URL(next);
    if (
      url.origin !== "https://graph.microsoft.com" ||
      url.pathname !== "/v1.0/me/messages" ||
      url.username ||
      url.password ||
      url.hash
    )
      throw new Error("Invalid page");
    path = `/me/messages${url.search}`;
  }
  throw new Error("Incomplete window");
}
