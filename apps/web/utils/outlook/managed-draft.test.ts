import { expect, it, vi } from "vitest";
import { formatDraft, type DraftProfile } from "./draft-profile";
import { managedDraft } from "./managed-draft";
import type { OutlookClient } from "./client";
import type { Message } from "@microsoft/microsoft-graph-types";
const signature = (cid: string) => ({
  cid,
  html: `<div id="Signature">Regards<img src="cid:${cid}"></div>`,
  png: "iVBORw0KGgoAAA==",
});
const p: DraftProfile = {
  address: "user@example.org",
  accountId: "a",
  objectId: "owner",
  style: "font-family:Calibri;font-size:11pt;color:navy",
  instructions: "short",
  new: signature("full"),
  reply: signature("short"),
};
const toRecipients = [{ emailAddress: { address: "person@example.org" } }],
  ccRecipients = [{ emailAddress: { address: "copy@example.org" } }];
function mock() {
  const saved: Message = {
    id: "draft",
    conversationId: "thread",
    isDraft: true,
    toRecipients,
    ccRecipients,
    subject: "Original",
    attachments: [],
  };
  const calls: string[] = [];
  const api = (path: string) => {
    const req = {
      select: () => req,
      expand: () => req,
      header: () => req,
      get: async () =>
        path.endsWith("/original")
          ? {
              conversationId: "thread",
              isRead: false,
              from: toRecipients[0],
              ccRecipients,
            }
          : saved,
      post: async (body: Message) => {
        calls.push(path);
        if (path.endsWith("/attachments")) saved.attachments?.push(body);
        else if (path === "/me/messages") Object.assign(saved, body);
        return saved;
      },
      patch: async (body: Message) => {
        calls.push(path);
        if (!path.endsWith("/original")) Object.assign(saved, body);
      },
    };
    return req;
  };
  const client = {
    getClient: () => ({ api }),
    getUserProfile: vi.fn(async () => ({ id: "owner", mail: p.address })),
  };
  return {
    saved,
    calls,
    client: client as unknown as OutlookClient,
    profile: client.getUserProfile,
  };
}
it("uses the full inline signature once on compose and edit", async () => {
  const { client, calls, saved } = mock();
  await managedDraft(client, p, {
    html: "<p>First</p>",
    subject: "Hello",
    recipients: { toRecipients },
  });
  await managedDraft(client, p, {
    html: saved.body?.content?.replace("First", "Updated"),
    edit: { id: "draft", version: "1" },
    recipients: {},
  });
  expect(saved.attachments).toHaveLength(1);
  expect(saved.body?.content?.match(/cid:full/g)).toHaveLength(1);
  expect(saved.body?.content).toContain("Updated");
  expect(calls).toEqual(["/me/messages", "/me/messages/draft"]);
});
it.each([
  "reply",
  "forward",
] as const)("verifies a threaded %s and restores the source unread state", async (mode) => {
  const { client, calls, saved } = mock();
  await managedDraft(client, p, {
    [mode]: "original",
    html: "Thanks<blockquote>History</blockquote>",
    recipients: { toRecipients, ccRecipients },
  });
  expect(calls[0]).toBe(
    "/me/messages/original/" +
      (mode === "reply" ? "createReplyAll" : "createForward"),
  );
  expect(calls.at(-1)).toBe("/me/messages/original");
  expect(saved.body?.content).toMatch(/cid:short.*History/);
  expect(calls.some((path) => path.endsWith("/send"))).toBe(false);
});
it("does not silently remove a copied person", async () => {
  const { client, calls } = mock();
  await expect(
    managedDraft(client, p, {
      reply: "original",
      html: "Reply",
      recipients: { ccRecipients: [] },
    }),
  ).rejects.toThrow("recipient");
  expect(calls.at(-1)).toBe("/me/messages/original");
});
it("refuses identity drift before any write", async () => {
  const { profile, calls, client } = mock();
  profile.mockResolvedValue({ id: "other", mail: p.address });
  await expect(
    managedDraft(client, p, { html: "Test", recipients: {} }),
  ).rejects.toThrow("account");
  expect(calls).toEqual([]);
});
it("preserves quoted signatures and formats only the edited portion", () => {
  const body = formatDraft(
    '<p style="color:red;font-size:30pt">Hello</p><blockquote><div id="Signature">Previous</div></blockquote>',
    p,
    "reply",
  );
  expect(body).toContain(p.style);
  expect(body).not.toContain("red");
  expect(body).toContain("Previous");
});
it("holds edits to unrecognised drafts", async () => {
  const { client, calls } = mock();
  await expect(
    managedDraft(client, p, {
      edit: { id: "draft", version: "1" },
      html: "Test",
      recipients: {},
    }),
  ).rejects.toThrow("signature");
  expect(calls).toEqual([]);
});
it("rejects a provider that drops a participant even without explicit recipient overrides", async () => {
  const { client, saved } = mock();
  saved.ccRecipients = [];
  await expect(
    managedDraft(client, p, {
      reply: "original",
      html: "Reply",
      recipients: {},
    }),
  ).rejects.toThrow("recipient");
});
it("holds prohibited wording before saving and exempts quoted text", async () => {
  const { client, calls } = mock();
  const profile = { ...p, avoid: ["filler"] };
  await expect(
    managedDraft(client, profile, { html: "Filler", recipients: {} }),
  ).rejects.toThrow("wording");
  expect(calls).toEqual([]);
  expect(
    formatDraft("Hi<blockquote>Filler</blockquote>", profile, "reply"),
  ).toContain("Filler");
});
it("refuses mixed reply and forward requests without writing", async () => {
  const { client, calls } = mock();
  await expect(
    managedDraft(client, p, {
      html: "Test",
      reply: "a",
      forward: "b",
      recipients: {},
    }),
  ).rejects.toThrow("Invalid");
  expect(calls).toEqual([]);
});
