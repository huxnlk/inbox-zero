import { Client, type Context } from "@microsoft/microsoft-graph-client";
import { expect, it, vi } from "vitest";
import {
  formatDraft,
  selectProfile,
  verifyProfile,
  type DraftProfile,
} from "./draft-profile";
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
it("isolates identities and rejects ambiguous or swapped profiles", async () => {
  const b = {
    ...p,
    address: "second@example.org",
    objectId: "second",
    accountId: "b",
    new: signature("other"),
    reply: signature("other-short"),
  };
  expect(selectProfile(p, "a")).toEqual(p);
  expect(selectProfile([p, b], "b")).toEqual(b);
  expect(selectProfile([b, p], "a")).toEqual(p);
  expect(selectProfile([p, b], "unknown")).toBeNull();
  for (const field of ["accountId", "objectId", "address"] as const)
    expect(() =>
      selectProfile([p, { ...b, [field]: p[field].toUpperCase() }], "a"),
    ).toThrow();
  const client = {
    getUserProfile: async () => ({ id: b.objectId, mail: b.address }),
  } as unknown as OutlookClient;
  await expect(verifyProfile(client, p)).rejects.toThrow();
  await expect(verifyProfile(client, b)).resolves.toBeUndefined();
});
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
              attachments: [],
              from: toRecipients[0],
              ccRecipients,
            }
          : saved,
      post: async (body: Message) => {
        calls.push(path);
        if (path.endsWith("/attachments")) saved.attachments?.push(body);
        else if (path === "/me/messages")
          Object.assign(saved, { ccRecipients: [] }, body);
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
it.each(["", "*"])("refuses an unprotected edit (%s)", async (version) => {
  const { client, calls } = mock();
  await expect(
    managedDraft(client, p, { edit: { id: "draft", version }, recipients: {} }),
  ).rejects.toThrow("version");
  expect(calls).toEqual([]);
});
function transport(fault = "") {
  const calls: string[] = [];
  const file = { name: "test.txt", isInline: false, size: 123 };
  const source = {
    id: "source",
    conversationId: "thread",
    isRead: false,
    from: toRecipients[0],
    ccRecipients,
    attachments: [file],
  };
  const draft: Message = {
    id: "draft",
    isDraft: true,
    conversationId: "thread",
    subject: "Fwd",
    attachments: [file],
  };
  const graph = Client.initWithMiddleware({
    middleware: {
      async execute(ctx: Context) {
        const url = new URL(String(ctx.request));
        const path = url.pathname.replace("/v1.0/me/messages/", "");
        const action = [ctx.options?.method, path].join(" ");
        calls.push(action);
        const body = JSON.parse(String(ctx.options?.body ?? "{}"));
        let data: unknown = {};
        switch (action) {
          case "GET source":
            data = source;
            break;
          case "POST source/createForward":
            data = draft;
            break;
          case "POST draft/attachments":
            if (fault === "interrupt") throw new Error("lost connection");
            draft.attachments?.push({
              ...body,
              contentId: fault === "logo" ? "wrong" : body.contentId,
            });
            break;
          case "PATCH draft":
            if (
              fault === "conflict" &&
              new Headers(ctx.options?.headers).get("If-Match") === "old"
            ) {
              ctx.response = Response.json(
                { error: { code: "Conflict", message: "stale" } },
                { status: 412 },
              );
              return;
            }
            Object.assign(draft, body);
            break;
          case "GET draft":
            data = {
              ...draft,
              ...(fault === "body"
                ? { body: { content: '<img src="cid:short">no message' } }
                : {}),
              ...(fault === "file"
                ? { attachments: draft.attachments?.slice(1) }
                : {}),
              ...(fault === "hidden" ? { bccRecipients: ccRecipients } : {}),
              ...(fault === "page"
                ? { "attachments@odata.nextLink": "more" }
                : {}),
            };
            break;
          case "PATCH source":
            expect(body).toEqual({ isRead: false });
            break;
          default:
            throw new Error(action);
        }
        ctx.response = Response.json(data);
      },
    },
  });
  const client = {
    getClient: () => graph,
    getUserProfile: async () => ({ id: p.objectId, mail: p.address }),
  } as unknown as OutlookClient;
  return {
    calls,
    client,
    create: () =>
      managedDraft(client, p, {
        forward: "source",
        html: "Test<blockquote>History</blockquote>",
        subject: "Fwd",
        recipients: { toRecipients },
      }),
  };
}
it("round trips a forward and its file through the Graph SDK without network access", async () => {
  const { create, calls } = transport();
  expect(await create()).toEqual({ id: "draft" });
  expect(calls).toEqual([
    "GET source",
    "POST source/createForward",
    "POST draft/attachments",
    "PATCH draft",
    "GET draft",
    "PATCH source",
  ]);
});
it.each([
  "interrupt",
  "file",
  "logo",
  "body",
  "hidden",
  "page",
])("rejects incomplete %s readback without a second creation or send", async (fault) => {
  const { create, calls } = transport(fault);
  await expect(create()).rejects.toThrow();
  expect(calls.filter((v) => v.includes("createForward"))).toHaveLength(1);
  expect(calls.at(-1)).toBe("PATCH source");
  expect(calls.join(" ")).not.toContain("/send");
});
it("holds a stale edit and never retries unconditionally", async () => {
  const { create, client, calls } = transport("conflict");
  await create();
  await expect(
    managedDraft(client, p, {
      edit: { id: "draft", version: "old" },
      html: "Updated",
      recipients: {},
    }),
  ).rejects.toThrow();
  expect(calls.filter((v) => v === "PATCH draft")).toHaveLength(2);
});
it("edits the short signature when quoted history includes a different managed logo", async () => {
  const { client, saved } = mock();
  await managedDraft(client, p, {
    reply: "original",
    html: `Test<hr><div id="divRplyFwdMsg">From</div><div>${p.new.html}</div>`,
    recipients: {},
  });
  saved.attachments?.push({ isInline: true, ...{ contentId: p.new.cid } });
  await managedDraft(client, p, {
    edit: { id: "draft", version: "1" },
    html: `<html><body>${saved.body?.content}</body></html>`,
    recipients: {},
  });
  expect(saved.body?.content).toMatch(/cid:short.*divRplyFwdMsg.*cid:full/);
  expect(saved.body?.content).not.toContain("<html>");
});
