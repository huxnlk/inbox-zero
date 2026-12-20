import { it, expect, vi } from "vitest";
import type { OutlookClient } from "./client";
import { createTestLogger } from "@/__tests__/helpers";
import { forwardEmail } from "./mail";
vi.mock("@/utils/mail", () => ({ ensureEmailSendingEnabled: vi.fn() }));
vi.mock("@/env", async (importOriginal) => {
  const original = await importOriginal<typeof import("@/env")>();
  return {
    env: {
      ...original.env,
      FORWARD_REQUESTER_ROUTES: JSON.stringify([
        {
          mailbox: "owner@example.com",
          destination: "help@example.com",
          tenantId: "11111111-2222-3333-4444-555555555555",
          allowedDomains: ["example.com"],
          keyId: "fixture",
          secret: "synthetic fixture for offline tests only",
        },
      ]),
    },
  };
});
it.each([
  "unsigned",
  "other",
  "missing",
  "changed",
  "bcc",
  "valid",
])("holds unverified configured forwards before delivery (%s)", async (mode) => {
  const writes: string[] = [];
  const from = { emailAddress: { address: "staff@example.com" } };
  const source = {
    id: "original",
    from,
    sender: from,
    subject: "Test",
    internetMessageId: "<in@example.com>",
    internetMessageHeaders:
      mode === "unsigned"
        ? []
        : [
            { name: "X-MS-Exchange-Organization-AuthAs", value: "Internal" },
            {
              name: "X-MS-Exchange-CrossTenant-Id",
              value: "11111111-2222-3333-4444-555555555555",
            },
            {
              name: "X-MS-Exchange-Organization-AuthSource",
              value: "test.prod.outlook.com",
            },
          ],
  };
  let envelope = "";
  const api = (path: string) => {
    const request = {
      select: () => request,
      expand: () => request,
      responseType: () => request,
      get: async () => {
        if (path === "/me")
          return {
            mail:
              mode === "other" ? "different@example.com" : "owner@example.com",
          };
        if (path === "/me/messages/original") return source;
        if (path.endsWith("/original/$value"))
          return Buffer.from(
            "From: staff@example.com\r\nMessage-ID: <in@example.com>\r\n\r\nTest",
          );
        if (path.endsWith("/draft"))
          return {
            id: "draft",
            isDraft: true,
            toRecipients: [{ emailAddress: { address: "help@example.com" } }],
            ccRecipients: [],
            bccRecipients: mode === "bcc" ? [from] : [],
            attachments:
              mode === "missing"
                ? []
                : [{ id: "file", name: "aatuti-requester-v1.json" }],
          };
        if (path.endsWith("/file/$value"))
          return Buffer.from(mode === "changed" ? "" : envelope, "base64");
        throw new Error(path);
      },
      post: async (body: { contentBytes: string }) => {
        writes.push(path);
        if (path.endsWith("/attachments")) envelope = body.contentBytes;
        return { id: "draft" };
      },
      patch: async () => {
        writes.push(path);
      },
    };
    return request;
  };
  const client = { getClient: () => ({ api }) } as unknown as OutlookClient;
  const action = forwardEmail(
    client,
    { messageId: "original", to: "help@example.com" },
    createTestLogger(),
  );
  if (mode === "valid")
    await expect(action).resolves.toMatchObject({ id: "draft" });
  else await expect(action).rejects.toThrow("held");
  if (["other", "unsigned"].includes(mode)) expect(writes).toHaveLength(0);
  expect(writes.filter((x) => x.endsWith("/send"))).toHaveLength(
    mode === "valid" ? 1 : 0,
  );
});
