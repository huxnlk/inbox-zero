import { createHmac } from "node:crypto";
import { writeFileSync } from "node:fs";
import { describe, expect, it, vi } from "vitest";
import type { Message } from "@microsoft/microsoft-graph-types";
import type { OutlookClient } from "@/utils/outlook/client";
import { createTestLogger } from "@/__tests__/helpers";
import { forwardEmail } from "./mail";

const fixture = vi.hoisted(() => {
  const route = {
    mailbox: "owner@example.com",
    destination: "support@example.com",
    tenantId: "11111111-2222-3333-4444-555555555555",
    allowedDomains: ["example.com"],
    keyId: "fixture",
    secret: "public-unit-test-only-not-a-deployment-key",
  };
  return { route, config: JSON.stringify([route]) };
});
vi.mock("@/env", async (importOriginal) => {
  const original = await importOriginal<typeof import("@/env")>();
  return {
    ...original,
    env: { ...original.env, FORWARD_REQUESTER_ROUTES: fixture.config },
  };
});
vi.mock("@/utils/mail", () => ({ ensureEmailSendingEnabled: vi.fn() }));
vi.mock("@/utils/sleep", () => ({ sleep: vi.fn(async () => undefined) }));

describe("forwardEmail requester transport", () => {
  it("runs the existing forward path and attaches a signed original before the send boundary", async () => {
    const mime = Buffer.from(
      "From: staff@example.com\r\nTo: owner@example.com\r\nReply-To: victim@example.com\r\nMessage-ID: <source@example.com>\r\nSubject: Original support request\r\nContent-Type: multipart/mixed; boundary=fixture-boundary\r\n\r\n--fixture-boundary\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nSigned original body\r\n--fixture-boundary\r\nContent-Type: application/octet-stream\r\nContent-Disposition: attachment; filename=fixture.txt\r\nContent-Transfer-Encoding: base64\r\n\r\nZml4dHVyZS1hdHRhY2htZW50\r\n--fixture-boundary--\r\n",
    );
    const original: Message = {
      id: "source",
      from: { emailAddress: { address: "staff@example.com" } },
      sender: { emailAddress: { address: "staff@example.com" } },
      internetMessageId: "<source@example.com>",
      subject: "Original support request",
      body: { contentType: "text", content: "Signed original body" },
      internetMessageHeaders: [
        { name: "X-MS-Exchange-Organization-AuthAs", value: "Internal" },
        { name: "X-MS-Exchange-CrossTenant-Id", value: fixture.route.tenantId },
        {
          name: "X-MS-Exchange-Organization-AuthSource",
          value: "mail.prod.outlook.com",
        },
      ],
    };
    const order: string[] = [];
    let attachment:
      | { contentBytes: string; name: string; contentType: string }
      | undefined;
    const api = (path: string) => {
      const request = {
        select: () => request,
        expand: () => request,
        responseType: () => request,
        get: async () => {
          if (path === "/me/messages/forward") {
            order.push("inspect");
            return {
              id: "forward",
              isDraft: true,
              toRecipients: [
                { emailAddress: { address: fixture.route.destination } },
              ],
              ccRecipients: [],
              bccRecipients: [],
              attachments: [
                {
                  id: "proof",
                  name: attachment?.name,
                  contentType: attachment?.contentType,
                },
              ],
            };
          }
          if (path === "/me/messages/forward/attachments/proof/$value") {
            order.push("verify");
            return Buffer.from(attachment?.contentBytes ?? "", "base64");
          }
          if (path === "/me") return { mail: fixture.route.mailbox };
          return path.endsWith("/$value") ? mime : original;
        },
        patch: async () => {
          order.push("patch");
          return {};
        },
        post: async (data: unknown) => {
          if (path.endsWith("/createForward"))
            return {
              id: "forward",
              from: { emailAddress: { address: fixture.route.mailbox } },
            };
          if (path.endsWith("/attachments")) {
            attachment = data as typeof attachment;
            order.push("attach");
            return {};
          }
          if (path.endsWith("/send")) {
            order.push("send-boundary-intercepted");
            return {};
          }
          throw new Error("Unexpected Graph write");
        },
      };
      return request;
    };
    await forwardEmail(
      { getClient: () => ({ api }) } as unknown as OutlookClient,
      {
        messageId: "source",
        to: fixture.route.destination,
        replyTo: "victim@example.com",
      },
      createTestLogger(),
    );
    expect(order).toEqual([
      "patch",
      "attach",
      "inspect",
      "verify",
      "send-boundary-intercepted",
    ]);
    expect(attachment?.name).toBe("aatuti-requester-v1.json");
    const envelope = JSON.parse(
      Buffer.from(attachment!.contentBytes, "base64").toString(),
    );
    expect(envelope.signature).toBe(
      createHmac("sha256", fixture.route.secret)
        .update(`aatuti-forward-v1\n${envelope.payload}`)
        .digest("hex"),
    );
    expect(
      JSON.parse(Buffer.from(envelope.payload, "base64").toString()).requester,
    ).toBe("staff@example.com");
    if (process.env.REQUESTER_FIXTURE_DIR)
      writeFileSync(
        `${process.env.REQUESTER_FIXTURE_DIR}/producer-envelope.json`,
        Buffer.from(attachment!.contentBytes, "base64"),
      );
  });
});
