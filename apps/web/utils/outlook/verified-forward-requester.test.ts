import { describe, expect, it } from "vitest";
import type { Message } from "@microsoft/microsoft-graph-types";
import {
  createRequesterEnvelope,
  getRequesterRoute,
  verifiedMicrosoftRequester,
  MAX_REQUESTER_MIME_BYTES,
  type RequesterRoute,
} from "./verified-forward-requester";

const route: RequesterRoute = {
  mailbox: "owner@example.com",
  destination: "support@example.com",
  tenantId: "11111111-2222-3333-4444-555555555555",
  allowedDomains: ["example.com"],
  keyId: "fixture",
  secret: "public-unit-test-only-not-a-deployment-key",
};
const original: Message = {
  from: { emailAddress: { address: "staff@example.com" } },
  sender: { emailAddress: { address: "staff@example.com" } },
  replyTo: [{ emailAddress: { address: "victim@example.com" } }],
  internetMessageId: "<source@example.com>",
  internetMessageHeaders: [
    { name: "X-MS-Exchange-Organization-AuthAs", value: "Internal" },
    { name: "X-MS-Exchange-CrossTenant-Id", value: route.tenantId },
    {
      name: "X-MS-Exchange-Organization-AuthSource",
      value: "mail.prod.outlook.com",
    },
  ],
};
const mime = Buffer.from(
  "From: staff@example.com\r\nTo: owner@example.com\r\nReply-To: victim@example.com\r\nMessage-ID: <source@example.com>\r\nSubject: Original support request\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nSigned original body\r\n",
);

describe("verified forwarded requester", () => {
  it("refuses an oversized verified original before parsing or creating a forward", async () => {
    await expect(
      createRequesterEnvelope({
        original,
        mime: Buffer.alloc(MAX_REQUESTER_MIME_BYTES + 1),
        route,
        mailbox: route.mailbox,
      }),
    ).rejects.toThrow("exceeds the supported size");
  });
  it("credits the provider-authenticated original sender, never the supplied Reply-To", async () => {
    const envelope = await createRequesterEnvelope({
      original,
      mime,
      route,
      mailbox: route.mailbox,
      now: 1_800_000_000_000,
    });
    expect(envelope).toBeDefined();
    const payload = JSON.parse(
      Buffer.from(
        JSON.parse(envelope!.toString()).payload,
        "base64",
      ).toString(),
    );
    expect(payload.requester).toBe("staff@example.com");
    expect(payload.recipient).toBe(route.destination);
    expect(Buffer.from(payload.mime, "base64")).toEqual(mime);
  });
  it("rejects anonymous, missing, duplicate, wrong-tenant or delegated-origin evidence", async () => {
    for (const message of [
      { ...original, internetMessageHeaders: [] },
      {
        ...original,
        internetMessageHeaders: original.internetMessageHeaders!.map((h) =>
          h.name!.endsWith("AuthAs") ? { ...h, value: "Anonymous" } : h,
        ),
      },
      {
        ...original,
        internetMessageHeaders: [
          ...original.internetMessageHeaders!,
          original.internetMessageHeaders![0],
        ],
      },
      {
        ...original,
        sender: { emailAddress: { address: "other@example.com" } },
      },
      {
        ...original,
        from: { emailAddress: { address: "external@elsewhere.test" } },
      },
    ])
      expect(verifiedMicrosoftRequester(message, route)).toBeUndefined();
    expect(
      verifiedMicrosoftRequester(original, { ...route, tenantId: "wrong" }),
    ).toBeUndefined();
    expect(
      await createRequesterEnvelope({
        original,
        mime,
        route,
        mailbox: "other@example.com",
      }),
    ).toBeUndefined();
    expect(
      await createRequesterEnvelope({
        original,
        mime: Buffer.from(
          mime.toString().replace("From: staff", "From: victim"),
        ),
        route,
        mailbox: route.mailbox,
      }),
    ).toBeUndefined();
  });
  it("holds mixed recipients only when a configured destination is involved", () => {
    const config = JSON.stringify([route]);
    expect(
      getRequesterRoute(undefined, [route.destination], [], []),
    ).toBeUndefined();
    expect(getRequesterRoute(config, [route.destination], [], [])).toEqual(
      route,
    );
    for (const args of [
      [[route.destination], ["copy@example.com"], []],
      [["copy@example.com"], [], [route.destination]],
      [["copy@example.com", route.destination], [], []],
    ]) {
      expect(() =>
        getRequesterRoute(config, args[0], args[1], args[2]),
      ).toThrow("exclusive");
    }
    expect(
      getRequesterRoute(config, [route.destination.toUpperCase()], [], []),
    ).toEqual(route);
    expect(
      getRequesterRoute(config, ["other@example.com"], [], []),
    ).toBeUndefined();
    expect(() =>
      getRequesterRoute(
        JSON.stringify([route, route]),
        [route.destination],
        [],
        [],
      ),
    ).toThrow("Ambiguous");
  });
});
