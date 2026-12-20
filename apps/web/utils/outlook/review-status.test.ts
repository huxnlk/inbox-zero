import { expect, it } from "vitest";
import { activePermissions, followUps, needsRenewal } from "./review-status";
import type { Item } from "./mailbox-review";
const now = Date.now();
const account = "me@example.org";
const item: Item = {
  id: "1",
  thread: "a",
  sender: "other@example.org",
  direct: true,
  read: true,
  at: now - 86_400_000,
  folder: "inbox",
  internet: "i",
  flag: false,
  important: false,
  respond: false,
  attached: false,
};
it("limits scope display to the current unexpired Microsoft identity", () => {
  const encode = (v: unknown) =>
    Buffer.from(JSON.stringify(v)).toString("base64url");
  const token =
    encode({ alg: "none" }) +
    "." +
    encode({
      oid: "a",
      exp: now / 1000 + 60,
      scp: "Mail.ReadWrite Mail.Send",
    }) +
    ".";
  expect(activePermissions(token, "a", now)).toEqual({
    readWrite: true,
    send: true,
  });
  expect(activePermissions(token, "b", now)).toBeNull();
  expect(activePermissions(token, "a", now + 60_001)).toBeNull();
  expect(activePermissions("opaque", "a", now)).toBeNull();
});
it("warns at the renewal boundary", () => {
  for (const v of [undefined, Number.NaN, now - 1, now + 3_600_000])
    expect(needsRenewal(v, now)).toBe(true);
  expect(needsRenewal(now + 3_600_001, now)).toBe(false);
});
it("keeps open commitments and requires review for stale direct conversations", () => {
  const reply = { ...item, id: "2", folder: "sent" as const, at: now - 1 };
  expect(followUps([item], [], [], now, account)[0].kind).toBe("REVIEW");
  expect(followUps([item, reply], [], [], now, account)).toEqual([]);
  expect(
    followUps(
      [item, reply],
      [
        {
          thread: "a",
          message: "1",
          at: now - 2,
          kind: "forward",
          sent: ["2"],
        },
      ],
      [],
      now,
      account,
    ),
  ).toHaveLength(1);
  const tracked = {
    messageId: "1",
    threadId: "a",
    sentAt: new Date(item.at),
    type: "NEEDS_ACTION" as const,
  };
  expect(followUps([item, reply], [], [tracked], now, account)[0].kind).toBe(
    "NEEDS_ACTION",
  );
  expect(
    followUps(
      [item, reply],
      [],
      [{ ...tracked, type: "NEEDS_REPLY" }],
      now,
      account,
    ),
  ).toEqual([]);
  expect(
    followUps(
      [{ ...item, flag: true, due: now }, reply],
      [],
      [],
      now,
      account,
    )[0].due,
  ).toBe(now);
});
