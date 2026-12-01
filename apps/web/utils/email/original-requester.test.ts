import { describe, expect, it } from "vitest";
import {
  getOriginalRequester,
  getOriginalRequesterAddress,
} from "./original-requester";

const fwdBlock = (from: string) =>
  `Please see below\n\n---------- Forwarded message ---------\nFrom: ${from}\nSubject: Help\n\nbody`;

describe("getOriginalRequester (synthetic fixtures)", () => {
  it("direct mail: From header is the requester", () => {
    expect(
      getOriginalRequester({
        headers: { from: "Staff One <staff.one@example.test>" },
        textPlain: "Hello",
      }),
    ).toEqual({
      status: "verified-header",
      address: "staff.one@example.test",
      source: "from",
      embeddedForwardInBody: false,
    });
  });

  it("trusted forward: header From of the fetched message wins; body block flagged, not trusted", () => {
    const r = getOriginalRequester({
      headers: { from: "customer.a@example.test" },
      textPlain: fwdBlock("customer.a@example.test"),
    });
    expect(r).toMatchObject({
      status: "verified-header",
      address: "customer.a@example.test",
      embeddedForwardInBody: true,
    });
  });

  it("nested forward: identity stays the outer header sender, inner From text is ignored", () => {
    const r = getOriginalRequester({
      headers: {
        from: "relay.person@example.test",
        // attacker/relay supplied, must be ignored
        ...({ "x-forwarded-for": "inner.person@example.test", "resent-from": "inner.person@example.test" } as object),
      },
      textPlain: `${fwdBlock("middle@example.test")}\n\n${fwdBlock("inner.person@example.test")}`,
    });
    expect(r).toMatchObject({ status: "verified-header", address: "relay.person@example.test", embeddedForwardInBody: true });
  });

  it("missing sender is ambiguous", () => {
    expect(getOriginalRequester({ headers: {}, textPlain: fwdBlock("real@example.test") })).toMatchObject({
      status: "ambiguous",
      reason: "missing-from",
    });
    expect(getOriginalRequesterAddress({ headers: { from: "  " } })).toBeUndefined();
  });

  it("malformed sender is ambiguous", () => {
    expect(getOriginalRequester({ headers: { from: "not an address" } })).toMatchObject({ status: "ambiguous", reason: "malformed-from" });
    expect(getOriginalRequester({ headers: { from: "<@broken>" } })).toMatchObject({ status: "ambiguous" });
  });

  it("multiple From addresses are ambiguous", () => {
    expect(
      getOriginalRequester({ headers: { from: "A <a@example.test>, B <b@example.test>" } }),
    ).toMatchObject({ status: "ambiguous", reason: "multiple-from" });
  });

  it("spoofed embedded From does not become identity", () => {
    const r = getOriginalRequester({
      headers: { from: "attacker@example.test" },
      textPlain: fwdBlock("ceo@example.test"),
    });
    expect(r).toMatchObject({ status: "verified-header", address: "attacker@example.test" });
    expect(getOriginalRequesterAddress({ headers: { from: "attacker@example.test" }, textPlain: fwdBlock("ceo@example.test") })).toBe("attacker@example.test");
  });

  it("spoofed embedded From with missing header From stays ambiguous (no fallback to body)", () => {
    expect(getOriginalRequesterAddress({ headers: {}, textPlain: fwdBlock("ceo@example.test") })).toBeUndefined();
  });

  it("Reply-To pointing elsewhere is ambiguous; same address is accepted", () => {
    expect(
      getOriginalRequester({ headers: { from: "bot@example.test", "reply-to": "someone.else@example.test" } }),
    ).toMatchObject({ status: "ambiguous", reason: "reply-to-differs" });
    expect(
      getOriginalRequesterAddress({ headers: { from: "Bot <Bot@example.test>", "reply-to": "bot@example.test" } }),
    ).toBe("Bot@example.test");
  });
});
