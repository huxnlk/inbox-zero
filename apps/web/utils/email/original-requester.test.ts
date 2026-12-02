import { describe, expect, it } from "vitest";
import { getForwardReplyTo } from "./original-requester";

describe("getForwardReplyTo (synthetic addresses only)", () => {
  it("direct mail: uses From", () => {
    expect(
      getForwardReplyTo({ from: "Customer <customer@example.test>" }),
    ).toBe("customer@example.test");
  });

  it("keeps a valid Reply-To that differs from From", () => {
    expect(
      getForwardReplyTo({
        from: "Staff One <staff.one@example.test>",
        "reply-to": "Customer <customer@example.test>",
      }),
    ).toBe("customer@example.test");
  });

  it("relay: Reply-To carries the original sender, outer From is the relay", () => {
    expect(
      getForwardReplyTo({
        from: "Relay <relay@example.test>",
        "reply-to": "customer@example.test",
      }),
    ).toBe("customer@example.test");
  });

  it("missing sender headers: sets nothing", () => {
    expect(getForwardReplyTo({})).toBeUndefined();
  });

  it("malformed headers: sets nothing", () => {
    expect(getForwardReplyTo({ from: "not an address" })).toBeUndefined();
  });
});
