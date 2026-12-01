import { describe, expect, it } from "vitest";
import { getOriginalRequesterAddress } from "./original-requester";

describe("getOriginalRequesterAddress", () => {
  it("uses the From address", () => {
    expect(
      getOriginalRequesterAddress({ from: "Staff One <staff.one@example.test>" }),
    ).toBe("staff.one@example.test");
  });

  it("accepts a bare From address (Graph path)", () => {
    expect(getOriginalRequesterAddress({ from: "staff.one@example.test" })).toBe(
      "staff.one@example.test",
    );
  });

  it("prefers the sender's own Reply-To", () => {
    expect(
      getOriginalRequesterAddress({
        from: "Helpdesk Bot <bot@example.test>",
        "reply-to": "Real Person <real.person@example.test>",
      }),
    ).toBe("real.person@example.test");
  });

  it("returns undefined when no sender can be read", () => {
    expect(getOriginalRequesterAddress({ from: "" })).toBeUndefined();
    expect(getOriginalRequesterAddress({})).toBeUndefined();
  });
});
