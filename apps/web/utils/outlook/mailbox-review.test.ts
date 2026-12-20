import { describe, it, expect } from "vitest";
import {
  review,
  type Item,
  type Decision,
  type Correction,
  type Receipt,
} from "./mailbox-review";

const now = Date.UTC(2026, 0, 30);
const day = 86_400_000;
const item: Item = {
  id: "1",
  thread: "t",
  internet: "a",
  at: now - day,
  folder: "other",
  direct: true,
  read: true,
  flag: false,
  important: false,
  respond: false,
  attached: false,
};
const decision: Decision = {
  message: "1",
  thread: "t",
  at: now - day,
  kind: "retain",
  sent: [],
};
const forward: Decision = {
  ...decision,
  kind: "forward",
  sent: ["2"],
  destination: "desk",
};
const sent: Item = {
  ...item,
  id: "2",
  folder: "sent",
  internet: "outer",
  at: now - day + 1,
  recipient: "desk",
};
const receipt: Receipt = {
  account: "a",
  destination: "desk",
  original: "1",
  outer: "outer",
  verified: true,
};
function run(
  items: Item[] = [item],
  decisions: Decision[] = [decision],
  corrections: Correction[] = [],
  receipts: Receipt[] = [],
) {
  return review({
    account: "a",
    now,
    start: now - 30 * day,
    items,
    decisions,
    corrections,
    receipts,
  });
}
describe("independent mailbox review", () => {
  it("finds requests outside Inbox even if read", () =>
    expect(run().attention[0].reasons).toContain("direct-retained"));
  it("keeps material broadcasts in review", () =>
    expect(
      run(
        [{ ...item, direct: false, attached: true }],
        [{ ...decision, kind: "move" }],
      ).attention[0].reasons,
    ).toContain("filed-attachment"));
  it("keeps flagged and respond items despite later sent evidence", () => {
    for (const key of ["flag", "respond"])
      expect(
        run([{ ...item, [key]: true }, sent]).attention[0].reasons,
      ).toContain("protected");
  });
  it("separates later correspondence from confirmed resolution", () => {
    expect(run([item, sent]).attention[0].laterSent).toBe(true);
    expect(
      run([item, { ...sent, at: item.at - 1 }]).attention[0].laterSent,
    ).toBe(false);
    expect(run([item, sent], [forward]).attention[0]?.laterSent ?? false).toBe(
      false,
    );
  });
  it("counts a separate copy only with exact internet evidence", () => {
    const copy = { ...item, id: "3" };
    expect(run([item, copy]).gaps[0].copy).toBe(true);
    expect(run([item, { ...copy, internet: "b" }]).gaps[0].copy).toBe(false);
  });
  it("never hides failures or implies delivery from a sent copy", () => {
    expect(run([item, sent], [forward]).forwards[0].state).toBe(
      "sent-unconfirmed",
    );
    expect(
      run([item], [{ ...forward, kind: "failed", sent: [] }]).forwards[0].state,
    ).toBe("failed");
    expect(run([item], [forward]).forwards[0].state).toBe("missing-sent");
  });
  it("requires exact verified receipt, destination, account and original", () => {
    for (const bad of [
      { verified: false },
      { account: "b" },
      { original: "other" },
      { destination: "other" },
      { outer: "bad" },
    ]) {
      expect(
        run([item, sent], [forward], [], [{ ...receipt, ...bad }]).forwards[0]
          .state,
      ).toBe("sent-unconfirmed");
    }
    expect(run([item, sent], [forward], [], [receipt]).forwards[0].state).toBe(
      "linked",
    );
    expect(
      run([item, { ...sent, recipient: "other" }], [forward], [], [receipt])
        .forwards[0].state,
    ).toBe("missing-sent");
  });
  it("surfaces repeated forwards without suppressing a new issue", () => {
    expect(
      run([item, sent], [forward, { ...forward, message: "3" }]).forwards.map(
        (x) => x.repeat,
      ),
    ).toEqual([false, true]);
  });
  it("does not treat another target as a repeat", () =>
    expect(
      run([item, sent], [forward, { ...forward, destination: "other" }])
        .forwards[1].repeat,
    ).toBe(false));
  it("rejects ambiguous duplicate pages", () =>
    expect(() => run([item, item])).toThrow());
  it("replays deterministically without writes", () => {
    const input = Object.freeze({ ...item });
    expect(run([input])).toEqual(run([input]));
  });
  const c: Correction = {
    rule: "r",
    sender: "s",
    thread: "t",
    message: "1",
    at: now - day * 2,
  };
  const d = { ...c, at: now - day, message: "2", thread: "u" };
  it("keeps old high importance separate from open protected items", () => {
    const old = { ...item, important: true, at: now - 10 * day };
    expect(run([old]).overflow.priority).toEqual(["1"]);
    expect(run([{ ...old, flag: true }]).digest.protected).toEqual(["1"]);
    expect(
      run([{ ...item, important: true, folder: "discarded" }]).digest.protected,
    ).toEqual([]);
  });
  it("keeps a relocated attachment ahead of routine filing", () => {
    const result = run(
      [
        { ...item, attached: true, folderId: "later" },
        {
          ...item,
          attached: true,
          folderId: "auto",
          id: "2",
          thread: "u",
          at: now - 1,
        },
      ],
      [
        { ...decision, kind: "move", targetFolder: "auto" },
        {
          ...decision,
          kind: "move",
          targetFolder: "auto",
          thread: "u",
          message: "2",
        },
      ],
    );
    expect(result.digest.attachments).toEqual(["1", "2"]);
  });
  it("ranks repeated contact and limits domination by a single sender", () => {
    const items = [
      { ...item, sender: "customer" },
      { ...item, id: "2", sender: "customer", at: now - 900 },
      { ...item, id: "3", thread: "t2", sender: "reports", at: now - 1 },
      { ...item, id: "4", thread: "t3", sender: "reports", at: now - 2 },
    ];
    const result = run(
      items,
      items.map((m) => ({ ...decision, message: m.id, thread: m.thread })),
    );
    expect(result.digest.displaced).toEqual(["2", "3"]);
    expect(result.overflow.displaced).toEqual(["4"]);
  });
  it("limits routine threads without dropping protected evidence or older history", () => {
    const items = Array.from({ length: 12 }, (_, i) => ({
      ...item,
      id: String(i),
      thread: String(i),
    }));
    items[10].flag = true;
    items[11].at = now - 8 * day;
    const result = run(
      items,
      items.map((m) => ({ ...decision, message: m.id, thread: m.thread })),
    );
    expect(result.digest.protected).toEqual(["10"]);
    expect(result.digest.displaced).toHaveLength(6);
    expect(result.digest.displaced).not.toContain("11");
    expect(result.attention).toHaveLength(12);
  });
  it("groups follow-ups while preserving separate flags in the same conversation", () => {
    const items = [item, { ...item, id: "2", at: now - 1 }];
    const decisions = [decision, { ...decision, message: "2" }];
    expect(run(items, decisions).digest.displaced).toEqual(["2"]);
    expect(
      run(
        items.map((m) => ({ ...m, flag: true })),
        decisions,
      ).digest.protected,
    ).toEqual(["2", "1"]);
  });
  it("keeps old failures and does not count an untrusted receipt as recovery", () => {
    const result = run(
      [item],
      [{ ...forward, kind: "failed", at: now - 100 * day }],
      [],
      [receipt],
    );
    expect(result.errors).toHaveLength(1);
    expect(result.forwards[0].state).toBe("failed");
  });
  it("only proposes separate sessions, threads, messages and matching rules", () => {
    expect(run([], [], [c, d]).learning).toHaveLength(1);
    for (const bad of [
      { at: c.at + 16 * 60_000 },
      { thread: "t" },
      { message: "1" },
      { rule: "q" },
      { sender: "z" },
      { at: now - 100 * day },
    ])
      expect(run([], [], [c, { ...d, ...bad }]).learning).toHaveLength(0);
  });
  it("excludes both ends of a cleanup burst", () => {
    const batch = Array.from({ length: 10 }, (_, i) => ({
      ...c,
      at: c.at + i * 110_000,
      message: String(i),
      sender: String(i),
    }));
    expect(
      run([], [], [...batch, { ...d, sender: "0" }]).learning,
    ).toHaveLength(0);
  });
});
