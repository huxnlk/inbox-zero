import { it, expect, vi } from "vitest";
import { renderToStaticMarkup } from "react-dom/server";
import { ReviewPanel, groupRows, type Snapshot } from "./ReviewPanel";
const labels = {
  failed: "Failed",
  repeat: "Repeat",
  unavailable: "Unavailable",
  priority: "Priority",
} as Parameters<typeof ReviewPanel>[0]["labels"];
const data = {
  start: 1,
  now: 2,
  digest: {
    protected: ["m"],
    unread: [],
    displaced: [],
    attachments: [],
    team: [],
  },
  attention: [],
  errors: [],
  learning: [],
  gaps: [],
  forwards: [{ message: "m", state: "failed", repeat: true }],
  entries: { m: { at: 1, subject: "<private>", thread: "a/b&c", read: false } },
} as unknown as Snapshot;
const render = (failed: boolean) =>
  renderToStaticMarkup(
    <ReviewPanel
      data={data}
      accountId="owner"
      labels={labels}
      failed={failed}
      busy={false}
      refresh={vi.fn()}
    />,
  );
it("encodes native conversation links and escapes subjects", () => {
  const html = render(false);
  expect(html).toContain("/owner/mail?thread-id=a%2Fb%26c");
  expect(html).toContain("&lt;private&gt;");
});
it("hides stale data on identity or refresh failure", () => {
  const html = render(true);
  expect(html).toContain("Unavailable");
  expect(html).not.toContain("private");
});
it("keeps failed repeat forwards visible", () => {
  expect(groupRows(data, labels).forwards[0].label).toBe("Failed · Repeat");
});
