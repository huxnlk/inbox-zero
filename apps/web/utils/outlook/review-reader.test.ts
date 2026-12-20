import { it, expect, vi } from "vitest";
import { readWindow } from "./review-reader";
const identity = { id: "owner", mail: "test@example.org" };
const options = {
  account: identity.mail,
  providerId: "owner",
  start: 1,
  now: 2000,
  respondCategory: "Answer",
};
const row = {
  id: "m",
  conversationId: "t",
  receivedDateTime: new Date(100).toISOString(),
  parentFolderId: "in",
  flag: {
    flagStatus: "flagged",
    dueDateTime: { timeZone: "UTC", dateTime: "2026-01-01T00:00:00" },
  },
  isRead: true,
  importance: "normal",
  isDraft: false,
  hasAttachments: false,
  categories: ["answer"],
  toRecipients: [{ emailAddress: { address: "TEST@example.org" } }],
  ccRecipients: [],
  bccRecipients: [],
};
function reader() {
  return vi
    .fn()
    .mockResolvedValueOnce(identity)
    .mockResolvedValueOnce({ id: "in" })
    .mockResolvedValueOnce({ id: "out" })
    .mockResolvedValueOnce({ id: "deleted" })
    .mockResolvedValueOnce({ id: "junk" });
}
it("checks identity before mailbox access", async () => {
  const get = vi.fn().mockResolvedValue({ ...identity, id: "wrong" });
  await expect(readWindow({ ...options, get })).rejects.toThrow();
  expect(get).toHaveBeenCalledTimes(1);
});
it("rejects account drift after paging", async () => {
  const get = reader()
    .mockResolvedValueOnce({ value: [] })
    .mockResolvedValueOnce({ ...identity, mail: "other@example.org" });
  await expect(readWindow({ ...options, get })).rejects.toThrow();
});
it("excludes drafts and self copies, preserves protected signals and sent recipients", async () => {
  const get = reader()
    .mockResolvedValueOnce({
      value: [
        row,
        { ...row, isDraft: true },
        { ...row, from: row.toRecipients[0] },
      ],
      "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/messages?$skip=3",
    })
    .mockResolvedValueOnce({
      value: [{ ...row, id: "s", parentFolderId: "out" }],
    })
    .mockResolvedValueOnce(identity);
  const rows = await readWindow({ ...options, get });
  expect(rows).toHaveLength(2);
  expect(rows[0]).toMatchObject({
    folder: "inbox",
    flag: true,
    direct: true,
    respond: true,
    due: Date.UTC(2026, 0, 1),
  });
  expect(rows[1]).toMatchObject({ folder: "sent", recipient: identity.mail });
});
it.each([
  "https://bad.example/v1.0/me/messages",
  "https://graph.microsoft.com/v1.0/users/other/messages",
  "/bad",
])("fails closed on unsafe paging %s", async (next) => {
  const get = reader().mockResolvedValueOnce({
    value: [],
    "@odata.nextLink": next,
  });
  await expect(readWindow({ ...options, get })).rejects.toThrow();
  expect(get).toHaveBeenCalledTimes(6);
});
it("does not report partial provider data as an empty list", async () => {
  const get = reader().mockResolvedValueOnce({ value: [{}] });
  await expect(readWindow({ ...options, get })).rejects.toThrow();
});
it("bounds non-terminating pages", async () => {
  const get = reader().mockResolvedValue({
    value: [],
    "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/messages?$skip=1",
  });
  await expect(readWindow({ ...options, get })).rejects.toThrow();
});
