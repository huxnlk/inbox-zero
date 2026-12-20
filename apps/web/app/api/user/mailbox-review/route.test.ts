import { beforeEach, expect, it, vi } from "vitest";
const { lookup, collect } = vi.hoisted(() => ({
  lookup: vi.fn(),
  collect: vi.fn(),
}));
vi.mock("@/utils/middleware", () => ({
  withEmailAccount: (_: string, fn: unknown) => fn,
}));
vi.mock("@/utils/prisma", () => ({
  default: { emailAccount: { findUniqueOrThrow: lookup } },
}));
vi.mock("@/utils/outlook/collect-review", () => ({ collect }));
vi.mock("@/utils/outlook/draft-profile", () => ({
  draftProfile: () => ({ respondCategory: "Protected" }),
}));
import { GET } from "./route";
vi.mock("@/utils/redis", () => ({
  redis: {
    get: async (key: string) => ({
      initialized: key === "aINBOX",
      pending: false,
      lastProgressAt: new Date().toISOString(),
      cursor: "private",
    }),
  },
}));
vi.mock("@/utils/outlook/reconcile", () => ({
  outlookReconciliationKey: (id: string, folder: string) => id + folder,
}));
const call = (scope = "a") =>
  (GET as unknown as (r: unknown) => Promise<Response>)({
    url: `https://example.org/?scope=${scope}`,
    auth: { emailAccountId: "a", userId: "u" },
  });
beforeEach(() => {
  vi.resetAllMocks();
  lookup.mockResolvedValue({
    email: "a@example.org",
    account: { provider: "microsoft", providerAccountId: "ms" },
  });
});
it("binds the scoped cache key to the authenticated owner", async () => {
  collect.mockResolvedValue({ items: 3 });
  const result = await call();
  expect(result.headers.get("Cache-Control")).toContain("no-store");
  expect(await result.json()).toEqual({
    items: 3,
    profileReady: false,
    sync: [
      { folder: "INBOX", attention: false },
      { folder: "SENT", attention: true },
    ],
  });
  expect(lookup).toHaveBeenCalledWith(
    expect.objectContaining({ where: { id: "a", userId: "u" } }),
  );
  expect(collect).toHaveBeenCalledWith(["a@example.org", "ms", "Protected"], {
    id: "a",
    userId: "u",
  });
});
it("rejects account switching before reading data", async () => {
  expect((await call("other")).status).toBe(403);
  expect(lookup).not.toHaveBeenCalled();
});
it("rejects unsupported providers", async () => {
  lookup.mockResolvedValue({ account: { provider: "google" } });
  expect((await call()).status).toBe(400);
  expect(collect).not.toHaveBeenCalled();
});
it("withholds provider errors and partial results", async () => {
  collect.mockRejectedValue(new Error("sensitive"));
  const result = await call();
  expect(result.status).toBe(503);
  expect(await result.text()).toBe("");
});
