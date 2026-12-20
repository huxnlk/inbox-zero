"use client";
import { useState } from "react";
import { ArrowUpRightIcon, RefreshCwIcon, SearchIcon } from "lucide-react";
import type { collect } from "@/utils/outlook/collect-review";
import { prefixPath } from "@/utils/path";
export type Snapshot = Awaited<ReturnType<typeof collect>> & {
  sync?: { folder: string; attention: boolean }[];
  profileReady?: boolean;
};
type Labels = Record<
  | "sync"
  | "drafts"
  | "follow"
  | "action"
  | "reply"
  | "pending"
  | "permissions"
  | "connection"
  | "unknown"
  | "active"
  | "warning"
  | "due"
  | "title"
  | "short"
  | "priority"
  | "unread"
  | "displaced"
  | "attachments"
  | "team"
  | "gaps"
  | "forwards"
  | "learning"
  | "errors"
  | "all"
  | "search"
  | "refresh"
  | "failed"
  | "loading"
  | "copy"
  | "unconfirmed"
  | "repeat"
  | "empty"
  | "sent"
  | "review"
  | "retry"
  | "unavailable"
  | "more"
  | "description",
  string
>;
type Group =
  | "short"
  | "all"
  | "gaps"
  | "forwards"
  | "learning"
  | "errors"
  | "follow";
type Row = { id: string; label: string; second?: string };
export function groupRows(data: Snapshot, l: Labels): Record<Group, Row[]> {
  const d = data.digest;
  const section = (ids: string[], label: string) =>
    ids.map((id) => ({ id, label }));
  const short = [
    ...section(d.protected, l.priority),
    ...section(d.unread, l.unread),
    ...section(d.displaced, l.displaced),
    ...section(d.attachments, l.attachments),
    ...section(d.team, l.team),
  ];
  return {
    short,
    follow: (data.follow ?? []).map((f) => ({
      id: f.id,
      label: [
        f.kind === "NEEDS_ACTION"
          ? l.action
          : f.kind === "NEEDS_REPLY"
            ? l.reply
            : f.kind === "AWAITING"
              ? l.pending
              : l.review,
        f.due ? `${l.due} ${new Date(f.due).toLocaleDateString()}` : "",
      ]
        .filter(Boolean)
        .join(" · "),
    })),
    all: data.attention.map((a) => ({
      id: a.id,
      label: a.laterSent
        ? l.sent
        : a.rank <= 1
          ? l.priority
          : a.reasons.includes("unmatched")
            ? l.gaps
            : a.reasons.includes("filed-attachment")
              ? l.attachments
              : a.reasons.includes("retained-elsewhere")
                ? l.displaced
                : l.review,
    })),
    gaps: data.gaps.map((g) => ({ id: g.id, label: g.copy ? l.copy : l.gaps })),
    forwards: data.forwards.map((f) => ({
      id: f.message,
      label: [
        f.state === "failed"
          ? l.failed
          : f.state === "linked"
            ? l.forwards
            : l.unconfirmed,
        f.repeat ? l.repeat : "",
      ]
        .filter(Boolean)
        .join(" · "),
    })),
    learning: data.learning.map((p) => ({
      id: p.second,
      second: p.first,
      label: l.learning,
    })),
    errors: data.errors.map((e) => ({
      id: e.message,
      label: e.kind === "pending" ? l.review : l.failed,
    })),
  };
}
export function ReviewPanel({
  data,
  failed,
  busy,
  refresh,
  accountId,
  labels: l,
}: {
  data?: Snapshot;
  failed: boolean;
  busy: boolean;
  refresh: () => void;
  accountId: string;
  labels: Labels;
}) {
  const [group, setGroup] = useState<Group>("short");
  const [query, setQuery] = useState("");
  const [limit, setLimit] = useState(40);
  const rows = data ? groupRows(data, l) : null;
  const filtered =
    rows?.[group].filter((r) =>
      [data?.entries[r.id]?.subject, r.label]
        .join(" ")
        .toLocaleLowerCase()
        .includes(query.trim().toLocaleLowerCase()),
    ) ?? [];
  const url = (thread: string) =>
    prefixPath(accountId, `/mail?thread-id=${encodeURIComponent(thread)}`);
  const date = (at: number) =>
    new Date(at).toLocaleDateString(undefined, {
      day: "numeric",
      month: "short",
    });
  return (
    <main className="h-full min-h-0 w-full overflow-y-auto bg-background text-foreground">
      <div className="mx-auto max-w-6xl space-y-6 p-5 sm:p-9">
        <header className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h1 className="text-2xl font-semibold tracking-tight">{l.title}</h1>
            <p className="mt-1 text-sm text-muted-foreground">
              {l.description}
            </p>
          </div>
          <button
            type="button"
            disabled={busy}
            onClick={refresh}
            className="flex items-center gap-2 rounded-lg border px-3 py-2 text-sm font-medium shadow-sm hover:bg-muted disabled:opacity-50"
          >
            <RefreshCwIcon size={15} className={busy ? "animate-spin" : ""} />
            {failed ? l.retry : l.refresh}
          </button>
        </header>
        {failed ? (
          <p role="alert" className="rounded-lg border p-6">
            {l.unavailable}
          </p>
        ) : data && rows ? (
          <>
            <div
              className="flex flex-wrap gap-3 text-sm"
              role={
                data.subscription?.attention ||
                data.sync?.some((s) => s.attention) ||
                !data.profileReady ||
                data.errors.length ||
                !data.permissions?.send ||
                !data.permissions?.readWrite
                  ? "alert"
                  : "status"
              }
            >
              <span>
                {l.connection} ·{" "}
                {data.subscription?.attention
                  ? l.warning
                  : data.subscription?.expires
                    ? new Date(data.subscription.expires).toLocaleString()
                    : l.unknown}
              </span>
              <span>
                {l.permissions} ·{" "}
                {["Mail.ReadWrite", "Mail.Send"]
                  .map(
                    (name, i) =>
                      name +
                      " " +
                      (!data.permissions
                        ? l.unknown
                        : (
                              i
                                ? data.permissions.send
                                : data.permissions.readWrite
                            )
                          ? l.active
                          : l.warning),
                  )
                  .join(" · ")}
              </span>
              <span>
                {l.sync} ·{" "}
                {data.sync
                  ?.map(
                    (s) => `${s.folder} ${s.attention ? l.warning : l.active}`,
                  )
                  .join(" · ") ?? l.unknown}
              </span>
              <span>
                {l.drafts} · {data.profileReady ? l.active : l.warning}
              </span>
              {!!data.errors.length && (
                <strong className="text-destructive">
                  {l.warning} · {data.errors.length}
                </strong>
              )}
            </div>
            <div className="grid grid-cols-2 gap-2 sm:grid-cols-4 lg:grid-cols-7">
              {(
                [
                  "short",
                  "follow",
                  "gaps",
                  "forwards",
                  "learning",
                  "errors",
                  "all",
                ] as const
              ).map((k) => (
                <button
                  type="button"
                  key={k}
                  aria-pressed={group === k}
                  onClick={() => {
                    setGroup(k);
                    setLimit(40);
                    setQuery("");
                  }}
                  className="rounded-xl border p-3 text-left transition-colors hover:bg-muted aria-pressed:border-primary aria-pressed:bg-primary aria-pressed:text-primary-foreground"
                >
                  <span className="block text-xs font-medium">{l[k]}</span>
                  <span className="mt-2 block text-2xl font-semibold tabular-nums">
                    {rows[k].length}
                  </span>
                </button>
              ))}
            </div>
            <section className="overflow-hidden rounded-xl border shadow-sm">
              <div className="flex flex-wrap items-center justify-between gap-3 border-b p-4">
                <div>
                  <h2 className="font-semibold">{l[group]}</h2>
                  <span className="text-xs text-muted-foreground">
                    {date(data.start)} – {new Date(data.now).toLocaleString()}
                  </span>
                </div>
                <label className="flex items-center gap-2 rounded-md border px-3 py-2">
                  <SearchIcon size={15} />
                  <input
                    type="search"
                    className="w-40 bg-transparent text-sm"
                    aria-label={l.search}
                    placeholder={l.search}
                    value={query}
                    onChange={(e) => {
                      setQuery(e.target.value);
                      setLimit(40);
                    }}
                  />
                </label>
              </div>
              {!filtered.length && (
                <p className="p-10 text-center text-muted-foreground">
                  {l.empty}
                </p>
              )}
              <ul className="divide-y">
                {filtered.slice(0, limit).map((row) => {
                  const item = data.entries[row.id],
                    earlier = row.second ? data.entries[row.second] : null;
                  return (
                    <li
                      key={row.id + row.label}
                      className="flex flex-wrap items-center gap-2 px-4 py-3 text-sm hover:bg-muted/50"
                    >
                      <span className="w-full text-xs font-medium text-muted-foreground sm:w-40">
                        {row.label}
                      </span>
                      {item ? (
                        <>
                          <a
                            className="flex min-w-0 flex-1 items-center gap-2 hover:underline"
                            href={url(item.thread)}
                          >
                            <span
                              className={
                                item.read
                                  ? "truncate"
                                  : "truncate font-semibold"
                              }
                            >
                              {item.subject || l.review}
                            </span>
                            <ArrowUpRightIcon size={14} className="shrink-0" />
                          </a>
                          {earlier && (
                            <a
                              href={url(earlier.thread)}
                              className="text-xs underline"
                            >
                              {date(earlier.at)}
                            </a>
                          )}
                          <time
                            className="text-xs text-muted-foreground"
                            dateTime={new Date(item.at).toISOString()}
                          >
                            {date(item.at)}
                          </time>
                        </>
                      ) : (
                        <span>{l.unavailable}</span>
                      )}
                    </li>
                  );
                })}
              </ul>
              {filtered.length > limit && (
                <button
                  type="button"
                  onClick={() => setLimit(limit + 40)}
                  className="w-full border-t p-3 text-sm hover:bg-muted"
                >
                  {l.more}
                </button>
              )}
            </section>
          </>
        ) : (
          <p role="status">{l.loading}</p>
        )}
      </div>
    </main>
  );
}
