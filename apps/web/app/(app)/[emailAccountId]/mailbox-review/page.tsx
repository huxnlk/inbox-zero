"use client";
import { useLingui } from "@lingui/react/macro";
import useSWR from "swr";
import { useAccount } from "@/providers/EmailAccountProvider";
import { ReviewPanel, type Snapshot } from "./ReviewPanel";

export default function ReviewPage() {
  const { emailAccountId } = useAccount();
  const { t } = useLingui();
  const { data, error, isValidating, mutate } = useSWR<Snapshot>(
    emailAccountId
      ? `/api/user/mailbox-review?scope=${encodeURIComponent(emailAccountId)}`
      : null,
    {
      revalidateOnFocus: false,
      refreshInterval: 15 * 60_000,
      revalidateOnReconnect: false,
      shouldRetryOnError: false,
      keepPreviousData: false,
    },
  );
  const labels = {
    title: t`Mailbox review`,
    drafts: t`Drafts`,
    sync: t`Sync`,
    follow: t`Follow-up reminders`,
    action: t`Action`,
    reply: t`To Reply`,
    pending: t`Pending`,
    permissions: t`Permissions`,
    connection: t`Connection`,
    unknown: t`Unknown`,
    active: t`Active`,
    warning: t`Needs attention`,
    due: t`Due date`,
    short: t`Shortlist`,
    priority: t`Priority`,
    unread: t`Unread`,
    displaced: t`Outside Inbox`,
    attachments: t`Attachments`,
    team: t`Team`,
    gaps: t`Missing decisions`,
    forwards: t`Forwards`,
    learning: t`Learning`,
    errors: t`Errors`,
    all: t`All`,
    search: t`Search`,
    refresh: t`Refresh`,
    failed: t`Failed`,
    loading: t`Loading`,
    copy: t`Other copy found`,
    unconfirmed: t`Delivery unconfirmed`,
    repeat: t`Repeated forward`,
    empty: t`No results`,
    sent: t`Later sent mail`,
    review: t`Review`,
    retry: t`Try again`,
    unavailable: t`Unavailable`,
    more: t`Show more`,
    description: t`Review suggestions only. Opening a conversation takes you to Mail.`,
  };
  return (
    <ReviewPanel
      key={emailAccountId}
      accountId={emailAccountId}
      data={data}
      failed={!!error}
      busy={isValidating}
      refresh={() => mutate()}
      labels={labels}
    />
  );
}
