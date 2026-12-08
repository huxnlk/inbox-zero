# Microsoft automation recovery on self-hosted installations

Use the existing Redis/BullMQ worker with `QUEUE_BACKEND=bullmq`, `REDIS_URL`,
`INTERNAL_API_URL`, and `INTERNAL_API_KEY`. Run the worker with
`WORKER_QUEUES=outlook-webhooks:1,outlook-reconcile:1`. Keep Redis persistent,
with no eviction; accepted notifications must survive a restart. For acceptance
that includes a host crash, configure append-only persistence and fsync always.

The public Outlook webhook validates client state and persists one minimal job
per notification before returning 202. Queue failure does not return a success.
The existing internal API key protects processing, reconciliation and operational
health routes. None of these private routes should be published at the gateway.

Call `POST /api/cron/outlook-reconcile` every five minutes using the existing cron
secret or internal API key. It queues connected Microsoft accounts with enabled
rules. The account worker reuses the existing subscription manager every six
hours and walks the existing unfiltered Inbox and Sent metadata delta pages.
Disable any parallel host-owned renewal schedule when this owner is enabled.

The initial fixed recovery boundary is fifteen minutes before the first page.
Preflight older outstanding mail separately before rollout; bootstrap does not
automatically apply rules to all historical mail. Previously filed messages in
Inbox are still checked for explicit corrections during bootstrap or delta reset.
The boundary stays fixed across retries and future outages. Durable message
handoff precedes fenced cursor advancement. A page checkpoint means references
were queued; it does not establish that their actions succeeded.

Inspect `GET /api/outlook/automation-health` with the internal API key. It reports
worker presence, queue failures and pending age, each account's stored subscription
expiry, delta progress and failed/stuck actions. Queue-age inspection is bounded;
an oversized sample raises backlog attention instead of claiming freshness.
It returns 503 when attention is required and contains no message bodies or
provider cursors. A quiet mailbox is healthy when reconciliation is current.

Jobs retry twelve times with exponential backoff starting at thirty seconds
(roughly seventeen hours total delay). Failed jobs remain visible for review.
Existing failed-action recovery repeats only actions the application already
classifies as safe. Ambiguous outbound actions are not automatically resent;
review the recorded execution and provider outcome before resolving them.

Publish a health-success heartbeat to an existing independent hosted monitor.
Verify delivered failure and recovery notifications, and independently validate
public webhook transport. An HTTP-200 process check alone is insufficient.

For rollback, stop the new worker and restore the previous immutable web image
and queue environment. Retain Redis data and failed jobs for investigation.
No database migration or additional Microsoft permission is required.

## Response and writing-style learning

Sent processing commits its processed marker only after filing-correction learning and core reply tracking succeed. Busy leases and transient learning/tracking failures remain retryable; independent draft/follow-up cleanup does not erase successful tracking. Reply corrections require the actual reply reference, or the latest incoming message from a complete conversation, to match a successfully filed message.

After completed Microsoft reconciliation, existing writing-style analysis refreshes a separate per-account inferred style cache at most daily. It reads at most60 recent Sent messages, analyzes at most20 own-authored samples from the last90days, and requires at least5 new samples. Existing account/AI eligibility is checked before reading bodies; rule-generated mail, bulk unsubscribe mail, quoted/forwarded content and signatures are excluded from style samples. Analysis treats samples as untrusted data. Only style traits are retained, without quoted examples. Explicit writing instructions and existing draft-edit memories are preserved and take priority. No automatic sending or drafting is enabled.

Native automation health reports style-learning status, timestamps and sample count without style text or message content. A configured writing profile whose learning check is older than48hours requires attention. Sparse Sent activity reports awaiting samples rather than inventing a learned habit.
