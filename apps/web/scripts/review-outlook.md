# Read-only Outlook review

From a configured server checkout, run only under the existing trusted application identity.

```sh
pnpm -F inbox-zero-ai exec tsx scripts/review-outlook.ts "$MAILBOX" "$PROVIDER_OBJECT_ID" "$RESPONSE_CATEGORY"
```

Supply the primary address, Microsoft object ID and existing response category independently. No access token belongs in arguments. The report requires the normal Microsoft connection and application database. It uses no external task manager, model, ticket lookup, Redis job or scheduler. Do not publish its JSON. It includes internal item identifiers, time and decision metadata. The reader verifies the profile at both ends, requests immutable IDs and refuses incomplete or oversized responses. It does not refresh authorization, backfill or act on messages.

The rolling start is the later of 30 days ago and creation of the oldest currently enabled rule. This is only a proxy for the start of automation. Provider reads and database queries are separate snapshots. Gaps are missing decisions among surviving non-draft, non-self inbound copies, including Junk and Deleted. A matching Internet Message-ID identifies a possible counterpart. Never retry a send based on this output.

- `digest` groups review candidates. Open flags and the response category survive later correspondence. Sender importance and historical stars are weaker signals. Repeated contact and relocated attachments receive priority. Sender diversity limits the short list to six entries per routine section, except unread direct Inbox mail. Check `overflow` and `attention` for the longer record. Later sent mail is conversation evidence only.
- `forwards` checks a single recipient and the recorded sent ID. No acknowledgement is synthesized. The CLI has no ticket receipt source. Only a separate trusted verifier could supply attested receipts to the pure function. Repeated conversation and destination pairs prompt review and never trigger a resend or suppression.
- `learning` proposes review of distinct corrections across conversations at least 24 hours apart. Ten or more events connected by gaps of up to 30 minutes form an excluded sweep. A 30-day review date is advisory. No stored exclusions change.
- `errors` includes historical error and applying records beyond the mail window. Health reports historical error counts separately from recent incidents. They are not proof of unresolved work.

Run the reader, mailbox-review, review-outlook and automation-health unit suites before staging. Exercise authorization expiry, paging, restart, subscription renewal and isolated restore before operational use. Reverting the code removes the command and additive diagnostics. There are no migrations.
