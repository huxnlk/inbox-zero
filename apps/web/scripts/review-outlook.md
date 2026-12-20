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

## In-app Microsoft review

Open Mailbox review from the Microsoft account sidebar. The signed-in account and the requested scope must match. The server gets the address and provider identity from the authenticated account. The review fetches subject metadata for links to Mail. Opening a conversation uses normal Mail behaviour. The review has no mutation controls. A failed refresh hides stale results. Review output is private. Do not cache it in shared infrastructure.

The default protected category is `Follow up`. A private account profile may override it with `respondCategory`. Forward status remains unconfirmed without a verified receipt. Learning shows repeated evidence for a person to inspect. No rule is published automatically.

## Recovery and review

In the open review, refresh runs every 15 minutes. Sync warnings include missing, unfinished, invalid and stale Inbox or Sent checkpoints. Permission indicators come from the current identity-matched Microsoft access token after a successful profile check. Opaque tokens show unknown. This is display evidence only. The follow-up list combines open thread trackers, flagged or response-category messages and direct Inbox conversations at least one day old. Review suggestions never resolve commitments automatically.

For Microsoft Inbox-only automation, direct replies with reply or reference headers stay in the Inbox during automatic folder moves. This includes automated replies with those headers. Outlook removals and replies to filed mail record feedback without making permanent sender changes. Earlier exclusions remain intact.

Use a single scheduler. An existing authenticated dispatcher can continue to call the Outlook reconciliation cron. For a standalone worker, disable the previous dispatcher first and enable `OUTLOOK_RECONCILE_SCHEDULER=true` on the worker consuming the reconciliation queue. It checks every minute with a four-minute Redis lease. Keep backup quiescence and health checks independent of dispatch. Test recovery with the old dispatcher stopped. On rollback, stop the internal timer before resuming the old dispatcher. Neither mode requires a task manager.

## Optional Outlook draft profile

The JSON file can hold a single profile or an array. All account IDs, provider object IDs and addresses must be unique. A missing account has no managed profile. Invalid or ambiguous files fail closed. Check the active profile for every enabled mailbox. Use the new and reply variants for that identity only.

Keep `OUTLOOK_DRAFT_PROFILE_FILE` unset until isolated acceptance. Point it at a private read-only JSON file outside the checkout available to both web and worker. Match `accountId`, `objectId` and `address` exactly to the account, Microsoft identity and primary address. Provide trusted `instructions`, CSS `style`, optional `avoid` substrings and distinct `new` and `reply` objects. Each contains trusted HTML with an outer Signature id, a unique `cid` referenced by the HTML and a base64 PNG in `png`. Forwards use the short reply signature. Never put real profile data in source or diagnostic output.

Verify saved copies in a disposable staging mailbox. Check logo rendering, quoted history, attachments, subject, all recipients, unread state and edits from a second client. Native reply creation and attachment updates are separate calls. A failure may leave a partial draft. Inspect Drafts before retrying. An unrecognised existing draft requires manual review. The composer may show the signature only after saving. Style guidance does not guarantee correct facts or approval to send.

Rollback by removing the profile setting from both processes and reverting the review change. Inspect any existing managed drafts before another edit. No database migration or mailbox cleanup is required by this feature.

## Configured requester forwards

Only explicitly configured requester destinations use the signed handoff. For those destinations, mixed recipients or missing identity proof stop the forward before draft creation. After upload, the sender checks the saved destination, empty Cc and Bcc, and the exact envelope bytes before submitting. A failed check can leave an unsent draft. Review the provider state before considering a retry. Keep the receiver's notification hold in place until requester, thread, team, followers and outgoing notifications are independently verified. A valid envelope proves neither ticket creation nor delivery. Unconfigured destinations continue to use the existing forward path.

Managed Outlook edits require a specific version. The active logo is identified separately from quoted logos. A missing content ID, changed message text, unexpected recipient, incomplete attachment page or changed non-inline file list fails readback. File name and size are metadata checks. They do not verify file contents. The approval and send process is separate from draft verification.
