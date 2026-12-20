# Verified forwarded requester, version 1

The original Reply-To remains routing metadata. It is not requester identity.

The Microsoft producer is opt-in per forwarding route. It fetches the original message
from the connected account, requires one sender matching From in an allowed domain,
one Exchange Organization AuthAs=Internal, one configured CrossTenant ID and one
Organization AuthSource under prod.outlook.com. It verifies the connected mailbox with
Graph /me, fetches that same immutable original as MIME and checks its From/Message-ID.
For a configured destination, mixed recipients or missing, duplicate, anonymous,
wrong-tenant or ambiguous evidence stop the forward. Before submission the producer
checks the saved recipients and reads back the exact envelope bytes. Other destinations
retain ordinary forwarding. Subject, body and Reply-To never grant identity.
This relies on Exchange's authenticated transport and header firewall. Trusted
inbound connectors must not misclassify anonymous/external mail as internal.

The producer attaches application/vnd.aatuti.requester+json, named
aatuti-requester-v1.json, through the existing Graph draft-attachment writer. Its JSON
contains payload (standard base64 of UTF-8 JSON) and signature (lower-case hex HMAC-SHA256
over UTF-8 `aatuti-forward-v1\n` followed by that exact base64 string). The signed payload
has exactly v=1, kid, integer iat (UTC epoch seconds), forwarder, recipient, requester,
source_id and mime (standard base64 of the original MIME bytes). Configuration secrets
are server-only, at least 32 characters, never model-visible or carried in the message.

Odoo accepts one envelope only, up to 40 MiB, with a known key ID, the configured alias
destination and trusted outer From. It allows at most 300 seconds clock skew and 24 hours
age. The signed MIME From must equal the signed requester, and its Message-ID must equal
source_id. Exactly one active internal user in the allowed domains must match.

Odoo then parses and routes the signed original through stock mail.thread, using only
the configured alias as recipient. Unsigned outer content and original To/Cc/Bcc are
not copied into the credited message. Reply-To is set to the verified requester. The
delivery Message-ID is `<aatuti-forward-SHA256@requester.invalid>`, where SHA256 is over
the UTF-8 forwarder, recipient and source_id joined by NUL bytes. Stock gateway duplicate
and concurrency protection therefore also applies to rewrapped outer forwards.

Routes must match the configured alias/model. Existing-thread routes must still match
the alias's many-to-one defaults, preventing a signed support message from crediting
another team's thread. Invalid or unconfigured envelopes retain stock outer-message
behaviour, without requester promotion. Existing trust/domain settings alone cannot
enable this version. Ordinary direct mail is unchanged.

The producer refuses verified originals over 22 MiB and envelopes over 40 MiB before
creating a forward, leaving an explicit failed action rather than a wrongly attributed
ticket. Large supported envelopes use the existing Graph upload-session writer. They must still
fit the receiving mailbox and the 40 MiB receiver bound; exceeding a transport/size limit
does not grant identity. Production acceptance must include representative attachments
and tenant connector/header-firewall policy. No raw MIME or signing secrets belong in
repository evidence or general logs.

Public provider references:
- https://learn.microsoft.com/en-us/exchange/header-firewall-exchange-2013-help
- https://techcommunity.microsoft.com/blog/exchange/demystifying-and-troubleshooting-hybrid-mail-flow-when-is-a-message-internal/1420838/
