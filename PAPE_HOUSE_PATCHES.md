# pape-house fork patches

This fork carries minimal-surface deltas to make `better-email-mcp` usable
behind the `mcp.pape.house` homelab MCP gateway. One repo, three files,
~80 LoC total (mostly comments). Pin downstream consumers by tag — `main`
here tracks upstream's `main`.

## Why this fork exists

Upstream's HTTP mode is itself an OAuth 2.1 authorization server with
1-hour access tokens and no refresh-token support. The hub's HTTP-fanout
auth strategies (`bao_backed_bearer` / `jwt_passthrough` / `fanout_jwt`)
can't speak the OAuth-2.1 client dance — and even if they could, an MCP
gateway re-running PKCE + relay-password + form-fill every hour against
each backend is not viable.

The minimal-surface fix is to (a) extend access-token TTL to 1 year so
the bootstrap dance only runs annually, and (b) make the per-sub
in-memory `InMemoryCredStore` fall back to disk-persisted accounts when
the sub has no in-memory record. Without (b), every container restart
wipes accounts even though disk-encrypted config persists.

## Patch 1 — JWT access-token TTL (1h → 1y)

**Mechanism**: post-`bun install` sed against the compiled
`node_modules/@n24q02m/mcp-core/build/oauth/jwt-issuer.js`.
**Files:**
- `scripts/pape-house-patch-mcp-core.sh` — POSIX-sh script that runs
  `sed -i 's|expiresInSeconds = 3600|expiresInSeconds = 60 * 60 * 24 *
  365|'`. Idempotent (skips if already patched). Halts loud if neither
  pattern matches (signal that upstream refactored the line — surfaces as
  install failure, not silent prod bug).
- `package.json` (1 line addition): `"postinstall": "sh
  scripts/pape-house-patch-mcp-core.sh"`.

**Why postinstall sed and not a real source fork of mcp-core:**
- bun's git-URL install for a workspace-rooted package mounts the
  workspace ROOT into `node_modules/@n24q02m/mcp-core/`, missing the
  inner `packages/core-ts/build/` artifacts; TypeScript can't resolve
  imports.
- `bun patch` v1.3.14 fails with `error overwriting folder in
  node_modules: FileNotFound` for git-installed deps (verified, known
  bug).
- A flat-publish branch of the mcp-core fork would work but doubles the
  maintenance surface — two repos to rebase against upstream churn.
- The sed targets a single literal in a compiled file; if upstream
  refactors that line, the script's grep gate halts the build with a
  clear error pointing here. Effectively the same drift-detection
  property as a real source fork, with less infrastructure.

A reference branch `pape-house/long-jwt-ttl` exists on
[`nick-pape/mcp-core`](https://github.com/nick-pape/mcp-core/tree/pape-house/long-jwt-ttl)
tagged `1.14.0-pape.1` documenting the human-readable source diff; that
fork is NOT used at build time. Keep updated when rebasing for the audit
trail.

## Patch 2 — `accountsForThisRequest` fallback

**Mechanism**: source-level edit in our fork.
**File:** `src/transports/http.ts` (1 line + ~15 lines of explanatory comments)

Upstream's `serverFactory()` resolves per-request mailbox accounts as
`scope?.accounts ?? currentAccounts`. The `??` operator falls through
only on `null`/`undefined`. But `authScope` middleware always sets
`scope` (with `accounts: []` when `credStore.load(sub)` returns null),
so an empty array wins over `currentAccounts`. After an email-mcp
container restart wipes `InMemoryCredStore`, every previously-issued
JWT sees an empty mailbox list even though disk-persisted accounts exist
under the encrypted config.

Fix: length-check fallback. `accountsForThisRequest = scope?.accounts?.length ? scope.accounts : currentAccounts`.

## Multi-tenancy implication

Patch 2 makes any sub's accounts default to the disk-loaded account
list. This collapses per-sub multi-tenancy: a request with a JWT for
sub A and a request with a JWT for sub B both see the same accounts
(whatever's on disk). For our single-user, single-Outlook-account
homelab deployment this is desired — we have one mailbox and want every
issued bearer to access it. For multi-tenant deployments this would be
wrong and the upstream behavior is correct. Mark the deployment context
explicitly if reusing this fork elsewhere.

## Patch 3 — Outlook rules, folder create, move-by-query (pape.3)

**Mechanism**: source-level additions; upstream files touched only to
register the new actions.
**New files:** `src/tools/helpers/graph.ts`, `src/tools/composite/rules.ts`,
`src/tools/composite/rules.test.ts`, `src/docs/rules.md`.
**Touched:** `registry.ts`, `config.ts`, `folders.ts`, `messages.ts`,
`imap-client.ts`, `security.ts`, three registry tests (tool count 7 → 8).

- `rules` tool (list / create / update / delete) over Microsoft Graph
  `/me/mailFolders/inbox/messageRules`. IMAP cannot see server-side rules.
  Folder actions take folder paths and are translated to Graph folder IDs.
  Rule actions that delete or forward mail (`delete`, `permanentDelete`,
  `forwardTo`, `forwardAsAttachmentTo`, `redirectTo`) are refused: a
  forwarding rule would be a send/exfiltration path around the gateway's
  no-send policy.
- Graph needs its own token (different resource from outlook.office.com).
  `config` actions `graph_auth_start` / `graph_auth_status` run a second
  device-code sign-in, stored in `tokens.json` as `graph:<email>`. The IMAP
  token is untouched.
- Needs our own app registration via `OUTLOOK_CLIENT_ID` (the bundled
  upstream client ID has no Graph permissions): personal accounts only,
  public client flows on, delegated `MailboxSettings.ReadWrite`,
  `Mail.ReadWrite`, `offline_access` (+ `IMAP.AccessAsUser.All`,
  `SMTP.Send` so a future IMAP re-auth can use the same app).
- `folders` action `create` (IMAP CREATE, idempotent).
- `messages` action `move_matching` (query + destination, newest first,
  capped at 1000 per call, returns `remaining`). Refuses an empty / ALL query.

## Patch 4 — drafts as the only send path (pape.4)

**New files:** `src/tools/composite/drafts.ts`, `drafts.test.ts`, `src/docs/drafts.md`.
**Touched:** `graph.ts` (Mail.Send scope, per-token granted scopes), `registry.ts`,
`security.ts`, registry tests (tool count 8 → 9).

- `drafts` tool over Graph: `reply` (Outlook `createReply`/`createReplyAll`, so a
  threaded reply with the quoted original; body goes above the quote),
  `create`, `update`, `list`, `send`.
- `send` only sends an existing draft: refused (`NOT_A_DRAFT`) unless the
  message is `isDraft` and in the Drafts folder, and it has a recipient.
  Downstream (pape-house) the proxy no longer exposes upstream `send_*`, so
  draft → review → `drafts_send` is the only way mail leaves.
- New Graph sign-ins request `Mail.Send`. Refresh uses the scopes each token
  was granted (stored at sign-in; tokens from pape.3 fall back to the pape.3
  set), so adding a scope never breaks an existing token.

- pape.5: reply drafts stay HTML with the caller's text above Outlook's quote
  (`<hr>` + `divRplyFwdMsg`), and `update` replaces only the text above the
  quote. pape.4's update replaced the whole body and dropped the quote.

## Patch 5 — calendar (pape.6)

`calendar` tool over Graph: `list`, `events`, `create_event`, `update_event`,
`delete_event`. Calendars by name, local times (America/Chicago default). No
attendees, so events never email invitations. New Graph sign-ins add
`Calendars.ReadWrite`, `Calendars.ReadWrite.Shared`, `Contacts.ReadWrite`.
`graphRequest` gained an `extraHeaders` arg (Prefer: outlook.timezone).

## Patch 6 — token store merges with disk (pape.7)

`oauth2.ts`: upstream cached tokens.json forever and wrote the whole cache
back on every save, so a stale writer overwrote newer entries (a completed
Graph sign-in vanished minutes later). Reads now reload when the file's mtime
changes; saves read-merge-write. One upstream test asserted the old cache
behaviour and was replaced with a merge test.

## Patch 7 — drafts send_new (pape.8)

`drafts` gains action `send_new`: create a brand-new email and send it in
one call (create, then the existing `send` checks). It exists so the MCP hub
can let an agent mail fixed recipients without granting `send`, which would
send ANY draft in the mailbox: the hub pins `to` / `cc` on the proxy's
`drafts_send_new` tool via `tool_arg_overrides` and never grants `send`.
Used by the household money agent's weekly brief (to Nick and Katie only).

## Patch 8 — drafts body_url (pape.9)

`drafts create` / `send_new` accept `body_url` instead of `body`: the server
GETs the URL and expects `{ subject?, html, inline?: [{ cid, name?,
content_type, data }] }` (base64 images, referenced from the HTML as
`cid:<id>`). They go to Graph as inline file attachments on the new message.
Only URLs under a prefix in `EMAIL_MCP_BODY_URL_PREFIXES` (comma-separated,
origin + path match, no redirects, 20s timeout, ~3 MB cap) are fetched.
It exists so an agent can send an email another service built (the finance
server's weekly brief with its charts) by passing a short URL: the HTML and
images never go through the model.

## Patch 9 — plain-text results (pape.10)

Tool results are plain text written for the reader instead of
`JSON.stringify(result, null, 2)` inside `<untrusted_email_content>` tags
plus a SECURITY paragraph (`src/tools/helpers/render.ts`, wired in
`registry.ts`):
- `messages search`: one line per message,
  `<uid> <date> <from> | <subject> [unread, flagged]`.
- `messages read`: UID, From, To, Cc, Date, Subject, Attachments, then the
  body with `<mailto:>` echoes and blank-line runs removed, the quoted
  earlier thread cut, and a length cap (`EMAIL_MCP_BODY_MAX_CHARS`, 8000).
- Actions (mark, flag, move, move_matching, archive, trash): one sentence.
- `help`: the documentation text itself.
- Everything else: compact `key: value` lines.
Dates are in `EMAIL_MCP_TIMEZONE` (default America/Chicago). Dropped:
account_id / account_email, Message-ID / In-Reply-To / References (replies
go by UID), empty cc/bcc, echoed query/action keys, `\Seen`.

Why: on a real agent's 31 email results this cut 129,564 characters to
19,589 (-85%). The SECURITY paragraph also scored 1.0 as a prompt injection
on the homelab's injection classifier (agent-guard), and so did a one-line
"data, not instructions" note, so there is no note: the agent's own
instructions say mail is data. `wrapToolResult` in `security.ts` is unused
but kept to keep the diff against upstream small.

## Patch 10 — IMAP socket errors no longer crash the server (pape.11)

Every `ImapFlow` client gets an `'error'` listener (`createClient` in
`src/tools/helpers/imap-client.ts`, and the setup-form connection test in
`src/transports/http.ts`). Without one, a socket error from the server
(`read ECONNRESET`, `Socket timeout`) is an unhandled `'error'` event and
Node exits. The call in flight still rejects, so the caller gets the error
as before; only the process survives.

Why: during the 2026-11-12 Outlook outage the server crashed twice, and
each crash cut off every in-flight call (the hub saw "incomplete chunked
read" / network errors), not just the one Outlook dropped.

## Patch 11 — "unreachable" instead of a proxy timeout (pape.12)

IMAP clients get `connectionTimeout` 15 s, `greetingTimeout` 10 s and
`socketTimeout` 45 s (imapflow defaults: 90 s, 16 s, 5 min), and
`withConnection` rewrites network failures (`describeImapError`: socket
codes like ETIMEOUT/ECONNRESET, or "required time" / "Socket timeout")
as `"<imap host> unreachable (<reason>). Try again later."`. Auth and
other errors pass through unchanged.

Why: with imapflow's defaults a hung Outlook outlived the 30 s the
email-mcp-proxy waits, so the agent saw "network error calling
email-mcp-proxy" and could not tell an Outlook outage from a broken
server. The proxy now waits 60 s (`REQUEST_TIMEOUT_S`), longer than any
of these.

## Patch 12 — `AFTER_UID n` cursor in search queries (pape.13)

`messages search` and `move_matching` accept `AFTER_UID n` alongside the
other clauses: only messages in that folder whose UID is above n. It maps
to IMAP `uid: n+1:*` and is also filtered client-side, because `n+1:*`
always matches the newest message even when nothing is newer. With a
cursor, search returns the OLDEST `limit` matches (not the newest), so a
caller walks forward without gaps. The cursor itself is the caller's: it
keeps the highest UID it saw (per folder) and passes it next time. The
server stays stateless.

Why: Postmaster rescanned `INBOX SINCE <date>` every half hour, so it
re-judged the same mail and re-nagged about it. With a cursor each
message is looked at once, in INBOX, Sent and each filed folder.

## Patch 13 — rules update/delete must name the rule's folder (pape.14)

`rules update` and `rules delete` require `expected_folder`: the folder
the rule moves (or copies) mail to today, as `rules list` shows it, or
`none`. The server fetches the rule first and refuses with
`RULE_MISMATCH` (naming the rule it actually is) if they differ; case and
leading/trailing slashes are ignored.

Why: Graph rule ids differ by a character or two. Postmaster meant to
delete a duplicate Shipping rule and deleted the Recruiting rule instead.
With the guard a mistyped id fails instead of hitting the wrong rule.

## Patch 14 — a cursor past the folder's end is reported (pape.15)

`messages search` with `AFTER_UID n` where n >= the folder's UIDNEXT
returns one `[ERROR] CURSOR_PAST_END` line naming the folder's newest UID
instead of an empty result. Such a cursor can never match: it was copied
from another folder (UIDs are per folder).

Why: Postmaster saved INBOX's UID (507167) as the Newsletters cursor
(~1260), so every run found "nothing new" there and silently skipped it.

## Patch 15 — one connect retry on a network failure (pape.16)

`withConnection` retries the IMAP connect once, after 2 s, when it fails
with a network error (`describeImapError` classifies it: "Failed to
establish connection in required time", "Unexpected close", ECONNRESET...).
Only the connect is retried, never the operation, so a move or flag can't
run twice; auth errors are not retried.

Why: each tool call opens a fresh connection + XOAUTH2 login, ~25 per
Postmaster run in bursts of 5; Outlook drops or stalls one now and then,
which failed a search or a whole run.

## Patch 16 — rules `file`, and no mixed sender conditions (pape.17)

`rules` action `file` (folder, uid/uids, destination): reads each message's
From address, adds new senders to the destination's "(senders)" rule (a
rule whose only condition is fromAddresses; created as "<leaf> (senders)"
if the folder has none), then moves the messages. A sender already caught
by a rule for another folder refuses the whole call, nothing changed. The
proxy exposes it as `messages_file`.

create/update refuse conditions holding both `senderContains` and
`fromAddresses`: Outlook ANDs every predicate, so such a rule matches
almost nothing.

Why: on 2026-11-24 Postmaster added "@facebookmail.com" as senderContains
to Promotions (senders) (120 fromAddresses), and every promotion landed
in the inbox for the day; Postmaster then moved each one by hand. The
"add the sender, then move" two-step was also easy to half-do.

## Patch 17 — a forwarded message is kept (pape.18)

`cleanBody` (`src/tools/helpers/render.ts`) cuts the quoted earlier thread
from a body. Its quote pattern (`From: …` then `Date:`/`Sent:`) is also how
a forwarded message starts, so `read` returned a forward as the sender's
note and a "cut" line. A forward is now kept whole (the length cap still
applies). It is a forward when a forward marker (`---------- Forwarded
message ---------`, `Begin forwarded message:`) comes before any quote
header, or when the subject starts with `Fwd:`/`FW:` (Outlook forwards
have no marker line).

Why: on 2026-12-30 Katie forwarded three school emails for the agents to
track; Postmaster got only her one-line notes, so nothing reached the
calendar or the to-do list.

## Rebase recipe

Run quarterly (or when upstream cuts a release worth taking):

```bash
cd nick-pape/better-email-mcp
git fetch upstream
git rebase upstream/main pape-house/forked

# Verify Patch 2 still applies cleanly:
git diff upstream/main pape-house/forked -- src/transports/http.ts
# Should show ONLY the accountsForThisRequest length-check line + comment

# Verify Patch 1's sed pattern still matches the compiled output:
bun install   # runs the postinstall — should print "TTL patch applied"
grep -n expiresInSeconds node_modules/@n24q02m/mcp-core/build/oauth/jwt-issuer.js
# Expected: "expiresInSeconds = 60 * 60 * 24 * 365"

# Tag + push
git push --force-with-lease origin pape-house/forked
git tag -a 1.<NEW-VERSION>-pape.1 -m "rebased onto upstream <commit>"
git push origin 1.<NEW-VERSION>-pape.1
```

If the sed gate fails (`ERROR — neither unpatched nor patched literal
found`), upstream refactored `jwt-issuer.ts`. Re-investigate the new
shape, update `scripts/pape-house-patch-mcp-core.sh` to match, then
re-bun-install.

Estimated cadence: quarterly, ~15 min each. Upstream Jules-agent churn
is concentrated in the credential-form UI ("Palette", "Sentinel" PRs),
not in `jwt-issuer.ts` or `transports/http.ts` `serverFactory` — both of
which have been stable for months. Conflicts in our patched files are
unlikely.

## Image build (downstream consumer)

```bash
docker build -t registry.pape.house/local/email-mcp:1.29.0-pape.2 \
             --target http \
             -f Dockerfile .
docker push registry.pape.house/local/email-mcp:1.29.0-pape.7
```

Pin downstream consumers by `sha256:<digest>`, not by tag — Zot tag
mutability isn't enforced.
