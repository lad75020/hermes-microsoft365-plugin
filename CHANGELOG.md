# Changelog

This file records historical changes. For current behavior and host compatibility,
see the [documentation index](README.md#documentation).

All notable changes to this project are documented here.

## [Unreleased]

### Compatibility

- Remove the Hermes upper version limit while retaining the `0.21.3` minimum. Python 3.14 remains supported; Python 3.15 is outside the declared range.

### Security

- Refresh vulnerable runtime and audit-tool transitive dependencies in `uv.lock`, and update the test-only FastAPI pin to permit patched Starlette releases. Runtime Graph SDK pins remain unchanged.
- Normalized read results no longer carry `@microsoft.graph.downloadUrl` or other capability URL annotations, so a drive metadata read cannot expose a pre-authenticated download link.
- Inbound Teams Activities must match the signed `serviceUrl` claim, be on the `msteams` channel and, when the key set publishes endorsements, be signed by a key endorsed for it (`403` otherwise). A malformed `nbf` is a `401`.
- Pre-authenticated upload and download URLs must pass one destination allowlist (HTTPS, port 443, no userinfo, Microsoft service hosts) and are excluded from HTTPX request logs.

### Fixed

- Correct the CI host-ref secret-scan allowlist pragma and stale upload execution documentation; document the dashboard host-access boundary and the reviewed PyJWT 2.15.0 security floor.
- The dashboard router loads under Hermes' top-level file loader (it previously failed on a relative import and never mounted).
- Planner `due_date_time` and `start_date_time` reach the request (create silently dropped them; update always refused them). Create refuses any field the serializer would drop.
- To Do due dates always carry `timeZone: "UTC"`.
- Failed writes report `retryable: false`, and ambiguous failures add `outcome_unknown: true`, instead of inviting the model to resend.
- SDK caller argument binding is checked before invocation, so a provable pre-send call-shape failure no longer claims the write may have taken effect. Failures after invocation remain conservatively ambiguous.
- The Graph middleware pipeline runs again, with SDK retry and redirects disabled; request URLs no longer contain a double slash.
- Delegated mode reuses one device-code credential per profile identity and restores its account record across restarts instead of prompting on every call.
- Delegated preflight requires `tenant_id` and `client_id`; dashboard, preflight and desktop show delegated scopes (not application roles) in delegated mode.
- Normalized results share one total output budget with explicit `[TRUNCATED]` markers.
- SharePoint write read-back compares equivalent UUIDs, timestamps and numbers as equal.
- Teams inbound deduplication is scoped per tenant and conversation; static signing-key iterables survive more than one request; registered-dispatch JSON replies are reported as delivered; a reply whose route was rebound after admission is refused; `mark_delivered` takes the delivery lock.
- Upload sessions recover from ambiguous fragment failures by reading session status, parse `nextExpectedRanges` strictly, stream fragment responses under a 64 KiB cap, and keep fragments below 60 MiB. Upload read-back is tied to the committed id and version and never confirms on size alone.
- Download deadlines start before the request and bound each read; a malformed `nextLink` keeps the already fetched page.

### Added

- Six opt-in SharePoint list, column, and item write actions in `microsoft365_sharepoint`,
  with host approval and separate read-back. Item reads expose Graph ETags for
  conditional item updates and deletes.

- **Bounded-streaming small-file download.** `onedrive.download_files`/`sharepoint.download_files`
  now actually transfer bytes for files at or under the 2 MiB small-file budget
  (`download_range.SMALL_DOWNLOAD_BUDGET_BYTES`): authenticated metadata pins the item's
  id/eTag, the preauthenticated `@microsoft.graph.downloadUrl` is fetched through a separate
  `httpx` client carrying no Graph auth header, no cookies, no ambient proxy config
  (`trust_env=False`) and no redirect following (`follow_redirects=False`), a whole-window
  `Range` request must come back `206` with a matching `Content-Range` (a `200` is refused,
  not silently accepted), the byte budget is enforced both on a declared `Content-Length` and
  live during the streamed read (a chunked or lying body is aborted mid-stream), and the
  metadata is re-read after the transfer to refuse a result whose id, eTag or size changed.
  Anything above the small-file budget still fails closed with `download_range_not_implemented`
  until a bounded host artifact sink exists to carry a larger file without fully buffering it.
- **Delegated authentication.** Device-code OAuth as a first-class auth mode alongside
  application credentials, with a token cache protected by the operating system; an
  unencrypted cache is refused. Delegated scopes are derived from the enabled capability set,
  and application credentials are never read on the delegated path.
- **Resumable upload sessions.** Transfers above the 10 MiB simple ceiling run through Graph
  upload sessions with aligned 320 KiB fragments, explicit byte ranges, `nextExpectedRanges`
  resume and a bounded attempt budget. A session that stops making progress is reported as
  `upload_session_incomplete` rather than assumed complete. The fragment budget scales with the
  payload (`ceil(total / chunk_size)` plus a small slack) instead of a fixed count, so a
  legitimate large session is never cut short, and a `202` that names no usable range is a
  reported failure instead of a silent re-upload from byte zero.
- **Post-write reconciliation.** Every confirmed write is re-read and reported as `confirmed`,
  `mismatched` or `unverified`; `mismatched` is never repaired or silently retried, and
  `unverified` is never promoted to `confirmed`. The verdict publishes `compared`, the exact
  fields it checked, so a narrow check cannot pass as a broad one: `outlook.create_draft`
  compares subject, body and each recipient list, `calendar.create_events` compares subject,
  body, start/end, location, the all-day flag and attendee addresses, and an upload is confirmed
  against the item the session committed -- which makes a `rename` confirmable instead of
  reading the stale requested path. Callers may opt out explicitly with `verify: false`.
- **All twelve writes promoted to executable operations**: `outlook.create_draft`,
  `outlook.send`, `calendar.create_events`, `calendar.update_events`, `sharepoint.upload_files`,
  `onedrive.upload_files`, `planner.create_tasks`, `planner.update_tasks`, and -- in delegated
  mode only -- `teams.send_messages`, `teams.send_chat_message`, `todo.create_tasks` and
  `todo.update_tasks`. Each call is approved by the host before dispatch, the final arguments are
  re-validated with the operation's own contract, and the mode matrix still withholds a write
  whose permission record cannot carry it.
- **Teams 1:1 chats.** `teams.list_chats`, `teams.read_chat_messages` and
  `teams.send_chat_message`, with `Chat.ReadBasic.All` and `Chat.Read.All` in application mode.
- **Authenticated inbound Teams activities.** A boundary that verifies the bearer token before
  reading the body, pins RS256 by name against algorithm confusion, checks audience, issuer and
  lifetime against an explicit clock and tolerance, projects the Activity onto a closed field
  set, and correlates identity by `(tenant_id, sender_id, conversation_id)` with bounded
  deduplication. Admitting an Activity can never send anything.
- **A Bot Framework webhook.** `microsoft365/teams_webhook.py` is a WSGI application (no new
  dependency) that serves one path, `POST` only, as JSON, with a required and bounded
  `Content-Length`, and renders the boundary's answer as a status code. Every distinguishable
  token failure leaves as the same anonymous `401`; a failure of ours is a retryable `500`; a
  failed reply is a `200` carrying the failure, because a `5xx` would provoke a redelivery that
  the duplicate guard would suppress anyway. Verified over a real TCP socket, not only through
  WSGI.
- **Operator-bound reply loopback.** A non-duplicate inbound decision becomes a reply whose
  destination comes from the operator's route and never from the Activity body, delivered only
  through the separately authorised send operation.
- **Explicit conflict policy** for drive writes: `conflict_behavior` of `replace`, `rename` or
  `fail`, with the boolean `overwrite` retained as a deprecated alias in both directions.
- **Fail-closed user boundary.** User-scoped operations without a configured `user_id` fail with
  `configuration_error` instead of trusting a `user_id` from the payload.
- **A sanitized tenant smoke runbook** covering configuration, minimal reads, large transfers,
  reversible writes, delegated auth and the Teams inbound loop, with per-status triage and an
  explicit statement of what the evidence does not prove.
- **Cross-layer drift guards.** Tests that read the handler modules as source and fail when a
  handler consults an argument the contract does not declare, when a write honours `verify`
  without publishing it, when a status carries a documented action but is never emitted, when
  the runbook triages a failure the code cannot produce, or when the docs name an operation
  that is not in the registry.

### Changed

- **Writes are enabled.** The product decision that withheld every write pending a host release
  was taken: all twelve writes are executable, in the authentication modes whose permission
  record can carry them. The plugin-side protections that remain: the `pre_tool_call` hook asks
  the host for an approval decision on every write, the dispatch path re-validates the final
  arguments with the operation's contract and re-evaluates executability against the configured
  mode, and every confirmed write reports what it could and could not check. Binding an approval
  to the final arguments after modifier hooks is a host responsibility. See the
  [current host approval guidance](docs/hermes-core-approval-fix.md).
- `teams.read_chat_messages` is tenant-wide in application mode: `chat_id` is not bounded by the
  configured `user_id`, so `Chat.Read.All` lets an enabled installation read any chat in the
  tenant. This is documented as an explicit scope decision rather than a user-bounded read.

### Fixed

- An unreachable JWKS endpoint was reported as an authentication refusal, telling Bot Framework to
  stop retrying and silently dropping a legitimate message. Failures of ours are now
  `configuration_error`; failures about the token stay sanitized `401`s.
- The endpoint read its body by asking the stream for the maximum body size, which under WSGI
  blocks until the peer closes the connection. The reader now asks for exactly `Content-Length`
  bytes, the only delimiter a request body has.

- `verify` on `outlook.create_draft` was honoured by the handler but never declared by the
  contract, so the documented opt-out was refused.
- The deprecated `overwrite` alias was honoured by the upload handler but rejected by the
  contract, so the documented backwards compatibility never worked. Passing `overwrite` and
  `conflict_behavior` together is now refused rather than letting one silently outrank the
  other.
- `download_file_auto` served declared-size downloads at or under the 10 MiB simple-transfer
  limit by issuing the content request directly. That guard was insufficient: a declared size
  does not bound how much the SDK's content builder buffers before the plugin can enforce any
  limit, so the path was replaced by the bounded-streaming transport described above.
- The upload session created its body with `@odata.conflictBehavior`; Graph's documented
  annotation is `@microsoft.graph.conflictBehavior`, and the default is `fail`. The requested
  conflict policy was therefore not applied. An upload addressed by an opaque `item_id` also sent
  the id itself as the item name, which Graph documents as update-only and can rename the item;
  the name is now sent only for path-addressed inserts.
- The download read had no total deadline: the transport timeout is per operation, so a
  server dripping a byte at a time could hold a synchronous handler indefinitely. The streamed
  read now carries one deadline from its first chunk, checked between chunks.
- `parse_content_range` tested with `isdigit` and then converted with `int`, so a header with a
  superscript digit raised `ValueError` out of the module; a malformed preauthenticated URL did
  the same through `urlsplit`; and any other unexpected transport failure escaped as a raw
  traceback. All three now leave as sanitized `DownloadRangeError`s.
- A handoff callback that re-entered the inbound registry (`bind`, `unbind`,
  `mark_delivered`, another `admit_activity`) deadlocked the request thread on the delivery
  lock it already held. It is now refused with `registry_reentered`, leaving the Activity
  retryable.
- A Teams message lost its body whenever it contained a newline, a tab or any other control
  character, and whenever it exceeded 4000 characters: the Activity was still admitted and
  marked delivered, so the retry was a duplicate and the message was gone. The body is now
  sanitized (newlines preserved, other control characters replaced), truncated past the limit
  with `text_truncated` reported, and identity fields stay strict.
- PyJWT's own `nbf`/`iat` checks ran with `time.time()` and zero leeway before the module's
  300-second leeway could apply, so a host clock a second behind refused every legitimate
  token as `invalid_token` -- and a 401 tells Bot Framework to stop retrying. The lifetime
  checks are now the module's, against one clock and one leeway; a token that is genuinely not
  valid yet reports `token_not_yet_valid`.
- A failed upload session was abandoned rather than cancelled: the preauthenticated URL was
  simply dropped, leaving Graph's partially uploaded temporary file until the session expired.
  It is now deleted best-effort (`DELETE`), and a failing cleanup can never replace the
  transfer's own error or reach a log.
- The reply status rendered into the webhook response was copied from the host's `send`
  callable, so arbitrary text could reach an HTTP body. Only a short lower-case taxonomy label
  is accepted now; anything else becomes `send_failed`.
- A host without the JWT verifier reported an authentication refusal for every token, which
  tells Bot Framework to stop retrying. A missing `jwt` is now a `configuration_error` (a
  retryable 500). The library itself stays host-provided on purpose: the older CI host (Hermes 0.21.3) requires
  `PyJWT==2.13.0`, whose reviewed advisories require at least 2.15.0 to clear, and pinning a
  patched version in the plugin would conflict with that host. See known limitations.

- `validation.check` refused an unsupported authentication mode but not a non-executable
  operation, so the "second wall" documented for the dispatch path did not exist in delegated
  mode. It now refuses a non-executable operation with the same message the dispatch path
  returns, and the registered tool and the dispatch seam report one identical payload for that
  verdict.

- The download budget was enforced on a body `httpx` had already decompressed: a 2 MiB budget
  could be made to buffer tens of MiB from a ~64 KiB gzip carrier. The transport now asks for
  `Accept-Encoding: identity`, refuses any other `Content-Encoding` before reading, and reads in
  fixed chunks, so the ceiling applies to the bytes actually buffered.
- Both `download_files` contracts declared a `range_size` argument that the handler ignored: a
  caller asking for a ranged read got the whole file -- or a refusal -- with no signal that the
  argument was dropped. The argument is gone until a ranged transport is wired, and a drift test
  now checks that every declared read argument is actually read by a handler.
- The reconciliation of a renamed upload read the *requested* path, which after a rename holds
  the pre-existing file: a successful rename could be confirmed against the wrong item, or
  reported as an incident. It now reads the item the session committed.
- The upload payload was decoded once to measure it and again to send it, with the measuring
  decode unbounded. The strategy now reads the exact decoded length from the encoded text and the
  payload is decoded once, under the bound of the path that sends it. A zero-byte upload is
  accepted again.

## [0.1.0a4] - 2026-09-17

- Added sanitized GraphError envelopes at registered dispatch.
- Added bounded retry for idempotent reads only; writes remain single-attempt.
- Exposed strict discriminated operation schemas with runtime-matching limits.

## [0.1.0a3] - 2026-09-17

- Enforced single-user resource boundaries and redacted preflight identifiers.
- Added endpoint-derived preflight requirements and Planner-only diagnostics.
- Added CI quality gates, coverage baseline, support policy, and operational runbooks.

## [0.1.0a2] - 2026-09-17

- Refreshed endpoint-level Microsoft Graph permission evidence without promoting any
  claim to remote verification.
- Expanded adversarial approval and read-to-write mutation coverage.
- Added bounded streaming for simple drive downloads.

## [0.1.0a1] - 2026-09-17

- Established the offline-verified standalone Microsoft 365 Graph plugin foundation.
- Added strict capability validation, operation registry reporting, bounded file transfer,
  paging, and typed SDK request contracts.
- No Microsoft 365 tenant was contacted; the catalog entry is proposed in upstream PR
  #114530, and this pre-release makes no signature, tenant, or production support claim.

[Unreleased]: https://github.com/fabiomotta0311/hermes-microsoft365-plugin/compare/main...HEAD
[0.1.0a4]: https://github.com/fabiomotta0311/hermes-microsoft365-plugin/releases/tag/v0.1.0a4
[0.1.0a3]: https://github.com/fabiomotta0311/hermes-microsoft365-plugin/releases/tag/v0.1.0a3
[0.1.0a2]: https://github.com/fabiomotta0311/hermes-microsoft365-plugin/releases/tag/v0.1.0a2
[0.1.0a1]: https://github.com/fabiomotta0311/hermes-microsoft365-plugin/releases/tag/v0.1.0a1
