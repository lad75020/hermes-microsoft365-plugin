# Review Handoff — hermes-microsoft365-plugin

> Historical review snapshot (2026-12-05). Findings, versions, and test counts below
> are not current status or deployment advice. Use the [current documentation](README.md#documentation)
> and [evidence packet](docs/evidence.md) for the checked-out implementation.

**Date:** 2026-12-05 · **Reviewer:** Hermes (default profile, desktop session) · **Status:** review complete, **no code edits made**
**Purpose:** self-contained handoff so a fresh session can pick up the fixes without re-deriving the review. All evidence below was produced by real commands/reads on this checkout; scratch artifacts may be pruned (24 h idle), so the load-bearing evidence is embedded inline.

---

## 1. Verdict

**no_ship — blocking issues found (2 × P1).** Confidence: high (both gates reproduced locally with CI-exact commands).

- Blocking definition used: the repository's own CI gates in `.github/workflows/ci.yml` (the `ci-gate` required check). **No `REVIEW.md`, `AGENTS.md` or `CLAUDE.md` exists** at repo root.
- The plugin's own security-critical logic (inbound Teams boundary, bounded transfer transports, dispatch/approval chain, secret handling, pagination, result sanitization) reviewed **clean** — no exploitable vulnerability found in plugin code.
- The blockers are supply-chain/CI: a malformed detect-secrets allowlist pragma introduced by the unpushed commits, and a committed lock pinning runtime dependencies with known advisories.
- Independent validation: **unavailable** — single reader, with command-level reproduction and a second self-pass over every candidate. Judgment-call findings (F4, F8) carry medium confidence for that reason.

### Correction to the chat report (important)
The chat report's F3 said `docs/known-limitations.md:129` claims "PyJWT ≥ 2.14 is sufficient". **That phrasing was wrong** (it came from a compacted summary, not the current file). The actual line 129 text acknowledges the host pin `PyJWT[crypto]==2.13.0` carries advisories "fixed in 2.14/2.15". The real, verified gap: **2.14.0 itself still carries PYSEC-2026-4141 and PYSEC-2026-4183 (fixed in 2.15.0)**, so "2.14" is not a clean floor. F3 is re-scoped below as a P3 documentation-precision finding. Everything else in the chat report was verified against the current tree before this handoff was written.

---

## 2. Repository state (verified 2026-12-05)

| Fact | Value |
|---|---|
| Path | `/Volumes/WDBlack4TB/Code/hermes-microsoft365-plugin` |
| Remote | `https://github.com/fabiomotta0311/hermes-microsoft365-plugin.git` |
| Branch | `main`, **ahead 3 / behind 0** vs `origin/main` |
| HEAD | `2435ab0 feat: add approved SharePoint list and item writes` |
| Unpushed commits | `2435ab0`, `0f8ca90 lists read`, `5f61d1b V23.6 FIx` (base: `03f81a5 fix: keep the JWT verifier host-provided…`) |
| Working tree | **40 modified, 8 untracked** (all 8 untracked are new test files) |
| Working diff size | 40 files, +1547 / −690 |
| Language / tooling | Python `>=3.11,<3.15`, uv project (`pyproject.toml`), pytest; local Python 3.13.9 |

Modified files: `CHANGELOG.md`, `docs/known-limitations.md`, and under `microsoft365/`: `client.py`, `dashboard/plugin_api.py`, `desktop/plugin.js`, `download_range.py`, `errors.py`, `execution.py`, `files.py`, `handlers/{files,planner,sharepoint,todo}.py`, `paging.py`, `preflight.py`, `reconciliation.py`, `registration.py`, `results.py`, `sdk_contract.py`, `teams_inbound.py`, `teams_loopback.py`, `teams_webhook.py`, `upload_session.py`, `validation.py`; plus 20 modified test files.

New (untracked) tests — **part of the change under review, all passing**:
`tests/test_dashboard_loader.py`, `test_delegated_credential.py`, `test_graph_transport.py`, `test_planner_todo_dates.py`, `test_results_hardening.py`, `test_teams_inbound_binding.py`, `test_transfer_hardening.py`, `test_write_outcome.py`.

> This handoff file itself is untracked. It is a review artifact, not plugin code — do not commit it unless Laurent asks.

---

## 3. Test evidence & environment reproduction

### What was run

1. **Bare** `uv run --extra test pytest -q` → **35 failed / 1730 passed**. Every failure was a missing Hermes-host import (`agent`, `hermes_constants`, `tools`) — environment gap, **not** plugin regressions.
2. **CI-equivalent** (host checkout on `PYTHONPATH`, `ruamel.yaml` added for the run, scratch `HERMES_HOME`):

```bash
cd /Volumes/WDBlack4TB/Code/hermes-microsoft365-plugin
HERMES_HOME=/Volumes/WDBlack4TB/.hermes/cache/scratch/m365-review-home \
PYTHONPATH=/Volumes/WDBlack4TB/.hermes/hermes-agent \
uv run --with ruamel.yaml --extra test pytest -q --tb=line
```

→ **1765 passed, 1 warning, 0 failed** (~23 s), including the 8 new test files.

- Host checkout used: `/Volumes/WDBlack4TB/.hermes/hermes-agent` (Laurent's local Hermes source). CI instead checks out pinned refs (see §4).
- Coverage gate (`--cov-fail-under=90`) was **not** re-measured in this review.
- Scratch dir `m365-review-home` exists under `/Volumes/WDBlack4TB/.hermes/cache/scratch/` (pruned after 24 h idle; recreate with `mkdir -p` if gone).

### CI gate map (`.github/workflows/ci.yml`, 168 lines)

| Step (lines) | What it does | Local status |
|---|---|---|
| Check the committed uv lock (41–44) | `uv==0.13.0`, `uv lock --check` | not re-run here |
| Install exact tested toolchain (45–72) | editable host `_upstream/hermes-agent` + `.[test]`; asserts exact versions: hermes-agent 0.21.3, msgraph-sdk 1.64.0, msgraph-core 1.5.1, azure-identity 1.26.0, kiota-abstractions/http/serialization-json 1.14.2, kiota-auth-azure/serialization-form/multipart/text 1.12.3 | local env differs (host checkout is newer); tests still green |
| 3.14 lane (73–84) | host ref `a6d60eda…` (v0.23.6), separate uv envs, `HERMES_TEST_PYTHONPATH` | **F1 lives on line 22 of this lane's matrix include** |
| pytest + coverage (85–91) | `--cov=microsoft365 --cov-fail-under=90` | 1765 passed locally; coverage not measured |
| Plugin validation (92–102) | `hermes_cli.plugin_validate`, `plugins doctor --ci` | not run here |
| Build + wheel smoke (103–109) | `compileall`, `uv build --wheel`, `scripts/release_smoke.py` | not run here |
| **Audit wheel env (110–117)** | clean venv + `pip-audit==2.10.1` + `pip install dist/*.whl` + `pip_audit` | **FAILS — F2** (runtime advisories in wheel closure) |
| **Secret scan (126–146)** | `detect-secrets scan --exclude-files '(_upstream\|\.venv\|venv\|dist\|build\|node_modules\|\.git)/'`; exits 1 on any finding | **FAILS — F1** (1 finding, ci.yml:22) |
| Diff hygiene (147–148) | `git diff --check` | not run here |
| `ci-gate` (154–168) | required check; fails unless whole matrix succeeded | will fail via the two gates above |

Default host ref for 3.11–3.13 lanes: `948e9706618220839a20c33c2fc5c19de074d835` (line 32, correctly pragma'd).

---

## 4. Findings (ranked)

### F1 — P1 · CI secret-scan gate fails: malformed allowlist pragma · Confidence: High

- **Where:** `.github/workflows/ci.yml:22` (introduced by the unpushed commits; `git show origin/main:.github/workflows/ci.yml | grep hermes-ref` → no match).
- **Current line:**
  ```yaml
              hermes-ref: a6d60eda2aa6d0bf59189a79647ca8e35600a141 # v0.23.6; pragma: allowlist secret
  ```
- **Mechanism:** detect-secrets only honors the pragma immediately after `#` (`# pragma: allowlist secret`). With `# v0.23.6; pragma: …` the 40-char hex SHA is flagged as `Hex High Entropy String`, and the CI step (ci.yml:136–144) exits 1 on any finding. Line 32's correctly-formed pragma is exempted — empirical proof the mechanism works and the defect is isolated to line 22.
- **Reproduce (CI-exact):**
  ```bash
  uv run --extra test detect-secrets scan \
    --exclude-files '(_upstream|\.venv|venv|dist|build|node_modules|\.git)/' \
    | python3 -c "import json,sys; print(json.load(sys.stdin)['results'])"
  # → {'.github/workflows/ci.yml': [{'type': 'Hex High Entropy String', 'line_number': 22, ...}]}
  ```
- **Fix (proposed, not applied):**
  ```yaml
              # v0.23.6
              hermes-ref: a6d60eda2aa6d0bf59189a79647ca8e35600a141 # pragma: allowlist secret
  ```
- **Acceptance:** the CI-exact scan above returns `{}` (0 findings). No other tracked file flags; `.env.example` is clean.

### F2 — P1 · Committed lock pins runtime deps with known advisories; CI wheel-audit gate fails · Security severity: HIGH · Confidence: High (presence) / Medium (exploit paths)

- **Where:** `uv.lock` (transitive pins). Audited with `uv run --extra test pip-audit --progress-spinner off` (full JSON was saved to `/Volumes/WDBlack4TB/.hermes/cache/scratch/m365-pip-audit.json`; may be pruned — table below is the extracted evidence).
- **Runtime vs scope** was verified via `importlib.metadata` requires-chains, not assumed:

| Package | Installed | Fixed in | Advisory IDs | Scope / required by |
|---|---|---|---|---|
| aiohttp | 3.14.3 | 3.14.4 | PYSEC-2026-4365, -4366, -4367, -4368, -4369, -4370, -4371, -4389, -4391, -4392, -4393, -4394, -4395, -4397, -4398, -4399, -4400 (17) | **runtime** — microsoft-kiota-authentication-azure |
| certifi | 2026.7.22 | 2026.10.18 | PYSEC-2026-4320 (compromised eMudhra intermediates chain to a bundled root — TLS trust) | **runtime** — httpx/httpcore/requests |
| pyjwt | 2.14.0 | 2.15.0 | PYSEC-2026-4141, PYSEC-2026-4183 | **runtime** — msal (azure-identity); also the inbound JWT seam's library |
| opentelemetry-api | 1.44.0 | 1.45.1 / 1.45.2 | CVE-2026-114603, CVE-2026-126360 (ReDoS via traceparent/tracestate) | **runtime** — kiota abstractions/http/auth-azure; **opentelemetry-sdk 1.44.0 pins api==1.44.0**, semantic-conventions too |
| multidict | 6.8.0 | 6.9.1 | PYSEC-2026-4244 (remote-driven memory leak) | **runtime** — aiohttp/yarl |
| starlette | 0.41.3 | 0.47.2+ (per advisory) | PYSEC-2026-161, -248, -249, -1941, -1942, -2280, -2281 (8 unique) | **test extra only** — fastapi 0.115.6; not in wheel env |
| filelock | 4.0.0 | 4.0.9 / 4.2.1 | CVE-2026-112907…112915, -112934…112940 (14) | **tooling only** — CacheControl, pip-audit's own dep; not shipped |
| msgpack | 1.2.2 | 1.2.3 | CVE-2026-114613 | **tooling only** — same |

- **Why CI fails:** the wheel-audit step installs `dist/*.whl` into a clean venv; every runtime row above is in the wheel's dependency closure, and `pip_audit` exits non-zero on findings. (Method note: the audit ran on the dev env incl. test extras; the runtime subset was confirmed via requires-chains, **not** by building a clean wheel venv — a pickup session can do the CI-exact wheel audit for 100 % certainty.)
- **Exploitability:** mostly conditional. aiohttp advisories are largely server-side; the plugin uses it as a client toward Microsoft endpoints (malicious/compromised endpoint or MITM preconditions). certifi is directly relevant to Graph TLS trust. PyJWT 4141 concerns the JWKS flow (plugin uses `PyJWKSet.from_dict` + manual kid selection, not `PyJWKClient`); 4183 concerns private OKP JWK import (plugin imports public keys only) — presence certain, direct exploit paths narrow.
- **Fix (proposed, not applied):** refresh transitive pins; direct pins stay untouched. The otel trio must move together:
  ```bash
  uv lock --upgrade-package aiohttp --upgrade-package certifi \
    --upgrade-package pyjwt --upgrade-package multidict \
    --upgrade-package opentelemetry-api --upgrade-package opentelemetry-sdk \
    --upgrade-package opentelemetry-semantic-conventions
  uv lock --check
  ```
  If a kiota/msal constraint blocks a fix version, bump the direct pin to the nearest compatible release rather than ignoring the advisory. Optionally bump the test-only `fastapi` pin for starlette.
- **Acceptance:** `uv run --extra test pip-audit --progress-spinner off` reports no runtime advisories; CI-exact wheel audit (build wheel → clean venv → `pip install dist/*.whl` → `pip_audit`) exits 0; full pytest still green; `uv lock --check` passes.

### F3 — P3 (re-scoped from P2) · Doc precision: PyJWT "fixed in 2.14/2.15" overstates 2.14 · Confidence: High

- **Where:** `docs/known-limitations.md:129`. Actual current text (verified): the host pins `PyJWT[crypto]==2.13.0` / `cryptography==50.0.0`; the plugin deliberately doesn't re-declare them; pinning 2.13.0 made pip-audit flag fifteen advisories "(fixed in 2.14/2.15)".
- **Gap:** pip-audit shows **2.14.0 itself carries PYSEC-2026-4141 + PYSEC-2026-4183, fixed in 2.15.0**. The clean floor is 2.15.0, not 2.14. Also note the local plugin env resolves pyjwt 2.14.0 via msal (the doc's 2.13.0 statement is about the CI-pinned host).
- **Fix:** reword line 129 to name 2.15.0 as the version that clears all currently-known PyJWT advisories (keep the honest "host pin carries advisories" framing).
- **Acceptance:** doc matches audit output; no claim that 2.14 is clean.
- See §1 correction note — the chat report misquoted this line; this handoff is the accurate record.

### F4 — P3 · `outcome_unknown` over-marks local pre-send write failures · Severity: LOW · Confidence: Medium

- **Where:** `microsoft365/errors.py:768–772` (verified snippet):
  ```python
  if normalized not in SAFE_RETRY_METHODS:
      # This is an attempted write, unlike validation/cancellation before action().
      failure.retryable = False
      failure.outcome_unknown |= failure.status_code in {None, 408, 500, 502, 503, 504}
      raise failure
  ```
  with `execution.py:324–328` (`attempt()` builds a fresh coroutine via `_call(caller, …)` then `run_async`). `SAFE_RETRY_METHODS = {GET, HEAD, OPTIONS}`.
- **Issue:** a local failure *inside* `attempt()` before any request is sent (e.g. Kiota serialization error on a body that passed plugin validation, or a non-awaitable → `ExecutionError("configuration_error")`) has `status_code=None` → marked `outcome_unknown=True`, and `to_result()` (errors.py:304–309) appends "The write may have taken effect. Verify the outcome before trying again." — for a write that provably never left the process.
- **Direction:** fail-safe (over-cautious), not a security hole; it misleads the model/user into unnecessary verification. Reachability is via SDK-internal failures, hence medium confidence.
- **Fix options (choose one, keep the fail-safe default):**
  1. Minimal: distinguish pre-transport local errors (e.g. `ExecutionError` raised by `run_async`'s awaitable-shape check, or serialization `TypeError/ValueError` surfaced before send) and skip the `None`-status branch for them; keep `None`-status marking for genuine transport exceptions.
  2. Conservative: leave behavior, document the over-marking in `docs/known-limitations.md`.
- **Acceptance:** a new test pins that a local pre-send failure on a write does **not** claim `outcome_unknown`, while a lost-response/timeout write still does. Do not weaken ambiguity marking for real transport failures. `tests/test_write_outcome.py` is the natural home.

### F5 — P3 · Stale docstrings contradict promoted uploads · Severity: LOW · Confidence: High

- **Where (verified exact text):**
  - `microsoft365/handlers/files.py:33–35`: "The four reads above are executable; the two uploads are implemented, contract-pinned and exercised offline through the seam, and deliberately **not executable** until the generic host approval fix (CORE-1/CORE-2) lands (R5)."
  - `:304`: `"""Upload base64 content as the exact bytes of one SharePoint file (withheld)."""`
  - `:310`: same for OneDrive.
- **Reality:** uploads are executable with host approval per the contract registry, CHANGELOG [Unreleased], and `docs/known-limitations.md` (writes promoted; approval-to-final-arguments binding remains a documented host responsibility). The 1765-test suite exercises upload dispatch.
- **Fix:** rewrite the module paragraph to the current state; drop "(withheld)" from both handler docstrings.
- **Acceptance:** `grep -rn "withheld\|CORE-1/CORE-2" microsoft365/handlers/files.py` returns nothing stale; docs consistent.

### F6 — INFO · Latent gzip hazard in unwired helpers · Confidence: High

- `microsoft365/files.py:586–603` (`_stream_response`) uses `iter_bytes()`/`iter_content()` (transparent decompression) with **no Content-Encoding refusal**; budget checked after `data.extend(chunk)`, so one huge decoded chunk buffers before the check.
- **Unreachable from production today:** handlers wire downloads only to `download_range.download_file_auto` (verified in `handlers/files.py`); `files.download_file` has only test callers; `download_range.fetch_range_default` (:695–722) is explicitly "Experimental seam; not connected to the production download handler".
- **Action:** none now. If anyone wires these helpers later, port the identity-only + `iter_raw` + per-piece budget discipline from the new transport first. The new transport (`fetch_preauthenticated`, download_range.py:591–619) is the reference implementation.

### F7 — INFO · Dashboard API carries no authn of its own · Confidence: High

- `microsoft365/dashboard/plugin_api.py:131–141`: `PUT /configuration` writes plugin settings via host `save_config`; the module relies entirely on the host's mount (localhost dashboard). Verified: `_ALLOWED_FIELDS` excludes any secret field; `GET /configuration` returns only `*_configured` booleans, never values; strict body validation (all fields required, unknown rejected, exact types).
- **Action:** deployment note only. If a host ever mounts `create_app()` on a public interface, config writes would be unauthenticated — document the mount expectation.

### F8 — INFO · Inbound tenant correlation trusts `channelData.tenant.id` · Confidence: Medium

- `microsoft365/teams_inbound.py:264` projects tenant from `channelData.tenant.id`; `identity_of` (:508–512) keys the binding on (tenant, sender, conversation). The token's `tid` claim (when present) is not cross-checked against it.
- **Why not a defect:** standard Bot Framework trust model — the channel composes the body; an ordinary user cannot mint a token with this bot's audience; unbound identities are refused; bindings are per-tenant. Defense-in-depth suggestion only: if `tid` is present in verified claims, require it to equal the projected tenant.

### F9 — INFO · Sovereign-cloud pagination gap (fail-closed) · Confidence: High

- `microsoft365/paging.py:44,161–163`: nextLink host must be exactly `graph.microsoft.com`; sovereign hosts (`graph.microsoft.us`, etc.) are refused → sovereign tenants cannot paginate. The transfer allowlist (`files.py:707–724`) *does* accept sovereign hosts — inconsistent but fail-closed. Functional gap, not a vulnerability.

---

## 5. Dependency audit & secrets scan (raw evidence)

- **pip-audit command:** `uv run --extra test pip-audit --progress-spinner off` (dev env incl. test extras). Full JSON: `/Volumes/WDBlack4TB/.hermes/cache/scratch/m365-pip-audit.json` (24 h prune caveat). Extracted advisory table: §4 F2.
- **detect-secrets (CI-exact exclusions):** exactly **1 finding** — `.github/workflows/ci.yml:22`, Hex High Entropy String. JSON: `/Volumes/WDBlack4TB/.hermes/cache/scratch/m365-secrets.json`. No credentials/tokens/key material in any tracked file; `.env.example` clean. **Git history was not scanned** (CI doesn't either).
- Other scratch artifacts from this review: `m365-working-src.diff` (working-tree source diff snapshot), `m365-review-home/` (scratch HERMES_HOME used for the green run).

---

## 6. Spec axis — claim audit

No formal dispatch Claim/Requirements pointer was supplied. The diff was audited against the repo's own declared intent: **CHANGELOG.md [Unreleased]** + **docs/known-limitations.md**. Result: **the changes do what the changelog claims**, except the two documentation issues (F3 precision, F5 stale docstrings).

Verified in code (each traced, not just test-trusted):

| Claim | Where verified |
|---|---|
| downloadUrl / capability annotations stripped at any depth; shared 200k-char / 20k-node result budget with explicit truncation markers | `results.py` (rewrite), `tests/test_results_hardening.py` |
| Inbound: signed serviceUrl == root field (raw + projected), msteams channel, key endorsement on same kid, malformed nbf → 401, key-fetch failure → 500 not 401 | `teams_inbound.py:294–459`, `teams_webhook.py` |
| One HTTPS/443/no-userinfo/Microsoft-host allowlist for download + upload URLs; capability traffic excluded from httpx/httpcore logs | `files.py:707–724`, `upload_session.py`, log-filter contextvar |
| Bounded small-file download: identity-only, raw-piece budget, absolute deadline incl. per-socket-read clamps, 206+Content-Range pinning, pre/post id/eTag/size re-read | `download_range.py:591–685` |
| Upload sessions: strict ordered ranges, fragment/stall/attempt budgets, status-GET recovery, no replay without validated gap, commit-uncertain neither cancelled nor replayed, 64 KiB identity JSON cap, read-back tied to committed id+version | `upload_session.py:385–544` + diff |
| Writes single-attempt + retryable:false; ambiguous failures outcome_unknown (over-marking caveat F4); SDK middleware pipeline restored with retry/redirect disabled | `errors.py:768–772`, `execution.py:291–333`, `client.py` |
| Delegated credential reuse: one credential per identity fingerprint, OS-protected cache (unencrypted refused), account record 0600/uid/O_NOFOLLOW/regular-file checks; application secret only via `agent.secret_scope` at client construction | `client.py:170–248` |
| Teams registry/loopback: per-(tenant,conversation,activity) dedupe, delivery lock, reentrancy refusal, route-rebind refusal, JSON replies decoded, static key iterables snapshotted | `teams_inbound.py:515–529` + diff, `teams_loopback.py` |
| Planner create/update dates reach the wire; To Do due dates UTC; dashboard router absolute imports; delegated preflight requires tenant/client; malformed nextLink keeps fetched pages | `handlers/planner.py`, `handlers/todo.py`, `dashboard/plugin_api.py`, `preflight.py`, `paging.py:256–294` |
| SharePoint writes: ETag required + wildcard refused, single attempt, readback reconciliation, delete confirmed only on exact 404 | `validation.py:1226–1244` (`_SHAREPOINT_ETAG` at :168), `handlers/sharepoint.py:105–273` |

---

## 7. Checked and clean (surfaces actually examined)

- **Token verification & Activity parsing** — RS256 pinned before signature; aud/iss/exp/nbf under one clock + leeway; sanitized anonymous 401s; endorsement gate; closed Activity projection (no raw body retained); 4000-char text with reported truncation; strict control-char-free identity fields.
- **Webhook HTTP surface** — POST-only single path; exact-ASCII Content-Length ≤ 9 digits; 256 KiB cap; recursion-safe JSON; 403/400/401/500 mapping; failed reply → 200 with sanitized body (documented no-retry).
- **Dispatch & approval chain** — validate → executability on final args → host approval for writes → re-validate at dispatch (`registration.py`, `validation.py:1267–1336`); single-user boundary (`_check_bound_user`); secrets never in config/results.
- **SharePoint writes** — concrete quoted ETag required, `"*"`/`W/"*"` refused; identifiers reject `/ \ % . ..` + control chars + surrogates; relative paths reject traversal/absolute/drive-letter forms; OData filter restricted to one comparison/startswith on `fields/<internal_name>`.
- **Pagination & results** — exact-host nextLink validation, verbatim builder reproduction, cycle detection, 10-page cap, rejected links never echoed; sensitive keys redacted; cycles handled; no `__str__` on opaque objects.
- **Secret & capability-URL hygiene** — no auth header/cookies/redirects/proxy on capability clients; URLs never in results/logs/exceptions (`from None`); account-record file checks; base64 bounded before decode.
- **Reconciliation** — `_declared_tags` filters non-string/empty values (dict-with-None from handlers is safe); `_same` never coerces bool↔number; unreadable field → UNVERIFIED, never assumed equal.

### Documented residual risks (intended/documented — NOT new findings)
- Host approval not bound to final arguments (CORE-1 class; core patch proposed in docs, not applied).
- Tenant-wide chat reads in application mode with `Chat.Read.All`.
- **No operation verified against a live tenant** — remote behavior is `not_tested` per docs; offline proofs only.
- Failed replies not retried; process-local bindings/dedupe lost on restart.
- Host PyJWT pin carries advisories (see F3 for the precise floor).

---

## 8. Could not assess / Not checked

**Could not assess (with reason):**
- Live tenant behavior — no tenant contacted; repo itself records remote verification as not_tested.
- Remote CI run status — not fetched; gates reproduced locally with CI-exact commands instead.
- Wheel-only pip-audit env — audited dev env; runtime subset confirmed via requires-chains, not a clean wheel venv.
- Independent validation — no second reader participated.

**Not checked (with reason):**
- `microsoft365/contract.py` (1785 lines) — registry/Settings definitions; exercised indirectly by drift/registry tests, not line-read.
- `handlers/outlook.py`, `handlers/calendar.py`, `handlers/teams.py` — covered by request-contract tests, not line-read.
- `validation.py` lines 1–1186 argument-spec bulk — spot-checked ETag/identifier/boundary/filter rules only.
- `sdk_contract.py` beyond the working diff.
- `README.md` claim audit — changelog + known-limitations used as the intent source.
- Git history for secrets — working tree only (same scope as CI).
- `desktop/plugin.js` beyond its 6-line diff.
- Experimental multi-range download helpers — documented unwired.
- Coverage % — gate exists (≥90) but was not re-measured.

---

## 9. Pickup work plan (ordered)

**Constraints:** Laurent requires autonomous progress, interrupt only for real decisions; coding work is preferably delegated to Codex; **no commits/pushes without his ask**; this review applied no edits — all patches below are proposals.

1. **F1** — fix `ci.yml:22` pragma (one line + comment). Verify: CI-exact detect-secrets scan → 0 findings.
2. **F2** — `uv lock --upgrade-package …` (otel trio together; §4). Verify: `uv lock --check`; `uv run --extra test pip-audit` clean of runtime advisories; optionally the CI-exact wheel audit (`uv build --wheel` → clean venv → install wheel → `pip_audit`).
3. **Re-run the full suite** with the §3 CI-equivalent command → expect ≥1765 passed (count may grow if new tests added). Run coverage (`--cov=microsoft365 --cov-fail-under=90`) to confirm the gate.
4. **F3 + F5** — doc precision fixes (known-limitations.md:129 → 2.15.0 floor; handlers/files.py docstrings). Verify: grep for stale phrases.
5. **F4 (optional, decide with Laurent)** — minimal pre-send classification fix + test in `tests/test_write_outcome.py`, or document the over-marking. Do not weaken real-transport ambiguity marking.
6. **F6–F9** — no action required; F8/F9 are hardening/consistency suggestions to raise only if Laurent wants them.
7. Re-run remaining CI gates locally if practical: `compileall`, plugin validation, `release_smoke.py`, `git diff --check`.
8. Report back: gates green, tests green, what changed. **Stop before commit/push** — that decision is Laurent's.

**Stop conditions:** a dependency fix version conflicts with a pinned direct dep (kiota/msal/hermes host contract) → surface the conflict, don't silently downgrade or ignore advisories; any test regression after the lock refresh → investigate before proceeding; live-tenant verification remains out of scope unless Laurent provides a tenant.

---

## 10. Architecture map (orientation for the next session)

| Module | Role |
|---|---|
| `registration.py` | tool registration + `pre_tool_call` hook: validate → executability → host approval for writes; dispatch re-validates final args |
| `validation.py` | argument contracts per operation, ETag/identifier/path rules, single-user boundary, `check()` shared by hook and dispatch |
| `contract.py` | operation registry, Settings, capability/mode support (not line-read this review) |
| `client.py` | Graph client factory; application secret via `agent.secret_scope`; delegated DeviceCode credential cache + account record |
| `execution.py` | sync seam over async SDK (`run_async`, worker-thread path for host loops), `execute_request` with adapter binding checks |
| `errors.py` | error taxonomy, `run_with_retry` (SAFE_RETRY_METHODS; writes never retried), `outcome_unknown` marking |
| `files.py` | drive addressing, base64 bounds, transfer URL allowlist, legacy (unwired) download/upload helpers |
| `download_range.py` | production bounded download (`download_file_auto`, `fetch_preauthenticated`) + experimental unwired range seams |
| `upload_session.py` | resumable upload sessions: strict ranges, budgets, status-GET recovery, isolated httpx client |
| `reconciliation.py` | write read-back comparison (CONFIRMED/MISMATCHED/UNVERIFIED), tag normalization |
| `paging.py` | bounded nextLink traversal with exact-host validation |
| `results.py` | sanitized, budgeted result normalization; capability-annotation stripping |
| `teams_inbound.py` / `teams_webhook.py` / `teams_loopback.py` | Bot Framework token verification, WSGI webhook, registry/dedupe/bindings |
| `handlers/*` | per-service tool handlers (files, sharepoint, planner, todo, outlook, calendar, teams) |
| `dashboard/plugin_api.py` | host-mounted FastAPI config/capabilities/preflight surface (no secrets in/out) |
| `sdk_contract.py` | generated-builder pinning and request-artifact assertions |

**Key invariants to preserve when fixing:** writes are single-attempt and never replayed without a validated missing range; failed reads/parses mean *unknown*, never empty/equal; capability URLs and secrets never reach results, logs, or exception messages; every refusal is a sanitized closed-set status.