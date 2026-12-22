# Functional Requirements

Behavior reconstructed from the implementation, not a future product specification. HIGH indicates direct test coverage; MEDIUM indicates an inferred user intent.

## 4. Functional Requirements

| ID | Observed requirement and outcome | Evidence |
| --- | --- | --- |
| FR-01 | Show local readiness without Graph calls. Invalid settings still leave preflight available, with no executable service tools registered from those settings. | [INFERRED: HIGH] `test_preflight_boundary.py`, `test_registration_schemas.py` |
| FR-02 | Expose only selected, executable typed actions. Reject unsupported modes, unknown or mismatched arguments, and disallowed identities before invoking a credential or handler. | [INFERRED: HIGH] `test_validation.py`, `test_registration_secrets.py` |
| FR-03 | Apply the selected credential mode and enforce the profile's target user for user-scoped calls in either mode. Capability selection never grants Graph rights. | [INFERRED: HIGH] `test_delegated_credential.py`, `test_sdk_contract.py`, `test_permission_evidence.py` |
| FR-04 | Ask Hermes for approval of valid external writes and recheck final arguments at dispatch. For uncertain outcomes, distinguish accepted requests, readback evidence, and possible remote side effects. | [INFERRED: HIGH] `test_wp12_adversarial.py`, `test_write_outcome.py`, `test_reconciliation.py` |
| FR-05 | Support bounded Outlook message lookup/drafting/sending and calendar event listing/creation/update. Reject invalid payloads and project results rather than returning raw Graph envelopes. | [INFERRED: HIGH] `test_handlers_outlook_calendar.py`, `test_results_hardening.py` |
| FR-06 | Search/read drive content, transfer bounded bytes, and administer only supported SharePoint site/list/item/column actions. Require an exact ETag for list item update/delete. Respect the requested upload conflict policy. | [INFERRED: HIGH] `test_sharepoint_writes.py`, `test_file_transfer.py`, `test_upload_session.py` |
| FR-07 | Provide bounded Teams discovery and chat reading; withhold message search in both modes and allow both send operations only in delegated mode. | [INFERRED: HIGH] `test_handlers_teams.py`, `test_registry_reality_drift.py` |
| FR-08 | Read/write supported tasks in their existing list or plan; restrict application To Do writes and enforce Planner update ETags. Validate supported task dates, state fields, and update payloads. | [INFERRED: HIGH] `test_todo_contracts.py`, `test_planner_contracts.py`, `test_planner_todo_dates.py` |
| FR-09 | View and persist configuration through the host's management boundary; return sanitized presence and capability summaries. Application directory checks indicate only whether matching role assignments are observable. | [INFERRED: HIGH] `test_dashboard_api.py`, `test_desktop_plugin.py`, `test_directory_grants.py` |
| FR-10 | When explicitly hosted, admit only verified and bound inbound Teams activities; suppress duplicates within process limits and route a reply only through a host-supplied send path. | [INFERRED: HIGH] `test_teams_inbound_binding.py`, `test_teams_webhook.py`, `test_teams_loopback.py` |

### Rules and Invariants

- Authorization is the intersection of plugin configuration, operation contract, compatible identity mode, the host approval decision for writes, and effective Graph access.
- A read limit is an upper bound, not a completeness guarantee. Rejected continuation, repeated continuation or a page cap may yield a partial collection with an explicit stop reason.
- A write acknowledgement does not mean its expected fields were read back, nor does it mean a message was delivered to recipients.
- SharePoint administration is bounded to the specific operations in the registry. A write permission name is not an arbitrary HTTP execution capability.

## 5. User Stories

- **US-01 [INFERRED: MEDIUM]:** As a profile owner, I want one local readiness report so I can tell whether I should fix settings or investigate remote access. Given a valid selection, preflight names the action without issuing a Graph call (FR-01).
- **US-02 [INFERRED: MEDIUM]:** As an operator, I want to inspect a mailbox or SharePoint item before changing it. Given an authorized read, I receive bounded results; given an approved update with a stale ETag, I receive a precondition failure rather than a silent overwrite (FR-04 to FR-06).
- **US-03 [INFERRED: MEDIUM]:** As a site or task owner, I want to distinguish a committed action from one I need to check independently. Given a response without confirmed postconditions, I can verify the exact returned object before trying again (FR-04, FR-06, FR-08).
- **US-04 [INFERRED: MEDIUM]:** As a Desktop administrator, I want to choose features without exposing secrets and check grants separately from successful workload access (FR-09).

## 6. User Flows

- **Read [INFERRED: HIGH]:** Select a supported read; check local preflight; run an exact scoped call; inspect projection and continuation. If denied, check identity and grants before rerunning.
- **Conditional write [INFERRED: HIGH]:** Read the target; capture its current ETag where required; approve the exact mutation; consume receipt and reconciliation evidence. For an uncertain result, independently inspect the target without replay.
- **Managed setup [INFERRED: HIGH]:** Select capabilities and identity; save through the host; review local readiness; optionally check application role assignments; separately exercise a least-privilege workload read.

See the [evidence packet](evidence.md) for source locations and verification limits.
