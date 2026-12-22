# Documentation Evidence

## Baseline and scope

The documentation describes the working source at `5c22f69`, not the contents of an earlier release artifact. Codebase Memory indexed the repository as `Volumes-WDBlack4TB-Code-hermes-microsoft365-plugin`. The refreshed moderate index reported `ready` with 2,779 nodes and 11,749 edges before the documentation was written. `docs/` is the established handbook location. Existing Markdown was used to identify filenames, historical records, and links, not as evidence of current runtime behavior.

## Graph evidence

- `list_projects`, `index_status`, `index_repository`, `get_graph_schema`, `get_architecture`, and `detect_changes` established the repository, index, module structure, and documentation-only starting changes.
- `search_graph`, `query_graph`, and `trace_path` located `register_plugin`, `operation_status`, `execute_request`, and `build_application`. Registration links settings, validation, preflight, and handlers. The graph missed calls inside the WSGI factory and incorrectly associated the execution seam's signature binding with the Teams registry's `bind`; source readback resolved both.
- `get_code_snippet` confirmed the Python entry point, operation-mode gate, and transfer strategy. `search_code` located dashboard routes and directory diagnostic statuses. Generated SDK endpoint details are not inferred from graph edge names.

## Source of truth by domain

| Domain | Source and verification |
| --- | --- |
| Tool inventory, endpoint permissions, mode support | `microsoft365/contract.py`; enumerated `OPERATION_REGISTRY` directly; `tests/test_permission_evidence.py` distinguishes static citations from tenant verification. |
| Registration, argument policy, write approval | `microsoft365/__init__.py`, `registration.py`, `validation.py`; `tests/test_registration_schemas.py`, `test_validation.py`, `test_host_contract.py`. |
| Credential selection and readiness | `client.py`, `preflight.py`, `plugin.yaml`, `.env.example`; `tests/test_delegated_credential.py`, `test_preflight_boundary.py`, `test_registration_secrets.py`. |
| Resource operations and exact SDK requests | `handlers/`, `execution.py`, `sdk_contract.py`; strict builder, transport, and domain tests in `tests/`. |
| Transfer, pagination, reconciliation, error policy | `files.py`, `upload_session.py`, `download_range.py`, `paging.py`, `reconciliation.py`, `results.py`, `errors.py`; matching focused tests. |
| Dashboard and directory evidence | `desktop/plugin.js`, `dashboard/manifest.json`, `dashboard/plugin_api.py`, `directory_grants.py`; dashboard API/loader, Desktop, and directory-grant tests. |
| Optional inbound Teams helpers | `teams_inbound.py`, `teams_webhook.py`, `teams_loopback.py`; inbound binding, JWT, webhook, and reply tests. |
| Install and release | `pyproject.toml`, `plugin.yaml`, `uv.lock`, `.github/workflows/`, `scripts/release_smoke.py`, `scripts/generate_sbom.py`, and read-only Hermes CLI help. |

## Evidence gaps

- No `.sdd/plans/contracts/` or separate public HTTP API contract was found. The native action registry is executable, so the operation and permission reference can be cross-checked against it; no standalone OpenAPI or HTTP API reference is implied.
- No tenant calls, credentials, consent changes, live Desktop setup, or installation into an active Hermes profile were exercised for this rewrite. Static permission evidence, working local registration, directory grants, and tenant authorization are separate facts.
- The manifest's authentication description still says application-only. The implementation and tests support delegated mode; documentation follows those sources. The manifest's Hermes minimum is not a certification of every Desktop feature or write-approval behavior on every host.
- Branch protection, security-advisory availability, and dependency advisory status were not independently checked on GitHub. Historical release and review records are not current assurance evidence.

## Local verification

- An independent read-only review cross-checked the 44 registry entries and schemas, identity boundaries, transfer and calendar behavior, dashboard, and install/release guidance. It caught the Teams search executability distinction, OneDrive search scope restriction, and the need to keep initial enablement read-only; the handbook reflects all three.
- Pytest on Python 3.14.7 with local Hermes checkout `df9014d778` on the import path and a disposable Hermes home: 1,815 passed, 93.44% plugin coverage. The checkout includes tests that pin the handbook's operation names, Planner and To Do endpoint rows, and tenant runbook status vocabulary.
- `uv lock --check`, wheel build, and the isolated wheel install/import smoke passed. The smoke was run without the host's Python import path or pip configuration; a host-inherited run was not an isolated dependency check.
- `hermes plugins validate microsoft365 --json` returned `ok: true` and warned that the unconfigured registration probe did not register the capability-gated service tools. This is not a tenant readiness result.
