# Architecture

## System Overview

Microsoft 365 is a native, opt-in Hermes Agent plugin, not an MCP server. It registers a local diagnostic and bounded actions over Microsoft Graph. Hermes supplies profile settings, scoped secrets, tool registration, and the approval host. Microsoft Entra authenticates the identity; Graph enforces the effective resource permissions.

The optional Desktop setup wizard talks to a host-mounted management router. Separate Teams inbound and reply building blocks are available to integrators but are not mounted by native tool registration.

## Component Diagram

```mermaid
flowchart LR
    H[Hermes tool registry and approval] --> R[Registration and validation]
    C[Operation registry and schemas] --> R
    R --> S[Service handlers]
    S --> K[Azure Identity and Graph SDK / Kiota]
    K --> G[Microsoft Graph v1.0]
    S --> O[Bounded results and reconciliation]
    D[Desktop setup wizard] --> A[Hermes dashboard plugin router]
    A --> P[Profile settings and local preflight]
    A --> Q[Read-only directory evidence]
    Q --> G
```

## Technology Stack

| Layer | Technology |
| --- | --- |
| Agent package | Python 3.11-3.14; Hatchling wheel and Hermes plugin manifest |
| Identity | Azure Identity client-secret credentials or delegated device code |
| Graph request/response | Microsoft Graph Python SDK, Kiota generated builders and models, HTTPX transport |
| Desktop and dashboard | React with the Hermes Desktop plugin SDK; host FastAPI router |
| Optional inbound integration | Python WSGI factory and host-supplied admission/handoff wiring |
| Verification | Pytest, real generated builders against isolated transports, uv lock, GitHub Actions |

## Design Decisions

- **Named actions, not arbitrary Graph requests.** `contract.py` defines operations, argument policies, permission evidence, and mode support. `registration.py` generates closed, action-specific schema branches. Execution checks the arguments again before it opens a client.
- **Approval and authorization are different controls.** The hook asks Hermes to approve a valid write. Only the host can bind approval to the final operation and arguments; only Graph can authorize the resulting request. See [Approval boundary](hermes-core-approval-fix.md).
- **Separate local capability from remote evidence.** Preflight does not contact Graph. The optional directory check reads application grants and does not infer actual workload access from them.
- **Bounded reads and conservative writes.** Pagination and transfer have explicit limits. Reconciliation reads only the known target where supported. Network ambiguity does not justify replaying a mutation.

## Directory Structure

| Path | Ownership |
| --- | --- |
| `microsoft365/contract.py`, `validation.py`, `registration.py` | Operation, argument, and host tool contracts |
| `microsoft365/handlers/` | Outlook, Calendar, Teams, files, SharePoint lists, To Do, and Planner |
| `microsoft365/client.py`, `execution.py`, `sdk_contract.py` | Credential construction, generated request execution, typed request contracts |
| `microsoft365/files.py`, `download_range.py`, `upload_session.py` | Exact-byte file transfer and bounded session/range handling |
| `microsoft365/paging.py`, `results.py`, `errors.py`, `reconciliation.py` | Bounded results, sanitized errors and write outcome evidence |
| `microsoft365/dashboard/`, `microsoft365/desktop/` | Dashboard management routes and Desktop setup wizard |
| `microsoft365/teams_inbound.py`, `teams_webhook.py`, `teams_loopback.py` | Optional inbound and reply helpers |
| `tests/`, `scripts/`, `.github/workflows/` | Contract verification, build smoke tests, and CI |

## Data Flow

1. Hermes loads a snapshot of the active profile settings into registration. It exposes the diagnostic even when configuration is invalid, and service tools only for selected executable actions.
2. The hook validates the action and payload before requesting approval for a write. The registered service handler repeats the gate against the final arguments. A supported handler asks for a client only after validation.
3. Azure Identity obtains Graph credentials for the application principal or the signed-in user. Both modes require calls to user-scoped actions to match the configured target user. Service handlers invoke typed SDK builders via the execution seam.
4. Workspace data remains in Microsoft 365. The plugin returns projected content, locally validated transfer results, continuation metadata, and sanitized failures. Host chat history and logs are a separate retention boundary. Profile configuration and the delegated account record are local; SDK token caching is OS-protected.
5. For optional inbound Teams integration, an embedding host must supply trust inputs and session/reply callbacks. The helper validates the Activity, resolves a pre-bound identity and applies process-local duplicate suppression before invoking the host's callbacks. It does not provision a bot, listener, routing database, or outbound credential.

See the [source evidence](evidence.md) and [developer guide](developer-guide.md).
