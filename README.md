# Hermes Microsoft 365 Plugin

> **Pre-release:** this repository is an offline-verified standalone foundation. It is not a production release and has not been tested against a Microsoft 365 tenant.

One opt-in native Hermes plugin for Outlook, SharePoint, OneDrive, Calendar, Teams Graph, Microsoft To Do, and Planner. It preserves the complete requested operation catalog while exposing only operations that are both compatible with the selected authentication mode and implemented by the current milestone.

![Sanitized architecture](microsoft365/assets/architecture.svg)

## Install from source

This checkout supports Hermes `>=0.21.3,<0.24` and Python `>=3.11,<3.15`,
including Hermes 0.23.6's Python 3.14 runtime. The Marketplace uses a separate
reviewed commit and compatibility range. Until the catalog is repinned, install
from an updated Git checkout or fork instead of using the Marketplace entry.

From a checkout whose current **commit** contains the fix:

```bash
hermes plugins install "file://$PWD#microsoft365" --yes-deps --enable
hermes plugins config microsoft365
```

The installer clones the commit, not uncommitted changes. The `#microsoft365`
suffix selects the directory containing `plugin.yaml`. Use `--no-enable` instead
to leave the plugin disabled, then enable it explicitly when ready. Configure
Entra IDs and only the capabilities you need; leave the secret unset if using
delegated authentication. Follow any gateway restart instruction from Hermes.

## Install for development

```bash
python -m pip install -e '.[test]'
hermes plugins validate microsoft365
hermes plugins doctor microsoft365 --ci
```


## Configuration

Non-secret settings live under the plugin's settings namespace:

```yaml
tenant_id: "00000000-0000-0000-0000-000000000000"
client_id: "11111111-1111-1111-1111-111111111111"
user_id: "22222222-2222-2222-2222-222222222222"
authentication_mode: application
capabilities:
  outlook:
    search: true
  teams:
    send_messages: false
```

`MICROSOFT365_CLIENT_SECRET` is declared as a structured `requires_env` secret. It is resolved only at execution or local preflight through `agent.secret_scope`; it is not an ordinary config field and is never captured during registration.

Capability values must be actual YAML booleans. Strings (`"false"`), numbers, unknown services, and unknown operations are configuration errors. A service with no executable selected actions is not registered as a model-facing tool, but every selected operation remains visible in `microsoft365_preflight`.

The manifest declares the union of the default and maximum configured registrations: `microsoft365_preflight` plus the seven service tool names. Runtime registration remains conditional, so disabled services do not receive model-facing schemas. This keeps catalog metadata truthful without exposing disabled operations.

## Product contract

The administrative registry retains all operations:

- Outlook: `search`, `read`, `create_draft`, `send`
- SharePoint: `search`, `read`, `download_files`, `upload_files`, `list_sites`, `list_lists`, `list_columns`, `list_items`, `get_item`, `create_item`, `update_item`, `delete_item`, `create_column`, `update_column`, `create_list`
- OneDrive: `search`, `read`, `download_files`, `upload_files`
- Calendar: `search`, `create_events`, `update_events`
- Teams Graph: `list_teams`, `list_channels`, `search_messages`, `send_messages`, `list_chats`, `read_chat_messages`, `send_chat_message`
- Microsoft To Do: `list_task_lists`, `search`, `read`, `create_tasks`, `update_tasks`
- Planner: `list_plans`, `list_buckets`, `list_tasks`, `read`, `create_tasks`, `update_tasks`

The registry records authentication support, implementation state, permissions, and write approval requirements per operation. Writes are executable only in supported authentication modes: Teams sends and To Do writes are delegated-only. Every write goes through host approval before dispatch. Unsupported or not-yet-verified combinations stay out of active schemas.

`calendar.create_events` supports the optional `transaction_id` argument. It is sent as Graph's
`transactionId`, so a caller can make retries of the same create operation deduplicable.

### SharePoint sites and lists

Enable each action you need under `capabilities.sharepoint`. The service-wide
setting `capabilities.sharepoint: true` enables every SharePoint capability,
including uploads and list writes.

| Action | Arguments |
|---|---|
| `list_sites` | `query` is optional in application mode and required in delegated mode. With a query, Graph searches for matching sites. Without it, application mode calls `GET /sites`. |
| `list_lists` | `site_id` from the site result. |
| `list_columns` | `site_id` and `list_id`. Returns internal names, column types, flags, and choice options where Graph provides them. Use the returned `name` in `select` or `filter`. |
| `list_items` | `site_id` and `list_id`. Optional `select` is an array of up to 20 internal column names. Optional `filter` is a single comparison such as `fields/Status eq 'Active'` or a prefix test such as `startswith(fields/Title,'Project')`, up to 512 characters. Double a single quote inside a string literal. |
| `get_item` | `site_id`, `list_id`, and `item_id`. Optional `select` uses the same internal column names as `list_items`. |

The four collection actions accept `top` from 1 to 100 (default 50) as a local
result limit. Both item actions expand `fields` and return custom column values
under that key, with the plugin's usual result bounds and redaction. Each item
also includes an `etag` when Graph supplies one.

These actions use the `Sites.Read.All` application role or delegated scope.
SharePoint site search does not support `Sites.Selected`. Site discovery returns
a bounded result from the chosen Graph route. See the [permission notes](microsoft365/references/graph-permissions.md#sharepoint-site-and-list-reads).

### SharePoint list writes

Enable individual writes in the SharePoint capability map. Each call goes through Hermes host approval.

```yaml
capabilities:
  sharepoint:
    get_item: true
    create_item: true
    update_item: true
    delete_item: true
    create_column: true
    update_column: true
    create_list: true
```

| Action | Required inputs | Optional inputs | Graph permission |
|---|---|---|---|
| `create_item` | `site_id`, `list_id`, `fields` | | `Sites.ReadWrite.All` |
| `update_item` | `site_id`, `list_id`, `item_id`, `etag`, `fields` | | `Sites.ReadWrite.All` |
| `delete_item` | `site_id`, `list_id`, `item_id`, `etag` | | `Sites.ReadWrite.All` |
| `create_column` | `site_id`, `list_id`, `display_name`, `column_type`, and `choices` for choice columns | Internal `name` and column metadata below | `Sites.Manage.All` |
| `update_column` | `site_id`, `list_id`, `column_id`, and at least one column metadata property | | `Sites.Manage.All` |
| `create_list` | `site_id`, `display_name` | `description` | `Sites.Manage.All` |

Permissions apply to both application roles and delegated work or school scopes.
Use the exact quoted `etag` from `get_item` or `list_items` for each item update
or deletion. Graph can reject a stale ETag with HTTP 412.

`fields` maps up to 50 internal column names to JSON scalars or flat arrays of
up to 100 scalars. Names are up to 64 characters, start with an ASCII letter or underscore,
and contain only ASCII letters, digits and underscores. Text values are bounded
to 4,000 characters, and integers to the JSON safe-integer range. Graph applies the
list's field rules and decides whether it accepts an array or null for a column.

Column creation supports `text`, `number`, `boolean`, `choice`, and `date_time`.
Choice columns require a nonempty array of unique labels. Supported column metadata
is `display_name`, `description`, `hidden`, `indexed`, `required`, and
`enforce_unique_values`. Column updates accept metadata only. List creation uses
the `genericList` template. Add custom columns in separately approved `create_column` calls.

Example arguments for `microsoft365_sharepoint`. Each line is a separate call.

```jsonl
{"action":"create_list","site_id":"site-id","display_name":"Projects"}
{"action":"create_column","site_id":"site-id","list_id":"list-id","name":"Stage","display_name":"Stage","column_type":"choice","choices":["Open","Closed"]}
{"action":"update_column","site_id":"site-id","list_id":"list-id","column_id":"column-id","description":"Current phase"}
{"action":"create_item","site_id":"site-id","list_id":"list-id","fields":{"Title":"Launch","Stage":"Open"}}
{"action":"update_item","site_id":"site-id","list_id":"list-id","item_id":"42","etag":"\"{item-guid},7\"","fields":{"Stage":"Closed"}}
{"action":"delete_item","site_id":"site-id","list_id":"list-id","item_id":"42","etag":"\"{item-guid},8\""}
```

A successful mutation is followed by a separate GET of the exact resource. The
`reconciliation` envelope reports `confirmed`, `mismatched`, or `unverified`
and names the comparisons made. Delete confirmation requires a 204 from the delete
and a 404 from the subsequent item GET. A failed or inconclusive read-back never
replays the write. Tenant behavior remains unverified. See the [permission notes](microsoft365/references/graph-permissions.md#sharepoint-list-writes).

## Verification boundary

The test suite is offline. It uses `msgraph-sdk==1.64.0` generated request builders, generated models, Kiota `RequestInformation`, and a strict transport-boundary adapter. It verifies typed request configurations for representative Outlook, Calendar, To Do, drive, SharePoint list, Teams, and Planner collections; real collection response normalization; complete binary base64 preservation; strict capability parsing; schema registration; and scoped secret access.

This does **not** verify tenant authentication, consent, endpoint permissions, throttling, pagination against Graph, or mutation behavior in a remote tenant.

## Known limitations

See [Known limitations](docs/known-limitations.md). In particular:

- delegated authentication uses Azure Identity device-code OAuth with an OS-protected persistent token cache;
- operations without strict executable contracts stay in preflight as `not_implemented` or `not_verified` and are not model-facing;
- writes are enabled, and every write call is approved by the host before dispatch; a host that rewrites a fully valid payload after approval was evaluated must bind that decision to the final arguments itself — the included core patch is the recommended hardening, not a prerequisite;
- the community catalog entry was merged in [Hermes PR #114530](https://github.com/NousResearch/hermes-agent/pull/114530); it does not establish that this PRO branch is cataloged, tenant-verified, or production-ready.

## Version

`pyproject.toml` is the single source of truth for the version. `microsoft365/plugin.yaml` must
declare that **exact same string** — already in PEP 440 canonical form (`0.1.0a1`, never the
equivalent-looking `0.1.0-alpha.1`), so the manifest always matches the metadata of the built wheel.

The Hermes host reads the manifest `version` for display only (`plugins list`, install/update
messages) and imposes no spelling requirement, so no legacy form needs preserving.
`tests/test_manifest.py` enforces the agreement against both `pyproject.toml` and, when the
distribution is installed, `importlib.metadata`.

## Development

See [CONTRIBUTING.md](CONTRIBUTING.md). Release evidence and the catalog hand-off boundary are documented in [docs/release.md](docs/release.md). Security issues should follow [SECURITY.md](SECURITY.md).

## License

MIT

### Desktop directory grant diagnostic

In **Authorisation Check**, click **Test Microsoft Graph access** to check the permissions
required by the saved capabilities. `POST /graph-access` with `{}` checks the saved selection
and returns a `permissions` array with one row per distinct declared permission. Each row
contains `permission`, `status`, and the `operations` that require it. The source API also
accepts a single registry operation key (`{"operation": "outlook.send"}`) for callers that
need a per-operation directory check. Neither directory check dispatches workload operations,
changes capability flags, or bypasses runtime approvals. Local preflight remains offline.

The diagnostic uses the existing Application credential and its Graph `.default` scope.
Reading service principals and their app-role assignments requires admin-consented
`Application.Read.All`; `Directory.Read.All` also supplies directory read rights. These are
diagnostic rights, separate from the workload permissions named in the registry. See
[Microsoft's app-role assignment read permissions](https://learn.microsoft.com/en-us/graph/api/serviceprincipal-list-approleassignments?view=graph-rest-1.0).
No scopes or permissions are added by the diagnostic.

Microsoft Graph is resolved by app ID `00000003-0000-0000-c000-000000000000`.
Assignments are read from the configured application's service principal and matched
locally against the Microsoft Graph resource object ID. Only enabled Application app roles map to
registry permission values; all declared names must match, without inferring broader or
alternative permissions. Each collection is bounded to 10 pages and 1,000 items. Continuations
must retain the exact collection path, Graph origin, filter, selection and page size; only
pagination cursors may be added. Incomplete or refused continuations remain unknown.

Desktop reports **Granted**, **Not granted**, or **Unknown**. **Not granted** means a
complete directory lookup did not find that exact mapped role assignment; it does not prove
inability to act. **Unknown** includes insufficient diagnostic rights, authentication failures, invalid
identities, unmapped permissions and incomplete evidence. No identities, directory payloads
or exception details are returned. Named grants do not establish effective authorization,
access to a particular target, or the absence of alternative grants. **Writes are not tested.**

Delegated permissions are reported as **Unknown**. Existing delegated
credentials derive scopes from locally selected workloads and may initiate device-code
sign-in. This diagnostic does not expand those scopes or use the configured mailbox as the
signed-in identity. It does not inspect tokens or evaluate delegated consent grants.
