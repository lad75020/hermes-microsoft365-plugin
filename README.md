# Microsoft 365 for Hermes Agent

Use [Hermes Agent](https://hermes-agent.nousresearch.com/docs/) to work with Outlook, Calendar, SharePoint, OneDrive, Teams, Microsoft To Do, and Planner through Microsoft Graph. Start with read-only operations, then enable individual writes when you want Hermes to draft or send mail, schedule events, upload documents, maintain SharePoint lists, or update tasks. Enabled writes still require Hermes host approval.

This is a **native Hermes plugin**, not an MCP server. The agent-side tools can be used without Desktop; the optional Desktop extension adds a setup wizard, an operation picker, and a directory grant check. Install from this repository to get this version rather than assuming a catalog entry points to the same code.

> [!IMPORTANT]
> This is an alpha release. App-only operations, including non-overwriting OneDrive and SharePoint uploads, have been exercised in a test tenant. That does not validate every authentication mode, permission combination, resource, or tenant policy. Start in an authorized test tenant with non-sensitive data.

[What you can do](#what-you-can-do) · [Deploy](#deploy) · [Verify and troubleshoot](#verify-and-troubleshoot) · [Updates and rollback](#updates-and-rollback) · [Known limitations](#known-limitations)

## What you can do

Each service has its own tool, named `microsoft365_<service>`. The `action` selects an operation. Only the actions enabled in your profile and executable in its authentication mode appear in the chat tool schema. The table shows the operation catalog, not a promise that every action is active in every profile.

| Service (`<service>`) | Read and discover | Write with approval |
| --- | --- | --- |
| Outlook (`outlook`) | Find messages with `search`; use `read` for a specific message. | `create_draft` saves without sending. `send` sends an existing draft or a newly composed message. Enable them separately. |
| Calendar (`calendar`) | `search` lists or filters events, including by time window. | `create_events` creates an event; `update_events` edits an existing event using its current ETag. Omit attendees for a personal calendar entry. An optional `transaction_id` helps Graph deduplicate a repeated create. |
| SharePoint (`sharepoint`) | `list_sites` and `search` find sites; `search` can also target a site or drive for files. `list_lists`, `list_columns`, `list_items`, and `get_item` discover lists and read their schema and rows. `read` retrieves file metadata; `download_files` retrieves file content. | `upload_files` writes documents. `create_list` creates a generic list, `create_column` adds a field, and `update_column` changes its metadata. `create_item`, `update_item`, and `delete_item` manage list rows. |
| OneDrive (`onedrive`) | `search` searches one drive; `read` retrieves metadata; `download_files` retrieves content. | `upload_files` writes to the specified drive and destination. |
| Teams (`teams`) | `list_teams`, `list_channels`, `list_chats`, and `read_chat_messages` discover teams and conversations and read a known chat. `search_messages` is in the catalog but is not exposed as an executable action. | `send_messages` posts to a channel and `send_chat_message` posts to a chat. Both require delegated authentication. |
| Microsoft To Do (`todo`) | `list_task_lists`, `search`, and `read` find task lists and tasks. | `create_tasks` and `update_tasks` are available in delegated mode only. |
| Planner (`planner`) | `list_plans`, `list_buckets`, `list_tasks`, and `read` discover plans, buckets, and tasks. In app-only mode, use a known Microsoft 365 `group_id` to list its plans. | `create_tasks` adds a task to a plan; `update_tasks` requires the existing task ID and its current ETag. |

### Files and SharePoint lists

- **Files:** Use a Graph `drive_id` and either a file `item_id` or a path relative to the drive root. A drive ID is not a site ID or browser URL. Downloads return bounded Base64 content. Uploads accept inline Base64 up to 32 MiB decoded, including resumable transfers. Use `conflict_behavior: fail` for create-only uploads, `rename` to preserve an existing file and let Graph choose a new name, or `replace` only when replacement is intended. **If no policy is supplied, the default is `replace`.** Do not pass `overwrite` and `conflict_behavior` together.
- **Lists:** Discover the site and list IDs, then run `list_columns` to get internal field names before selecting, filtering, or writing fields. For example, `list_items` can filter with `fields/Status eq 'Active'`. Supported column types are text, number, boolean, choice, and date/time. Updating a column changes its metadata, not its type. Use the exact quoted ETag from a fresh read before updating or deleting a row.
- **Write results:** An accepted request is not always an independently confirmed change. Where an action reports reconciliation, check whether it is `confirmed`, `mismatched`, or `unverified`. Read the exact object before retrying an ambiguous write. For mail, Graph accepting a send is not proof of delivery to the recipient.

## Deploy

### 1. Check the host and choose a profile

- This checkout requires **Hermes `>=0.21.3`** (no upper version limit) and **Python `>=3.11,<3.15`**. Check the Python used by Hermes, not just the one on your shell `PATH`, with `hermes --version`.
- Use the Hermes profile that should own the integration. On a shared host, prefer a dedicated profile and an app registration scoped by your tenant administrator. You need outbound access to Microsoft sign-in and Graph; file transfers also use Microsoft-provided storage endpoints.
- Use a Microsoft 365 work or school tenant and an authorized operator who can arrange the required Entra consent. Start with a known test mailbox, site, or drive. If another plugin already provides `microsoft365_*` tools in the same profile, resolve that collision first rather than running two providers under the same names.

### 2. Install this checkout, initially disabled

```bash
git clone https://github.com/lad75020/hermes-microsoft365-plugin.git
cd hermes-microsoft365-plugin
hermes plugins install "file://$PWD#microsoft365" --yes-deps --no-enable
hermes plugins list --plain --user
```

Review the source and dependencies before accepting `--yes-deps`; omit the flag if you prefer the interactive dependency prompt. For repeatable deployments, check out a reviewed commit with `git switch --detach <reviewed-commit-sha>` before installing. The `#microsoft365` suffix selects the subdirectory containing `plugin.yaml`. Installation snapshots the Git commit, not local edits, and installs the declared dependencies into the Hermes runtime. Installing the agent plugin does not automatically enable its Desktop extension.

### 3. Set up Microsoft Entra

Open [Microsoft Entra](https://entra.microsoft.com/) in the intended tenant. Under **App registrations**, create or select a dedicated registration and copy its **Directory (tenant) ID** and **Application (client) ID**. For user-scoped operations, get the target user's **Object ID** from **Users**; do not use the app registration's Object ID.

| Mode | Entra setup | Best fit |
| --- | --- | --- |
| `application` (default) | Under **API permissions → Add a permission → Microsoft Graph → Application permissions**, add the roles needed for your selected actions. Have an authorized admin grant consent and verify the rows are granted under **Microsoft Graph**. Under **Certificates & secrets → Client secrets**, create a time-limited secret and retain its **Value**, not its Secret ID. | App-only operation without an interactive user sign-in. |
| `delegated` | Enable **Allow public client flows** in the registration's **Authentication** settings. Add the required **Microsoft Graph → Delegated permissions** and obtain consent as required by tenant policy. Leave the client secret unset for this profile. Complete the device-code sign-in when prompted by the first real operation. | Acting with the signed-in user's access, including Teams sends and To Do writes. Requires protected token storage on the host. |

For a read-only start, choose one workload: `Sites.Read.All` for SharePoint site/list discovery, `Mail.Read` for Outlook reads, or `Calendars.Read` for calendar search. Add write permissions separately only when needed. For example, the registry maps SharePoint list item writes to `Sites.ReadWrite.All` and list/column management to `Sites.Manage.All`. For file uploads, check the operation's displayed permission **and** the actual transfer endpoint: the registry reports `Files.ReadWrite.All` for upload actions, while [Microsoft's upload-session endpoint](https://learn.microsoft.com/en-us/graph/api/driveitem-createuploadsession?view=graph-rest-1.0) documents `Sites.ReadWrite.All` for app-only session creation used by non-overwriting uploads. Do not treat the grant checker as proof that either transfer path will work.

> [!WARNING]
> Graph consent and Hermes capability switches are separate. A plugin allow-list limits what Hermes can call; it does not narrow the Entra credential's rights. Application roles ending in `.All` can be tenant-wide. An app-only grant cannot substitute for a delegated scope. See the [consent runbook](docs/runbooks/consent.md) and [Graph permission notes](microsoft365/references/graph-permissions.md); prefer current preflight output over historical implementation statuses in the notes.

### 4. Configure and enable Hermes

```bash
hermes plugins config microsoft365
hermes plugins enable microsoft365
```

The first command opens the plugin settings editor in an interactive terminal. Enter the Entra IDs, choose the authentication mode, and select only the operations you need. In application mode, enter the secret **Value** at Hermes's masked `MICROSOFT365_CLIENT_SECRET` prompt. Do not put it in YAML, shell commands, git, or chat. Leave it unset for delegated mode. User-scoped app-only calls are checked against the configured `user_id`; provide that same ID when the tool asks for it.

This is an example of the **non-secret plugin settings**, not an entire Hermes configuration file. Replace the illustrative IDs with the values for your tenant and app. It enables SharePoint discovery and list reads, but no writes:

```yaml
tenant_id: "00000000-0000-0000-0000-000000000001"
client_id: "00000000-0000-0000-0000-000000000002"
authentication_mode: application
capabilities:
  sharepoint:
    list_sites: true
    list_lists: true
    list_columns: true
    list_items: true
```

The capability map accepts real booleans. A service-level setting such as `sharepoint: true` opts into **every** catalog action for that service, including supported writes; prefer explicit action flags. Open a fresh chat after setup. If Hermes reports that a running host needs to reload, schedule that separately so active sessions are not interrupted unexpectedly.

### 5. Optional: set up Hermes Desktop

Enable the **Microsoft 365** Desktop extension in **Capabilities → Plugins**. Open **Microsoft 365** in the sidebar or choose **Configure Microsoft 365** from the command palette. The wizard guides you through:

1. **Features:** choose specific actions and click **Save capabilities**; checkbox edits alone are not the saved configuration.
2. **Entra conf:** follow the app-only checklist. For delegated setup, use the CLI and the delegated instructions above; the Desktop checklist is written for application mode.
3. **Identity:** save non-secret app and user identifiers. The identity form is also available on the Microsoft 365 settings page. Use the CLI for the client secret.
4. **Authorisation Check:** **Test Microsoft Graph access** checks whether the saved application's service principal has the exact named Graph roles for the selected actions. This optional diagnostic uses directory-read rights such as admin-consented `Application.Read.All`. If your policy does not allow those rights, skip the diagnostic and use a narrow workload smoke test. **Not granted** means the exact role was not found, not that every possible grant is absent. **Unknown** includes incomplete directory access and delegated configurations. The check neither changes permissions nor executes writes.
5. **Review:** check local settings readiness. This step does not contact Graph.

## Verify and troubleshoot

1. In a fresh chat, ask Hermes to run `microsoft365_preflight`. It checks local configuration, SDK readiness, and executable operations in the selected mode. This is **not** a tenant authorization test.
2. Ask for one read against a known target. For the starter profile: “Use `microsoft365_sharepoint` to find the test site by name, then list its lists. Do not write anything.” Check that the returned site URL matches the intended target. For other workloads use a known mailbox, drive, chat, plan, or task list. One successful read verifies only that route and resource.
3. To verify a write, use an authorized test target and a unique disposable fixture. Review the host approval, then read the exact object back. For an upload, use `fail` and compare the downloaded bytes. See the [tenant smoke-test runbook](docs/runbooks/tenant-smoke.md).

| If you see… | Check… |
| --- | --- |
| A missing tool or action | The active profile, plugin enabled state, saved capabilities, auth-mode support, and whether the chat predates the configuration change. For registration diagnostics, run `hermes plugins doctor microsoft365`. |
| A missing Desktop page | Desktop extension enabled state, the connected profile, and the dashboard backend. Desktop loading and Graph authorization are independent. |
| Authentication or permission denial | Tenant and client IDs, secret expiration or delegated sign-in, the **Microsoft Graph** permission type and consent, and effective access to the exact target. |
| A conflict or stale ETag | Read the exact object again. Keep create-only uploads non-overwriting; never switch to `replace` just to make a test pass. |
| An ambiguous write outcome | Verify the target before retrying. Do not expose tokens, pre-authorized URLs, or raw tenant payloads in logs or GitHub issues. See [Graph error triage](docs/runbooks/graph-errors.md). |

## Updates and rollback

Update from the same source and record the commit you installed. For the checkout-based deployment above, select the reviewed replacement commit in that checkout, then reinstall with `hermes plugins install "file://$PWD#microsoft365" --force --yes-deps --enable` if the integration should remain active (or use `--no-enable` to leave it inactive). Recheck settings and executable actions in a fresh chat before using writes again. Keep the prior reviewed commit available for rollback.

To stop new use, run `hermes plugins disable microsoft365` and reload the host when safe if requested by Hermes. To roll back, reinstall from the previous approved commit using the same source. Disabling or rolling back the package does not undo remote writes or remove Entra consent; review both separately using the [rollback runbook](docs/runbooks/rollback.md).

## Implementation in brief

A Python plugin uses the Microsoft Graph SDK and Azure Identity for typed requests and authentication. Hermes loads the allowed actions for each profile and owns write approval; the optional Desktop interface uses the host's dashboard API. No separate MCP service is needed. See [release and validation notes](docs/release.md) for development and packaging details.

## Known limitations

- App-only Teams message sends and To Do writes are unavailable; Teams message search is not exposed. Check preflight for your mode rather than relying on a catalog listing.
- File downloads are limited to **2 MiB**. Uploads require an existing destination drive and parent folder; they do not create a directory tree.
- The Desktop grant check does not evaluate delegated consent or prove effective workload access. For write-sensitive deployments, review [how the host binds approval to the final arguments](docs/hermes-core-approval-fix.md).

See the [detailed limitations](docs/known-limitations.md). This project derives from [Fabio Motta's Hermes Microsoft 365 plugin](https://github.com/fabiomotta0311/hermes-microsoft365-plugin); the original notice is preserved in [LICENSE](LICENSE).
