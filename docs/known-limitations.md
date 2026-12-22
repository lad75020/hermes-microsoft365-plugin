# Known Limitations

## How to read status

Writes are executable only in supported authentication modes. Each enabled write goes through host approval before dispatch on the native tool path; approval must bind the final arguments in Hermes. The plugin can validate those arguments but cannot by itself issue or verify a host decision. See [Approval boundary](hermes-core-approval-fix.md).

The registry uses `documented_not_verified` for documented permission claims and `not_tested` for remote operation verification. The strict offline request-contract tests establish SDK and request behavior, not tenant consent, access, or mutation. These limits apply even where the operation is executable.

## Workload boundaries

- Outlook: `search`, `read`, `create_draft`, and `send` are bounded actions. `send` accepts an existing draft or a composed message; acceptance is not delivery confirmation.
- Calendar: `search`, `create_events`, and `update_events` are available. Search lists events; start/end date and time zone search arguments are not supported. Updates require the current ETag.
- Search handlers and the four SharePoint site and list collection handlers (`list_sites`, `list_lists`, `list_columns`, `list_items`) return bounded results. Use the continuation outcome to distinguish complete from partial results. The continuation guard is scoped to public Microsoft Graph `v1.0`; there is no sovereign-cloud support claim. `get_item` targets an exact item. `create_list`, `create_column`, `update_column`, `create_item`, `update_item`, and `delete_item` are scoped writes, not arbitrary site management.
- Drive handlers: `sharepoint.search`, `sharepoint.read`, `sharepoint.download_files`, `onedrive.search`, `onedrive.read`, and `onedrive.download_files` are executable with the appropriate configuration. `onedrive.upload_files` and `sharepoint.upload_files` take inline base64, capped at 32 MiB decoded. The normal download action supports files through 2 MiB and refuses larger content rather than returning a partial file. Experimental large-download code is not wired to the action. Session upload does not raise the inline payload ceiling. Upload replacement is the default when no conflict behavior is supplied.
- Teams `search_messages` has a contract but is not executable in either mode. `send_messages` and `send_chat_message` are delegated-only. The `list_teams`, `list_channels`, `list_chats`, and `read_chat_messages` reads are available in both modes. In application mode `read_chat_messages` addresses a chat by ID, not via the configured user boundary. Optional inbound WSGI helpers are not a configured Teams bot or gateway listener; their conversation registry and deduplication are process-local.
- The four Planner reads are executable in application and delegated modes: `list_plans`, `list_buckets`, `list_tasks`, and `read`. `planner.create_tasks` and `planner.update_tasks` operate on a single task per request; updates require the current task ETag. Plan discovery mode/container matters; see the [permission reference](../microsoft365/references/graph-permissions.md).
- The three To Do reads are executable in application and delegated modes: `list_task_lists`, `search`, and `read`. To Do task creation and update are delegated-only in the execution matrix; their application-mode entries are `not_verified`. See `tests/test_todo_contracts.py`.

## Operator boundaries

- Desktop grant inspection checks Microsoft Graph application role assignments only. A matching grant does not prove access to a particular mailbox, chat, plan, or site. Unknown is not evidence that consent is missing.
- Successful request and successful reconciliation are separate. A missing readback permission can leave an accepted write unverified. An uncertain mutation may already have taken effect; do not replay without reading the exact target.
- Treat projected user content and inline file bytes as sensitive. Sanitized metadata does not make those payloads suitable for public logs, screenshots or issues.
- Package and host dependency advisories can change. Run the CI's clean-wheel audit and review the deployed Hermes host separately. A minimum version or a passing local test is not a security certification.
