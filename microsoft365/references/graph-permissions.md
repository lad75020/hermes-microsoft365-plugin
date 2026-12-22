# Microsoft Graph Operation and Permission Reference

The tables are derived from `OPERATION_REGISTRY` in [contract.py](../contract.py). Application entries are Entra application roles; delegated entries are OAuth scopes. A permission listed here is a static endpoint claim, not a consent grant or evidence of access in your tenant. The registry marks remote verification `not_tested`.

`microsoft365_SERVICE` takes an `action` equal to the suffix after the dot. `microsoft365_preflight` takes no operation arguments. Read/write describes the Hermes side-effect policy: a read-only Graph search can internally use POST without becoming an approved external write. A write requires host approval, even with Graph consent. See the [user guide](../../docs/user-guide.md) and [consent runbook](../../docs/runbooks/consent.md).

## Operations and permissions

| Operation | Access | Application role | Delegated scope | Microsoft endpoint evidence |
| --- | --- | --- | --- | --- |
| `calendar.create_events` | Write | `Calendars.ReadWrite` | `Calendars.ReadWrite` | [1](https://learn.microsoft.com/en-us/graph/api/user-post-events) |
| `calendar.search` | Read | `Calendars.Read` | `Calendars.Read` | [1](https://learn.microsoft.com/en-us/graph/api/user-list-events) |
| `calendar.update_events` | Write | `Calendars.ReadWrite` | `Calendars.ReadWrite` | [1](https://learn.microsoft.com/en-us/graph/api/event-update) |
| `onedrive.download_files` | Read | `Files.Read.All` | `Files.Read.All` | [1](https://learn.microsoft.com/en-us/graph/api/driveitem-get-content) |
| `onedrive.read` | Read | `Files.Read.All` | `Files.Read.All` | [1](https://learn.microsoft.com/en-us/graph/api/driveitem-get) |
| `onedrive.search` | Read | `Files.Read.All` | `Files.Read.All` | [1](https://learn.microsoft.com/en-us/graph/api/driveitem-search) |
| `onedrive.upload_files` | Write | `Files.ReadWrite.All` | `Files.ReadWrite.All` | [1](https://learn.microsoft.com/en-us/graph/api/driveitem-put-content) |
| `outlook.create_draft` | Write | `Mail.ReadWrite` | `Mail.ReadWrite` | [1](https://learn.microsoft.com/en-us/graph/api/user-post-messages) |
| `outlook.read` | Read | `Mail.Read` | `Mail.Read` | [1](https://learn.microsoft.com/en-us/graph/api/message-get) |
| `outlook.search` | Read | `Mail.Read` | `Mail.Read` | [1](https://learn.microsoft.com/en-us/graph/api/user-list-messages) |
| `outlook.send` | Write | `Mail.Send` | `Mail.Send` | [1](https://learn.microsoft.com/en-us/graph/api/user-sendmail), [2](https://learn.microsoft.com/en-us/graph/api/message-send) |
| `planner.create_tasks` | Write | `Tasks.ReadWrite.All` | `Tasks.ReadWrite` | [1](https://learn.microsoft.com/en-us/graph/api/planner-post-tasks) |
| `planner.list_buckets` | Read | `Tasks.Read.All` | `Tasks.Read` | [1](https://learn.microsoft.com/en-us/graph/api/planner-list-buckets) |
| `planner.list_plans` | Read | `Tasks.Read.All` | `Tasks.Read` | [1](https://learn.microsoft.com/en-us/graph/api/planner-list-plans) |
| `planner.list_tasks` | Read | `Tasks.Read.All` | `Tasks.Read` | [1](https://learn.microsoft.com/en-us/graph/api/plannerplan-list-tasks) |
| `planner.read` | Read | `Tasks.Read.All` | `Tasks.Read` | [1](https://learn.microsoft.com/en-us/graph/api/plannertask-get) |
| `planner.update_tasks` | Write | `Tasks.ReadWrite.All` | `Tasks.ReadWrite` | [1](https://learn.microsoft.com/en-us/graph/api/plannertask-update) |
| `sharepoint.create_column` | Write | `Sites.Manage.All` | `Sites.Manage.All` | [1](https://learn.microsoft.com/en-us/graph/api/list-post-columns) |
| `sharepoint.create_item` | Write | `Sites.ReadWrite.All` | `Sites.ReadWrite.All` | [1](https://learn.microsoft.com/en-us/graph/api/listitem-create) |
| `sharepoint.create_list` | Write | `Sites.Manage.All` | `Sites.Manage.All` | [1](https://learn.microsoft.com/en-us/graph/api/list-create) |
| `sharepoint.delete_item` | Write | `Sites.ReadWrite.All` | `Sites.ReadWrite.All` | [1](https://learn.microsoft.com/en-us/graph/api/listitem-delete) |
| `sharepoint.download_files` | Read | `Files.Read.All` | `Files.Read.All` | [1](https://learn.microsoft.com/en-us/graph/api/driveitem-get-content) |
| `sharepoint.get_item` | Read | `Sites.Read.All` | `Sites.Read.All` | [1](https://learn.microsoft.com/en-us/graph/api/listitem-get) |
| `sharepoint.list_columns` | Read | `Sites.Read.All` | `Sites.Read.All` | [1](https://learn.microsoft.com/en-us/graph/api/list-list-columns) |
| `sharepoint.list_items` | Read | `Sites.Read.All` | `Sites.Read.All` | [1](https://learn.microsoft.com/en-us/graph/api/listitem-list) |
| `sharepoint.list_lists` | Read | `Sites.Read.All` | `Sites.Read.All` | [1](https://learn.microsoft.com/en-us/graph/api/list-list) |
| `sharepoint.list_sites` | Read | `Sites.Read.All` | `Sites.Read.All` | [1](https://learn.microsoft.com/en-us/graph/api/site-list), [2](https://learn.microsoft.com/en-us/graph/api/site-search) |
| `sharepoint.read` | Read | `Sites.Read.All` | `Sites.Read.All` | [1](https://learn.microsoft.com/en-us/graph/api/driveitem-get) |
| `sharepoint.search` | Read | `Sites.Read.All` | `Sites.Read.All` | [1](https://learn.microsoft.com/en-us/graph/api/site-list), [2](https://learn.microsoft.com/en-us/graph/api/driveitem-search), [3](https://learn.microsoft.com/en-us/graph/api/site-get) |
| `sharepoint.update_column` | Write | `Sites.Manage.All` | `Sites.Manage.All` | [1](https://learn.microsoft.com/en-us/graph/api/columndefinition-update) |
| `sharepoint.update_item` | Write | `Sites.ReadWrite.All` | `Sites.ReadWrite.All` | [1](https://learn.microsoft.com/en-us/graph/api/listitem-update) |
| `sharepoint.upload_files` | Write | `Files.ReadWrite.All` | `Files.ReadWrite.All` | [1](https://learn.microsoft.com/en-us/graph/api/driveitem-put-content) |
| `teams.list_channels` | Read | `Channel.ReadBasic.All` | `Channel.ReadBasic.All` | [1](https://learn.microsoft.com/en-us/graph/api/channel-list) |
| `teams.list_chats` | Read | `Chat.ReadBasic.All` | `Chat.Read` | [1](https://learn.microsoft.com/en-us/graph/api/chat-list) |
| `teams.list_teams` | Read | `Team.ReadBasic.All` | `Team.ReadBasic.All` | [1](https://learn.microsoft.com/en-us/graph/api/user-list-joinedteams) |
| `teams.read_chat_messages` | Read | `Chat.Read.All` | `Chat.Read` | [1](https://learn.microsoft.com/en-us/graph/api/chat-list-messages) |
| `teams.search_messages` | Read | None (`unsupported_auth_mode`; not executable) | `Chat.Read`, `ChannelMessage.Read.All` (static scope claims; not executable) | [1](https://learn.microsoft.com/en-us/graph/api/search-query) |
| `teams.send_chat_message` | Write | None (`unsupported_auth_mode`; not executable) | `ChatMessage.Send` | [1](https://learn.microsoft.com/en-us/graph/api/chat-post-messages) |
| `teams.send_messages` | Write | None (`unsupported_auth_mode`; not executable) | `ChannelMessage.Send` | [1](https://learn.microsoft.com/en-us/graph/api/channel-post-messages) |
| `todo.create_tasks` | Write | `Tasks.ReadWrite.All` (`not_verified`; not executable) | `Tasks.ReadWrite` | [1](https://learn.microsoft.com/en-us/graph/api/todotasklist-post-tasks) |
| `todo.list_task_lists` | Read | `Tasks.Read.All` | `Tasks.Read` | [1](https://learn.microsoft.com/en-us/graph/api/todo-list-lists) |
| `todo.read` | Read | `Tasks.Read.All` | `Tasks.Read` | [1](https://learn.microsoft.com/en-us/graph/api/todotask-get) |
| `todo.search` | Read | `Tasks.Read.All` | `Tasks.Read` | [1](https://learn.microsoft.com/en-us/graph/api/todotasklist-list-tasks) |
| `todo.update_tasks` | Write | `Tasks.ReadWrite.All` (`not_verified`; not executable) | `Tasks.ReadWrite` | [1](https://learn.microsoft.com/en-us/graph/api/todotask-update) |


## Planner endpoint claims

These endpoint-level application-role claims are `documented_not_verified`. Plan discovery has separate unscoped and group-scoped endpoints. An implemented endpoint is not proof of tenant access.

| Operation | Graph endpoint | Application roles | Claim status | Implementation | Evidence page |
| --- | --- | --- | --- | --- | --- |
| `planner.list_plans` | `GET /planner/plans` | `Tasks.Read.All` | `documented_not_verified` | `implemented` | `https://learn.microsoft.com/en-us/graph/api/planner-list-plans` |
| `planner.list_plans` | `GET /groups/{group_id}/planner/plans` | `Tasks.Read.All` | `documented_not_verified` | `implemented` | `https://learn.microsoft.com/en-us/graph/api/planner-list-plans` |
| `planner.list_buckets` | `GET /planner/plans/{plan_id}/buckets` | `Tasks.Read.All` | `documented_not_verified` | `implemented` | `https://learn.microsoft.com/en-us/graph/api/planner-list-buckets` |
| `planner.list_tasks` | `GET /planner/plans/{plan_id}/tasks` | `Tasks.Read.All` | `documented_not_verified` | `implemented` | `https://learn.microsoft.com/en-us/graph/api/plannerplan-list-tasks` |
| `planner.read` | `GET /planner/tasks/{planner_task_id}` | `Tasks.Read.All` | `documented_not_verified` | `implemented` | `https://learn.microsoft.com/en-us/graph/api/plannertask-get` |
| `planner.create_tasks` | `POST /planner/tasks` | `Tasks.ReadWrite.All` | `documented_not_verified` | `implemented` | `https://learn.microsoft.com/en-us/graph/api/planner-post-tasks` |
| `planner.update_tasks` | `PATCH /planner/tasks/{planner_task_id}` | `Tasks.ReadWrite.All` | `documented_not_verified` | `implemented` | `https://learn.microsoft.com/en-us/graph/api/plannertask-update` |

## Microsoft To Do endpoint claims

These application-role claims describe the endpoints; they do not enable application writes. Application writes remain `not_verified`:

> the application permission of this write is unverified: no endpoint reference was re-read offline and no test tenant was contacted (R10; remote verification is WP16)

| Operation | Graph endpoint | Application roles | Claim status | Implementation | Evidence page |
| --- | --- | --- | --- | --- | --- |
| `todo.list_task_lists` | `GET /users/{user_id}/todo/lists` | `Tasks.Read.All` | `documented_not_verified` | `implemented` | `https://learn.microsoft.com/en-us/graph/api/todo-list-lists` |
| `todo.search` | `GET /users/{user_id}/todo/lists/{todo_list_id}/tasks` | `Tasks.Read.All` | `documented_not_verified` | `implemented` | `https://learn.microsoft.com/en-us/graph/api/todotasklist-list-tasks` |
| `todo.read` | `GET /users/{user_id}/todo/lists/{todo_list_id}/tasks/{todo_task_id}` | `Tasks.Read.All` | `documented_not_verified` | `implemented` | `https://learn.microsoft.com/en-us/graph/api/todotask-get` |
| `todo.create_tasks` | `POST /users/{user_id}/todo/lists/{todo_list_id}/tasks` | `Tasks.ReadWrite.All` | `documented_not_verified` | `implemented` | `https://learn.microsoft.com/en-us/graph/api/todotasklist-post-tasks` |
| `todo.update_tasks` | `PATCH /users/{user_id}/todo/lists/{todo_list_id}/tasks/{todo_task_id}` | `Tasks.ReadWrite.All` | `documented_not_verified` | `implemented` | `https://learn.microsoft.com/en-us/graph/api/todotask-update` |

Where an endpoint citation is absent it is shown as `not recorded`. The To Do list task search supports client-side status filtering; it is bounded by the pages/items collected. The task-field allow-list is `body`, `due_date_time`, `status`, `title`. Create and update have additional validation for the requested fields.

## Tool argument inventory

Every call requires `action`. These are the registered schema's top-level fields, not complete validity rules: some fields are conditionally required or explicitly refused by the runtime. In particular, a user-scoped call needs the configured `user_id` in both modes. Unknown keys and inappropriate combinations fail validation. See [validation.py](../validation.py) for types, field-level restrictions and mode-specific rules. A schema shape does not enable a mode that the preceding table marks unavailable.

| Operation | Schema-required fields besides `action` | Other named schema fields |
| --- | --- | --- |
| `calendar.create_events` | `end_date_time`, `start_date_time`, `subject`, `user_id` | `attendees`, `body`, `is_all_day`, `location`, `time_zone`, `transaction_id`, `verify` |
| `calendar.search` | `user_id` | `end_date_time`, `filter`, `start_date_time`, `time_zone`, `top` |
| `calendar.update_events` | `etag`, `event_id`, `fields`, `user_id` | None |
| `onedrive.download_files` | `drive_id` | `item_id`, `item_path` |
| `onedrive.read` | `drive_id` | `item_id`, `item_path`, `select` |
| `onedrive.search` | `query` | `drive_id`, `site_id`, `top` |
| `onedrive.upload_files` | `content_base64`, `drive_id` | `chunk_size`, `conflict_behavior`, `content_type`, `item_id`, `item_path`, `overwrite`, `verify` |
| `outlook.create_draft` | `subject`, `to_recipients`, `user_id` | `bcc_recipients`, `body`, `cc_recipients`, `verify` |
| `outlook.read` | `message_id`, `user_id` | `select` |
| `outlook.search` | `user_id` | `filter`, `query`, `select`, `top` |
| `outlook.send` | `user_id` | `bcc_recipients`, `body`, `cc_recipients`, `message_id`, `save_to_sent_items`, `subject`, `to_recipients` |
| `planner.create_tasks` | `bucket_id`, `plan_id`, `title` | `due_date_time`, `percent_complete`, `priority`, `start_date_time` |
| `planner.list_buckets` | `plan_id` | None |
| `planner.list_plans` | None | `group_id` |
| `planner.list_tasks` | `plan_id` | `top` |
| `planner.read` | `planner_task_id` | None |
| `planner.update_tasks` | `etag`, `fields`, `planner_task_id` | None |
| `sharepoint.create_column` | `column_type`, `display_name`, `list_id`, `site_id` | `choices`, `description`, `enforce_unique_values`, `hidden`, `indexed`, `name`, `required` |
| `sharepoint.create_item` | `fields`, `list_id`, `site_id` | None |
| `sharepoint.create_list` | `display_name`, `site_id` | `description` |
| `sharepoint.delete_item` | `etag`, `item_id`, `list_id`, `site_id` | None |
| `sharepoint.download_files` | `drive_id` | `item_id`, `item_path` |
| `sharepoint.get_item` | `item_id`, `list_id`, `site_id` | `select` |
| `sharepoint.list_columns` | `list_id`, `site_id` | `top` |
| `sharepoint.list_items` | `list_id`, `site_id` | `filter`, `select`, `top` |
| `sharepoint.list_lists` | `site_id` | `top` |
| `sharepoint.list_sites` | Application: None; delegated: `query` | Application: `query`, `top`; delegated: `top` |
| `sharepoint.read` | `drive_id` | `item_id`, `item_path`, `select` |
| `sharepoint.search` | `query` | `drive_id`, `site_id`, `top` |
| `sharepoint.update_column` | `column_id`, `list_id`, `site_id` | `description`, `display_name`, `enforce_unique_values`, `hidden`, `indexed`, `required` |
| `sharepoint.update_item` | `etag`, `fields`, `item_id`, `list_id`, `site_id` | None |
| `sharepoint.upload_files` | `content_base64`, `drive_id` | `chunk_size`, `conflict_behavior`, `content_type`, `item_id`, `item_path`, `overwrite`, `verify` |
| `teams.list_channels` | `team_id` | `select` |
| `teams.list_chats` | `user_id` | `top` |
| `teams.list_teams` | `user_id` | None |
| `teams.read_chat_messages` | `chat_id` | `top` |
| `teams.search_messages` | `query` | `from_`, `size` |
| `teams.send_chat_message` | `body`, `chat_id` | `content_type` |
| `teams.send_messages` | `body`, `channel_id`, `team_id` | `content_type` |
| `todo.create_tasks` | `fields`, `todo_list_id`, `user_id` | None |
| `todo.list_task_lists` | `user_id` | `top` |
| `todo.read` | `todo_list_id`, `todo_task_id`, `user_id` | `select` |
| `todo.search` | `todo_list_id`, `user_id` | `select`, `title`, `top` |
| `todo.update_tasks` | `fields`, `todo_list_id`, `todo_task_id`, `user_id` | None |

## Constraints not captured by a list of fields

- Outlook draft creation also needs `body` at runtime. For send, provide either the existing `message_id` or a composed message with `subject` and `to_recipients`; do not combine the forms. Sending an existing draft is distinct from constructing and sending a message. The tool does not verify delivery.
- Calendar search uses a bounded calendar events collection with optional `filter`, not a calendar-view time window. `start_date_time`, `end_date_time`, and `time_zone` are refused by that handler. Calendar updates take `etag` and a supported `fields` object.
- OneDrive search requires `query` and `drive_id` at runtime, accepts optional `top`, and rejects `site_id` despite its presence in the schema. For file read/download/upload, set exactly one of `item_id` and `item_path` with the drive ID. Upload defaults to `application/octet-stream` and `replace`; select `fail` explicitly for no-overwrite. The legacy `overwrite` and `conflict_behavior` are mutually exclusive. `verify: false` skips upload reconciliation.
- `sharepoint.search` without site or drive scope searches sites; `drive_id` searches a specific drive; `site_id` searches the selected site's drive. For explicit `sharepoint.list_sites`, the delegated schema requires `query`. Column creation ties `choices` to `column_type: choice`; column updates accept supported metadata, not type changes.
- For `planner.list_plans`, `group_id` selects a group's plans; omitting it uses the unscoped planner plan builder. This is not a guarantee of full tenant inventory. Planner writes use an existing plan/bucket or task ID; `update_tasks` uses a current ETag.
- For To Do, application task writes remain withheld. `fields` is a closed object for task changes, not a raw Graph payload.

The [implementation limits](../../docs/known-limitations.md) distinguish Graph endpoint claims, local executability and tenant evidence.