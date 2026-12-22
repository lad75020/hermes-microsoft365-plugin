# User Guide

## Features

| Tool | What it does |
| --- | --- |
| `microsoft365_preflight` | Reports local readiness and selected operation status without contacting Graph. |
| `microsoft365_outlook` | Searches and reads messages; creates drafts and sends mail when enabled and approved. |
| `microsoft365_calendar` | Lists calendar events with a bounded result and optional filter; creates and conditionally updates events. |
| `microsoft365_sharepoint` | Discovers sites and lists, reads columns and items, manages supported lists/columns/items, and searches, reads, downloads, or uploads drive files. |
| `microsoft365_onedrive` | Searches a known drive, reads metadata, and downloads or uploads files. |
| `microsoft365_teams` | Lists teams, channels, and chats; reads chat messages. Channel and chat sends are delegated-only. Message search is not exposed. |
| `microsoft365_todo` | Lists To Do lists and reads/searches tasks. Task creation and update are delegated-only at runtime. |
| `microsoft365_planner` | Lists plans, buckets and tasks; reads, creates, and updates tasks. |

The [Graph permission matrix](../microsoft365/references/graph-permissions.md) lists all actions and individual mode exceptions. Seeing an action there does not mean it is enabled in your profile.

## Usage Instructions

1. Follow the [deployment guide](deployment-guide.md) for your profile and sign-in mode. Start with one read-only action.
2. Open a fresh Hermes session after enabling the plugin or changing the tool selection. Ask Hermes to run `microsoft365_preflight`. Check the selected action, mode, and missing requirements.
3. Name the exact resource and operation in your request. For example: "Find the latest five Outlook messages about the budget; do not send or modify anything." For list and task operations, discover the IDs first, then reuse the returned IDs unchanged.
4. Review the result and any truncation marker. For a write, review the exact target and values in the host approval. Ask for exact-target readback when the tool did not confirm the intended postcondition.

## Configuration

Your profile controls which actions are available. Application mode uses an Entra app credential. Delegated mode uses an interactive device-code sign-in with the intended Microsoft account. Graph grants and Hermes action switches are separate. See [settings and defaults](configuration-guide.md).

In Desktop, open **Microsoft 365** from the sidebar or the **Configure Microsoft 365** command when the Desktop extension is available. The wizard steps are **Features**, **Entra conf**, **Identity**, **Authorisation Check**, and **Review**. Save capability changes explicitly with **Save capabilities**; do not enter secrets in the wizard. An application grant check is not an access test against a mailbox, site, or task.

## Common Workflows

### Find and inspect a SharePoint item

1. Find the site with site discovery or `sharepoint.search` without a site/drive scope.
2. List the site's lists, then list a specific list's items. Open one item by site, list, and item ID.
3. To update or delete an item, read its current ETag immediately beforehand. Review the exact list, item, and fields in the approval, then check the outcome. A stale ETag calls for a fresh read and a new decision, not a blind retry.

### Upload to OneDrive or SharePoint

1. Identify the exact drive and item ID or relative item path. Use non-sensitive fixture content for trials. Upload tools take inline `content_base64`, not a local filename; downloading returns inline base64 rather than writing to disk.
2. Choose `fail` to prevent an existing item from being replaced; use `rename` when an alternate filename is acceptable. The default is `replace`, so do not omit this choice for a new file. Review the approved destination and policy.
3. For an important upload, check the exact returned drive item. A metadata confirmation is not a content hash check; download and compare the bytes separately if byte equality matters.

### Prepare mail without sending it

1. Ask Hermes to draft the message, not send it. Review recipients and body before approving `outlook.create_draft`.
2. Open the draft by its returned ID when permitted. Sending mail is a distinct action and needs its own approval. Do not retry an uncertain send until you have checked Sent Items or another independent record.

### Find and update a task

1. List your To Do lists or find the Planner plan and bucket. Open the exact task.
2. For Planner updates, use the task's current ETag. For To Do writes, use delegated mode. Approve only the intended changes.
3. Read the updated task back; do not infer task state from a write acknowledgement alone.

## Troubleshooting

| Symptom | Next step |
| --- | --- |
| Preflight or service tool missing | Check plugin enablement in the right profile. If preflight exists, check whether at least one action for that service is selected and executable. Reload/start a fresh session as appropriate. |
| `authentication_required` | Confirm tenant/app, secret value in application mode, or complete the intended delegated sign-in. Never paste a secret or device code into chat. |
| `permission_denied` or `consent_required` | Verify grants for Microsoft Graph in the correct mode and the actual resource policy. Do not add broad roles just to clear an unknown directory check. |
| `precondition_failed` | Read the exact object again; reconfirm intent and obtain its current ETag if still needed. |
| Truncated or incomplete reads | Refine the supported query or filter. Continuation metadata does not expose a reusable Graph next link. |
| `outcome_unknown`, `unverified`, or `mismatched` | Determine whether this is an uncertain dispatch or an unconfirmed readback. Inspect the exact target before another mutation. See [Graph error triage](runbooks/graph-errors.md). |
