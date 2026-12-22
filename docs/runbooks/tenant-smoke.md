# Tenant Smoke Test

## Scope

Use an approved test tenant or an explicitly approved disposable resource. Record the installed source commit, host/Python version, mode, action, and scope. No part of this runbook represents a successful live test by itself. Do not run writes simply because the documentation is being checked.

## Read first

1. Run `microsoft365_preflight`. Note local status and choose one selected executable read. Obtain consent or correct settings if needed; do not add permissions without approval.
2. Read a known item and independently match its exact ID or visible state. For SharePoint, one path is `sharepoint.search` for a known site term, then `sharepoint.list_lists` on the returned site ID. Test each additional required workload separately. A site read does not prove access to drive content, lists in a different site, or a mutation.
3. Record whether the result completed or truncated. Do not use partial output as evidence that an object is absent.

## Optional write

1. Confirm the host approval path and fixture boundary. Pick a unique test object name, expected values, and an approved cleanup plan. Use `conflict_behavior: fail` for a new upload to prevent accidental replacement. For conditional updates/deletes, read and use the exact current ETag.
2. Review and approve the exact mutation. Record the sanitized receipt and reconciliation outcome separately.
3. Independently read the resulting object or confirm removal with the same exact identifiers. If testing byte equality, compare the downloaded bytes with the fixture within the supported download bound. If verifying send, use an approved test recipient and separate recipient/sent evidence.
4. Report accepted but unverified, confirmed, or failed separately. If remote effects are uncertain, do not replay. Clean up only the approved fixtures; note items that remain or effects that cannot be undone.

## Triage

| Status | Next step |
| --- | --- |
| `authentication_required` | Recheck the intended identity and sign-in/secret state. |
| `permission_denied` | Verify the Graph API permission type and exact resource policy. |
| `precondition_failed` | Obtain a fresh read/ETag and review the intended change again. |
| `throttled` | Wait as advised for reads. For writes, verify target state before another attempt. |
| `transport_error` | Treat a possibly submitted write as uncertain until independent readback. |

See [Graph error triage](graph-errors.md) for recording a safe failure report.
