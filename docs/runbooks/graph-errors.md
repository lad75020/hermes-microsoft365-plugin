# Microsoft Graph Error Triage

Record the exact operation, authentication mode, sanitized category, HTTP status or safe correlation ID if available, and whether a write might have left the host. Do not collect authorization headers, raw SDK exceptions, tenant data, file contents, or preauthenticated URLs. Avoid raw response dumps, even for public issue reproduction.

| Category | Check |
| --- | --- |
| `configuration_error`, `validation_error` | Use local preflight and the action schema. Check the configured user boundary, required selectors, field names, and value types. |
| `authentication_required`, `token_refresh_failed` | Verify exact identity and mode. Rotate an expired app secret via the approved store, or repeat authorized delegated sign-in. |
| `consent_required`, `permission_denied` | Review the Graph resource, permission type, and effective workload restriction in the [consent runbook](consent.md). |
| `not_found` | The object may not exist or may not be visible under this identity. Confirm exact IDs through an authorized read. |
| `conflict`, `precondition_failed` | Confirm current object state and intended conflict policy or ETag. Do not replace an existing object to make a smoke test pass. |
| `throttled`, `transport_error`, `service_error` | Respect retry advice for safe reads. If a mutation might have been sent, independently verify before trying again. |
| `unsupported_auth_mode`, `operation_not_implemented` | Compare selected vs executable in preflight. Do not assume that a consent change can make a withheld mode runnable. |

`outcome_unknown` is uncertainty about remote effects, not a separate Graph error category. `confirmed`, `mismatched`, `unverified` and `skipped` refer to reconciliation where the operation reports it. Bounded automatic retries for safe reads do not mean the same protection applies to writes. Upload-session recovery checks server state before resuming eligible fragments; it is not permission to replay the whole upload.
