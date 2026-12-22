# Incident Response

1. Identify the affected Hermes profile, Entra tenant/application, operation and time window. Preserve sanitized status and exact internal correlation IDs; restrict access to any private evidence.
2. Stop new writes by disabling the affected plugin/profile or narrowing its capabilities through the host. Coordinate any host reload with the operator; already running calls can have passed their guard.
3. For credential exposure, use the authorized Entra and host owners to rotate or revoke the affected secret/grants or delegated session as appropriate. Do not send credentials or raw payloads over chat or include them in an issue. Plugin disablement alone is not credential revocation.
4. Verify remote effects against approved audit records or exact affected objects. Separate confirmed changes from unknown ones. Use a reviewed compensating action only after establishing what occurred; do not replay uncertain calls.
5. Report a suspected plugin security flaw privately per [Security policy](../../SECURITY.md). Restore access only after review, local preflight, and an authorized read in the affected scope. See [Rollback](rollback.md).
