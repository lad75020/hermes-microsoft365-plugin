# Rollback and Containment

1. Record the current installed source, commit and active Hermes profile with `hermes plugins info microsoft365`. Separately record sanitized operation and remote effects; keep credentials in their secure store.
2. Stop new plugin use with `hermes plugins disable microsoft365`. If needed, use a fresh session or arrange an approved host reload. Check that the plugin is disabled in the intended profile and that fresh sessions no longer expose its tools.
3. For a package rollback, identify a previously reviewed commit from the same source. Reinstall that exact revision using `hermes plugins install --force --no-enable --ref PREVIOUS_REVIEWED_COMMIT lad75020/hermes-microsoft365-plugin`, replacing the placeholder with the actual SHA. Verify source and revision before enabling. Reapply only compatible settings through the host; validate and run a scoped read after enabling.
4. Handle Microsoft-side cleanup separately. Neither disablement nor rollback unsends messages, reverts uploads, terminates active requests or revokes the Entra grant. Inspect exact targets and use an individually approved cleanup or compensating change when permitted.

Do not assume that a version downgrade also downgrades or repairs the Hermes approval host. See the [approval boundary](../hermes-core-approval-fix.md).
