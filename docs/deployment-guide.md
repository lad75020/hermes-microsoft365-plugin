# Deployment Guide

## Prerequisites

- Hermes Agent `>=0.21.3` is the package's declared minimum. Check that the chosen host supports native plugin loading, scoped secrets, and final-argument approval binding before enabling writes. Desktop requires a host with the Desktop plugin SDK and dashboard management support.
- Python `>=3.11,<3.15`; all Graph/Azure Identity/Kiota versions are pinned in `pyproject.toml` and `microsoft365/plugin.yaml`. Use the host-managed plugin dependency workflow rather than modifying the host environment by hand.
- An Entra registration in the intended tenant, with the correct Microsoft Graph permission type; the application secret value only for application mode; interactive sign-in and protected token storage for delegated mode. HTTPS access to Microsoft identity and Graph services is required for live use. File transfer may also need Graph-provided Microsoft storage endpoints.
- No separate database, migrations, MCP process, or container is required for native chat tools. The optional WSGI Teams components require separate hosting/integration; this repository does not deploy them.

## Build and Release

The working package declares version `0.1.0a4`; the version string is not proof that a particular published tag includes the current checkout's behavior. To produce an evidence wheel, see [Release checks](release.md). CI builds and tests artifacts; it does not deploy to a tenant or publish to a registry.

## Deployment Process

1. Select the intended Hermes profile. Use the reviewed Git commit SHA from this repository, not a floating branch. Substitute the actual Git commit for `REVIEWED_COMMIT` in the following command:

   ```bash
   hermes plugins install --no-enable --ref REVIEWED_COMMIT lad75020/hermes-microsoft365-plugin
   hermes plugins info microsoft365
   ```

   Review the requested Python dependencies and confirm that the installed source/commit and disabled state match the plan. `--no-deps` deliberately skips dependency installation; it is not the normal setup path.
2. Follow the [consent runbook](runbooks/consent.md). Configure the intended tenant, client, mode, and user boundary where applicable. Select only the required read actions before first enablement. The host command `hermes plugins config microsoft365` edits manifest settings and handles the secret prompt; use the profile's supported settings UI for the capability map if needed. Do not supply a client secret for delegated mode.
3. Run `hermes plugins doctor microsoft365 --ci`. Enable with `hermes plugins enable microsoft365`. Open a fresh session in that profile; if the host requests a reload, arrange it at an approved time. Confirm the [host approval boundary](hermes-core-approval-fix.md) before selecting any write actions.
4. If you want Desktop setup, enable the Microsoft 365 Desktop extension separately if it is offered but disabled; look for the **Microsoft 365** sidebar entry. Desktop wizard settings do not install the package or grant Entra permissions.
5. Run the [tenant smoke test](runbooks/tenant-smoke.md) against an approved target. Test a read first; each optional write requires host approval, an explicit fixture, and exact-target verification.

## Health Checks and Monitoring

| Check | What it proves |
| --- | --- |
| `hermes plugins info microsoft365` | Installed source, revision/metadata and enablement as reported by the host. |
| `hermes plugins doctor microsoft365 --ci` | Host loader/registration diagnostics, not tenant access. |
| `microsoft365_preflight` | Local settings, SDK imports and per-mode operation status; no Graph call. |
| Desktop Authorisation Check | Optional directory evidence for application role assignments; not delegated or workload verification. |
| Exact authorized workload read | That action and target worked for that identity at the time checked. |

No standalone health or metrics service is defined. Use sanitized operation/category/status metadata and available request IDs; avoid dumping host or Graph request bodies.

## Operational Procedures

Use the [operations runbooks](runbooks/README.md) for credential and consent changes, incident handling, error triage and rollback. Updating or disabling the plugin does not revoke tenant permissions, erase host data, or compensate completed mutations. No live rollback or deployment was performed to verify this guide.
