# Configuration Guide

## Overview

Configure each Hermes profile separately. Runtime settings come from the Hermes plugin context when the tools register, not directly from the repository. The active profile's host manages persistence and reload behavior. The [deployment guide](deployment-guide.md) describes the setup sequence.

## Environment Variables

| Name | Default | Required | Behavior |
| --- | --- | --- | --- |
| `MICROSOFT365_CLIENT_SECRET` | Unset | Application mode | Entra secret **value**; read through Hermes scoped secret handling. Not used in delegated mode. Enter through an approved masked prompt, never in the JSON/YAML settings or a command argument. |
| `HERMES_HOME` | Resolved by Hermes | No | Host profile location, not a plugin configuration field. The delegated account record lives under its `microsoft365/` directory. |

## Configuration Files

Hermes persists the plugin's settings under `plugins.entries.microsoft365.settings`. The following is an illustrative fragment, not a file to overwrite; set IDs and capabilities through the host:

```yaml
plugins:
  entries:
    microsoft365:
      settings:
        authentication_mode: delegated
        capabilities:
          outlook:
            search: true
            read: true
```

| Setting | Default | Requirement and meaning |
| --- | --- | --- |
| `tenant_id` | Empty | Entra directory ID; required for a useful Graph configuration. |
| `client_id` | Empty | Entra application/client ID; required in both modes. |
| `user_id` | Empty | Required for user-scoped actions in both modes; use the intended Graph user ID or user principal name. It is not a delegated impersonation switch. |
| `authentication_mode` | `application` | `application` or `delegated`. |
| `capabilities` | Empty mapping | Map known service names to operation booleans. Omitted operations are off. A service-level boolean expands to every action in that service, including writes when `true`; prefer per-action switches. |

## Validation Rules

- Unknown services/operations, non-boolean operation switches, and unsupported authentication modes fail configuration validation. Selection does not override the mode support matrix.
- Calls to user-scoped resources must supply the `user_id` configured for the profile in both modes. Graph still decides whether the application or delegated identity can access that user. Readiness reports required identifiers from its operation metadata, which is not the same as the model argument schema.
- A valid setting is not a credential, a consent grant, a host approval, or a successful tenant test.
- Dashboard configuration readback returns presence booleans, not identity values. Desktop saves non-blank identity edits through Hermes's settings API. The dashboard also implements a full configuration replacement route and a capabilities-only route that replaces just the capability map. Desktop capability selections are pending until saved; the wizard step is stored locally.

## Deployment Profiles

- **Interactive delegated:** allow public client/device-code authentication in the intended Entra registration; configure delegated Graph scopes for selected executable operations. Leave the client secret unset. The SDK uses encrypted token storage (no plaintext fallback); the local account record is separate from cached tokens.
- **Application:** use client credentials, an application permission grant for the exact tenant and workload, and the target user where needed. A plugin allow-list does not restrict permissions granted to the Entra application outside Hermes.
- **Read-only trial:** select only the reads required for a disposable/test workload. Run local preflight and one specific authorized read before expanding scope.

See the [Graph permission matrix](../microsoft365/references/graph-permissions.md) and [consent runbook](runbooks/consent.md).
