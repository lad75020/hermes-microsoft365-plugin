# Administrative Resource Boundary

The plugin is a bounded Microsoft Graph client running inside Hermes. It cannot grant permissions, create Entra identities, or enforce tenant-wide isolation for a credential that is broad outside Hermes.

## User and workload scope

- A declared `user_id` is checked against the configured profile's user for user-scoped operations in both modes. It does not grant application access or allow delegated impersonation.
- Other actions address the specified site, list, drive, team, channel, chat, plan, bucket, or task. The plugin does not convert an operation allow-list into per-resource tenant grants. Use Entra/Graph workload policy and a suitable account to narrow actual access.
- SharePoint list and column administration is limited to declared operations. Column metadata updates are not general schema migration. Planner work is limited to existing plan/bucket/task resources; the plugin is not a plan or group provisioning API.

## Dashboard management

The dashboard manifest exposes a FastAPI router for the host to mount. It relies on host management/profile authorization. The standalone app denies non-read methods by default and is not a public management service. A deployment that embeds the router must enforce its own management boundary. In Desktop, identity is edited via the host settings operation; capabilities save is a separate dashboard management action. The directory check only reads Entra app-role assignments and never changes grants.

See [Configuration](configuration-guide.md), [Approval boundary](hermes-core-approval-fix.md), and [Security policy](../SECURITY.md).
