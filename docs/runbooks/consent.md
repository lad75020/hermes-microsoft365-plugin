# Microsoft Entra Consent

1. Identify the exact tenant, application/client ID, user where applicable, Graph operation, and target resources. Read the selected action's mode and permission metadata from `microsoft365_preflight` or the [permission matrix](../../microsoft365/references/graph-permissions.md).
2. In Entra, add permissions under the **Microsoft Graph** API resource, not a similarly named permission on another API. Choose **Application permissions** for app-only or **Delegated permissions** for interactive sign-in. Use the approved consent path and grant only the reviewed scope. Tenant settings can require administrators even for some delegated flows.
3. For application authentication, enter the Entra secret value through Hermes's scoped secret setup. For delegated authentication, configure public client/device-code access, leave the secret unset, and sign in using the approved account. Do not put secret values, codes, or tokens in tickets or chat.
4. Verify the grant in Entra for the exact tenant, client and permission type. The Desktop directory check can report `granted`, `not_granted`, or `unknown` per permission; it can only evaluate application assignments. A directory denial or incomplete enumeration stays unknown. Do not add directory privileges solely to eliminate an unknown diagnostic.
5. Run local preflight and an approved [workload smoke test](tenant-smoke.md). If a write is accepted but reconciliation is unverified, independently read the exact target with an authorized identity. Do not broaden grants without a separate scope decision.

Application roles ending in `.All` can reach more resources than the requested task. Disabling a plugin action does not revoke the Entra grant.
