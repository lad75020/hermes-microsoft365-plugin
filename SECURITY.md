# Security Policy

## Supported versions

This project is pre-release and does not provide production support. Check the exact plugin revision and Hermes host, not only the package version.

## Private reporting

Report suspected vulnerabilities privately to the maintainers through GitHub's security advisory flow where available. Do not put credentials, tenant IDs, tokens, private content, preauthenticated URLs, or exploit details in public issues. Supply the affected versions, sanitized failure metadata, and the behavior that was expected.

## Security boundary

The plugin runs in the Hermes process, not in a sandbox. Microsoft Graph and tenant policy control effective resource access. Use application secrets only through Hermes scoped secret handling, or delegated sign-in with protected SDK cache. Keep capabilities small and use a Hermes host that binds write approval to the exact final arguments. The plugin cannot enforce that host property or reverse a Graph action on its own.

See the [administrative boundary](docs/administrative-resource-boundary.md), [write approval boundary](docs/hermes-core-approval-fix.md), and [incident response](docs/runbooks/incident-response.md).
