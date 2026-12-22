# Support

This plugin is an opt-in pre-release, without a production-support commitment. Offline tests and local preflight do not certify tenant behavior. Check [known limitations](docs/known-limitations.md) for operation and host boundaries.

## Before opening an issue

1. Record your plugin's actual revision/version, Hermes version, Python version, authentication mode, and exact operation.
2. Run local preflight and follow the [Graph error runbook](docs/runbooks/graph-errors.md). If a write is uncertain, check the exact target before retrying.
3. Search existing GitHub issues. Report a small redacted reproduction, sanitized category/status and expected behavior. Do not attach configuration secrets, app/user/tenant IDs, message or file content, raw Graph payloads, or preauthenticated URLs.

Use the GitHub issue templates for non-sensitive reports and the [security policy](SECURITY.md) for private vulnerability reporting. For operator procedures, use the [runbooks](docs/runbooks/README.md).
