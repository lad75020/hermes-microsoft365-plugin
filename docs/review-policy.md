# Review Policy

## Merge evidence

Require the `ci-gate` check and a maintainer review before merge. `.github/CODEOWNERS` declares repository owners and highlights release/runbook paths; check the target repository's actual branch protection rather than assuming this file enforces it.

## Acceptance criteria

- The operation registry, public schema, guard, native handler, and SDK request agree. A capability flag must not promote a withheld mode.
- Credential resolution follows validation. A valid write asks for host approval; the host must authorize the final payload. Readback and unknown outcomes are explicit.
- Tests use deterministic fixtures and strict SDK request/response contracts, not actual tenant credentials. Verify native registration, dashboard-loader boundaries, and exact dependency environments where relevant.
- Changed documentation matches the runtime matrix and separates local tests, static permission citations, directory grants, and live tenant evidence.
- The release artifact matches the reviewed commit; link CI evidence and document any unverified claims. See [Release checks](release.md).
