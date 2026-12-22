# Developer Guide

## Development Environment Setup

Install uv and a supported Python (3.11-3.14). Use a reviewed Hermes source checkout: the complete tests import host modules, and this repository's Python package does not install Hermes as a dependency. Follow [CI](../.github/workflows/ci.yml) for exact host revisions. On Python 3.14, CI keeps the Hermes 0.23.6 environment separate from the plugin test environment to preserve their separate dependency graphs.

From the plugin repository, using Bash or Zsh, substitute `REVIEWED_HERMES_SOURCE` for the upstream checkout path:

```bash
uv lock --check
uv sync --locked --extra test
host=REVIEWED_HERMES_SOURCE
host_site=$("$host/.venv/bin/python" -c 'import sysconfig; print(sysconfig.get_path("purelib"))')
work=$(mktemp -d)
HERMES_HOME="$work/home" PYTHONPATH="$PWD:$host:$host_site"   uv run --no-sync python -m pytest -q --basetemp "$work/pytest"
```

This layout assumes the host has its own prepared `.venv`; use the equivalent purelib path for a different managed environment. Re-sync after lock changes. Do not copy real credentials into the test home. No Microsoft tenant is required by the offline suite.

## Project Structure

Start with `microsoft365/contract.py` (operation metadata) and `validation.py` (argument contracts). Then follow `registration.py` to `handlers/`, `execution.py`, `client.py`, and result helpers. The [architecture](architecture.md) maps the UI, dashboard and optional inbound entry points. Tests are organized by boundary and service, not by a generic API framework.

## Coding Conventions

- Use explicit per-action schemas and SDK builder/model types. Do not add a generic URL, untyped network escape hatch, or raw response return path.
- Keep argument and identity validation in the shared guard; do not make handlers rely on approval or exposed schema alone.
- Normalize errors centrally through `errors.py`. Keep raw exception bodies, tokens, preauthenticated URLs, and private payloads out of result/error metadata.
- Hermes may load `dashboard/plugin_api.py` by file path without a package parent. Verify standalone entry loading as well as a normal package import.

## Testing

Use `python -m pytest -q` under the environment above. Focus on the affected handler suite, registration schema and mode tests, and `tests/test_sdk_contract_reads.py` / `tests/test_sdk_contract_writes.py`. Strict tests exercise real generated SDK builders and request information with an isolated transport. Effects reported by these tests are not tenant evidence. CI uses `--cov=microsoft365 --cov-report=term-missing --cov-fail-under=90`.

If imports such as `agent.secret_scope`, `tools.registry`, or `hermes_constants` fail, verify the host and its dependencies are on the test import path. If registry or documentation drift tests fail, align the assertions and documentation with the intended current contract, not stale prose.

## Adding New Features

1. Add the supported operation and endpoint/mode evidence to `contract.py`; say when an auth mode or permission is not verified. Do not infer the equivalent rights from another API resource.
2. Define its accepted arguments and real cross-field checks in `validation.py` so the schema and runtime agree. Add a service handler and typed request/response coverage. If it writes, preserve the approval signal, avoid blind replay, and design exact-target reconciliation.
3. Add positive and negative tests of registration, dispatch, SDK serialization, and result/error bounds. Refresh the [operation reference](../microsoft365/references/graph-permissions.md) and any affected runbook. Keep remote verification as `not_tested` without approved evidence.

For example, to follow SharePoint item updates, start with `sharepoint.update_item`, inspect the required ETag in `validation.py`, then trace the typed PATCH and exact readback in the SharePoint module under [service handlers](../microsoft365/handlers/). See [Contributing](../CONTRIBUTING.md) and the [review policy](review-policy.md) for change submission.
