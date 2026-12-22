# Release Checks

This repository builds evidence artifacts, not automatic publications. The identity and Python compatibility range are in [pyproject.toml](../pyproject.toml); match the version and dependencies in [plugin.yaml](../microsoft365/plugin.yaml) before a release. Record the exact source commit and host contract tested.

## Local checks

Use the [developer test environment](developer-guide.md), then run:

```bash
uv lock --check
python -m compileall -q microsoft365
python -m hermes_cli.plugin_validate microsoft365
hermes plugins doctor microsoft365 --ci
uv build --wheel --out-dir dist
python scripts/release_smoke.py dist/*.whl
python scripts/generate_sbom.py --output dist/hermes-microsoft365-plugin.cdx.json
```

Start with a clean output directory so the wheel glob identifies just the new artifact. The smoke script creates an isolated environment, installs the wheel and checks its metadata and import/registration entry point. It does not install the plugin in a live Hermes profile or contact Graph.

## CI and release artifacts

- [CI](../.github/workflows/ci.yml) tests the supported Python minors against pinned Hermes revisions, enforces coverage, validates manifests, builds a wheel, runs isolated install smoke and audits a clean wheel environment. It also checks for secrets in tracked files and checks diff hygiene. `ci-gate` aggregates the test matrix.
- [Release artifacts](../.github/workflows/release-artifacts.yml) is manually dispatched. It builds the wheel twice and compares the SHA-256 digests, runs the install smoke, generates a lockfile-derived CycloneDX SBOM and adds `SHA256SUMS`. The workflow uploads these as temporary GitHub Actions evidence, not to PyPI or a GitHub Release.
- Record separate evidence for the lock, clean-wheel dependency tree, and deployed host. They are different dependency environments. Identify tested hosts and any live workload checks; do not promote offline evidence to tenant verification.

See the [review policy](review-policy.md) and [rollback runbook](runbooks/rollback.md).
