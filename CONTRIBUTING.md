# Contributing

Start with the [developer guide](docs/developer-guide.md) for the isolated test environment and [release checks](docs/release.md) for host and package validation. Read the [review policy](docs/review-policy.md) before submitting.

- Keep public operations, argument contracts, exact SDK requests, and user documentation in sync. Removing or renaming an operation is an explicit product decision, not a refactor.
- Reproduce runtime changes with focused tests first. Use real generated Graph SDK and Kiota builders/model serialization with controlled transport. Run the full suite against the host contract where possible.
- Never use live credentials or tenant data in unit tests. Do not commit raw responses, private identifiers, or claims of remote verification without approved evidence.
- Submit focused changes and include the exact checks exercised. Separate local, CI, and tenant observations. Use focused conventional commits such as `docs:`, `test:`, or `fix:`.
