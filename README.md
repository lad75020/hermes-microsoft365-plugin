# Microsoft 365 for Hermes Agent

A native, opt-in [Hermes Agent](https://hermes-agent.nousresearch.com/docs/) plugin for Outlook, Calendar, SharePoint, OneDrive, Teams, Microsoft To Do, and Planner. It uses typed Microsoft Graph operations and requires no separate MCP server. Start with a read-only profile; enable individual writes only after checking host approval and tenant access.

This repository is pre-release. The documentation describes the current source, not a guarantee about an older package or the behavior of a particular tenant.

## Quick Start

1. Check the [deployment prerequisites](docs/deployment-guide.md) and choose an approved Hermes profile and Git commit. The manifest declares Hermes `>=0.21.3`; the package supports Python 3.11 through 3.14.
2. Install the reviewed revision initially disabled. Replace `REVIEWED_COMMIT` with the full Git SHA of the reviewed commit:

   ```bash
   hermes plugins install --no-enable --ref REVIEWED_COMMIT lad75020/hermes-microsoft365-plugin
   hermes plugins info microsoft365
   ```

3. Configure the Entra tenant, application, authentication mode, target user where needed, and a narrow capability allow-list. Follow the [consent runbook](docs/runbooks/consent.md). Use scoped secret setup only for application mode; delegated mode uses device-code sign-in.
4. Check `hermes plugins doctor microsoft365 --ci`, then run `hermes plugins enable microsoft365` and open a fresh session in the intended profile.
5. Ask Hermes to run `microsoft365_preflight`. It checks local readiness, not Graph access. Try one authorized read before enabling any write.

## What You Can Do

| Workload | Examples |
| --- | --- |
| Outlook and Calendar | Find messages, create drafts, send mail, list events, and create or update an event. |
| SharePoint and OneDrive | Discover sites/lists and read their items; work with supported list metadata and items; search, read, download or upload drive files. |
| Teams | Discover teams, channels and chats and read chat messages. Channel and chat sends require delegated mode. Message search is not exposed. |
| To Do and Planner | Read tasks and supported task containers. To Do task writes require delegated mode. Planner task updates require a current ETag. |

> [!IMPORTANT]
> Entra permission grants, Hermes action selection, and host approval are separate. A receipt can acknowledge a write without confirming its outcome. For an uncertain write, check the exact target before retrying. Do not enable writes on a host that cannot bind its approval to the final invocation.

## Documentation

| If you want to... | Read |
| --- | --- |
| Use the tools or Desktop wizard | [User guide](docs/user-guide.md) |
| Install, configure, verify or roll back | [Deployment guide](docs/deployment-guide.md), [configuration guide](docs/configuration-guide.md), [runbooks](docs/runbooks/README.md) |
| Check action arguments and Graph permissions | [Operation and permission reference](microsoft365/references/graph-permissions.md) |
| Understand scope, trade-offs and limits | [Architecture](docs/architecture.md), [functional requirements](docs/functional-requirements.md), [known limitations](docs/known-limitations.md), [approval boundary](docs/hermes-core-approval-fix.md) |
| Develop, review or build the package | [Developer guide](docs/developer-guide.md), [release checks](docs/release.md), [source evidence](docs/evidence.md) |

[Support](SUPPORT.md) | [Security](SECURITY.md) | [Contributing](CONTRIBUTING.md) | [Changelog](CHANGELOG.md) | [MIT license](LICENSE)

Derived from [Fabio Motta's Hermes Microsoft 365 plugin](https://github.com/fabiomotta0311/hermes-microsoft365-plugin).
