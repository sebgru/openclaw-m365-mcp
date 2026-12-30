# OpenClaw Microsoft 365 Mail MCP

[![CI](https://github.com/sebgru/openclaw-m365-mcp/actions/workflows/ci.yml/badge.svg)](https://github.com/sebgru/openclaw-m365-mcp/actions/workflows/ci.yml)
[![codecov](https://codecov.io/github/sebgru/openclaw-m365-mcp/branch/main/graph/badge.svg)](https://codecov.io/github/sebgru/openclaw-m365-mcp)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Python](https://img.shields.io/badge/Python-3.12-3776AB?logo=python&logoColor=white)](pyproject.toml)

A planned Python 3.12 service for working with Microsoft 365 email from
OpenClaw. It will run in its own container alongside OpenClaw and use the
official MCP Python SDK with Streamable HTTP.

## Status

Scaffold only. The only implemented endpoint is unauthenticated
`GET /healthz`, which returns a static `OK` without configuration details.
The scaffold has no MCP endpoint, Microsoft Graph integration, Microsoft
login, or mailbox access.

## Planned tools

| Tool | Purpose |
| --- | --- |
| `search_messages` | Find matching email messages. |
| `read_message` | Read a selected message. |
| `create_draft` | Save a new draft without sending it. |
| `create_reply_draft` | Save a reply draft without sending it. |

## Planned security model

The service will handle Microsoft sign-in itself and keep the token in
a private service volume that is not shared with OpenClaw. The MCP wrapper
will expose only the four tools above: no send, delete, or move operation.
Microsoft Graph's `Mail.ReadWrite` permission itself allows deleting and
moving messages, so the wrapper's code, not that permission, will enforce
those restrictions. The service will never request `Mail.Send`, so its
Microsoft Graph token will not authorize sending.

The scaffold image runs as a non-root user on port 8080 by default. It
requires no writable root filesystem or Linux capabilities. No credentials
are required for the scaffold or included in its build context. CI builds
and scans the image; publishing to GitHub Container Registry is triggered
only by pushes of tags matching `v*.*.*`.

## Development

This repository includes a VS Code devcontainer (`.devcontainer/`) with the same
local development tools used by CI. It bind-mounts the host's `~/.gitconfig`,
`~/.ssh`, and `~/.config/gh` into the container, so `git` and `gh` reuse the
host login without a separate authentication step.

From the repository root with Python 3.12:

```sh
python3.12 -m venv .venv
. .venv/bin/activate
python -m pip install -e '.[dev]'
ruff format --check .
ruff check .
pytest -v --cov=m365_mcp --cov-report=term-missing
```

Tests enforce an 80% coverage floor. To start the scaffold locally:

```sh
python -m m365_mcp.server
```

In another terminal, run `curl --fail http://127.0.0.1:8080/healthz`.
Set `M365_MCP_PORT` in the process environment to change the listening port.
The server binds to all interfaces for container use; do not expose it
publicly.
