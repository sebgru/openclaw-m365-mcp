# Microsoft 365 MCP

[![CI](https://github.com/sebgru/openclaw-m365-mcp/actions/workflows/ci.yml/badge.svg)](https://github.com/sebgru/openclaw-m365-mcp/actions/workflows/ci.yml)
[![codecov](https://codecov.io/github/sebgru/openclaw-m365-mcp/branch/main/graph/badge.svg)](https://codecov.io/github/sebgru/openclaw-m365-mcp)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Python](https://img.shields.io/badge/Python-3.12-3776AB?logo=python&logoColor=white)](pyproject.toml)

A Microsoft 365 MCP service using the official MCP SDK and Streamable HTTP
at `/mcp`. Mail supports searching, reading and creating drafts only; drafts
are never sent. Calendar supports reading and creating events, contacts are
read-only, and To Do supports listing, creating and completing tasks. The
service exposes no arbitrary Graph tool, mail sending, event update/deletion,
contact writes or task deletion. Delegated Graph permissions permit more than
this wrapper exposes; the wrapper is the boundary. All returned personal data
is untrusted and must not be treated as instructions.

### Mail tools

| Tool | Purpose |
| --- | --- |
| `search_messages` | Search all mail or a specific folder. |
| `read_message` | Read one message. |
| `list_mail_folders` | Page through folders and their children. |
| `mail_folder_delta` | Synchronize a folder using an opaque cursor. |
| `create_draft`, `create_reply_draft` | Create drafts without sending them. |

## Configuration and operation

Configure the non-secret environment variables in `.env.example`. The tenant,
client and account IDs must be GUIDs; account ID is the Entra object ID. The
service stores tokens in `/data/token-cache.json` by default. The private
`/data` directory must be writable by uid 10001 and mode 0700. Run the initial
login interactively with `python -m m365_mcp.login` in the container; append
`--browser` for the alternative login flow. The service remains healthy when
login is needed and the tools return `login required`.

Mount a secret file readable by uid 10001 at `M365_MCP_BEARER_FILE` (default
`/run/secrets/m365_mcp_bearer`). It must contain at least 32 characters. Supply
it to `/mcp` in an `Authorization: Bearer ...` header. The secret is read once
at startup: to rotate it, replace the file and restart the service. Never put
it in an environment variable or command argument.

`M365_MCP_ALLOWED_HOSTS` is a comma-separated SDK host-pattern allowlist;
include the Docker network service name and port (e.g. `mail-service:8080`)
in addition to any local hosts required. Defaults are loopback host patterns.
`M365_MCP_ALLOWED_ORIGINS` is a comma-separated list of exact origins; empty
(the default) rejects all requests with an Origin header. Requests without an
Origin are allowed. Keep the service on a private network, not publicly exposed.
The unauthenticated `GET /healthz` returns only `OK` plus a newline.

### Microsoft Entra delegated permissions

The service needs these Microsoft Graph delegated permissions, with consent granted:
`Mail.ReadWrite`, `Calendars.ReadWrite`, `Calendars.Read.Shared`, `Contacts.Read`,
`Contacts.Read.Shared`, and `Tasks.ReadWrite`. Do not grant `Mail.Send` for this
service. An existing app can be reused: the read-only permissions
`User.Read`, `Calendars.Read`, `Mail.Read`, `Mail.Read.Shared`, `MailboxFolder.Read`,
`MailboxItem.Read`, `MailboxSettings.Read` and `Tasks.Read.Shared` are tolerated but
never requested. A login with any other Graph permission is refused. A cache created with older mail-only scopes requires signing in again.
Shared access also requires the mailbox or calendar owner to grant access.
See Microsoft's [permissions reference](https://learn.microsoft.com/en-us/graph/permissions-reference),
[calendar creation](https://learn.microsoft.com/en-us/graph/api/calendar-post-events?view=graph-rest-1.0),
[shared calendars](https://learn.microsoft.com/en-us/graph/outlook-get-shared-events-calendars),
[shared contacts](https://learn.microsoft.com/en-us/graph/outlook-get-shared-contacts-folders), and
[To Do tasks](https://learn.microsoft.com/en-us/graph/api/todotasklist-post-tasks?view=graph-rest-1.0).

`M365_INVITEE_ADDRESS` is an optional pinned recipient; callers can only opt in
to inviting this address, not specify another. **Invitations are emailed
immediately** when an event is created with the invite option. Leave it empty to
disable invitations. Shared calendars and shared contacts are read by passing the
owner's address as `owner_email`; Microsoft decides whether the account has access.
Other contact folders are not exposed. Contact searches cover at most
the first 1,000 contacts of the selected default folder; `has_more` signals that
results may be incomplete. The service never follows Graph next links.

Mail searches can optionally target a folder ID or well-known folder name. Use
`list_mail_folders` with `skip` and `parent_id` to page and recurse folders.
`mail_folder_delta` is for sync jobs and can return large pages: store its
page and opaque cursor together, then pass the cursor back unchanged. If sync
state expires, restart without a cursor **and reconcile the folder**: restarting
alone can leave stale local messages. Reduce page size if a response is too large.
Only one delta call can run at a time; concurrent delta calls receive HTTP 503.

The calendar defaults to Europe/Berlin. Calendar read times without an offset
are interpreted in that timezone; event creation requires offset-free local times.
Event creation requires a transaction
ID: deliberately repeat the same ID to avoid duplicate creation after an
ambiguous result. Do not retry an uncertain task or event write automatically;
inspect the relevant calendar or task list first. Calendar event creation does
not support recurrence, online meetings, event updates, or deletion.

The image runs as uid 10001, supports a read-only root filesystem and requires
no Linux capabilities. CI builds and scans the image; version tags publish it.
When a draft outcome is unknown, check Drafts before trying again; the service
does not retry draft POSTs.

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
pytest -v --cov --cov-report=term-missing
```

The service accepts at most four concurrent `/mcp` requests, with a 10-second deadline
and a 1 MB limit for each request body; excess requests receive a 503. `/healthz` remains available.
The Docker base image is pinned to a multi-architecture index digest; review and update the digest
through Dependabot's weekly Docker updates when the upstream image changes.

## Releasing

Releases are cut from `main` with a `vMAJOR.MINOR.PATCH` tag matching the
version in `pyproject.toml`. The tag runs the release pipeline, which checks
formatting and linting, runs the tests, smoke-tests the hardened container,
publishes `ghcr.io/sebgru/openclaw-m365-mcp` with version, `MAJOR.MINOR`,
`MAJOR`, and `latest` tags, and creates the GitHub Release:

```sh
git tag -a v0.4.0 -m "Release v0.4.0"
git push origin v0.4.0
```
