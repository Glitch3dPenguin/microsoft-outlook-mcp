# AGENTS.md — microsoft-outlook-mcp

## What this repository is

Cleanroom rebuild of a Microsoft 365 MCP server: Outlook email, calendar, and
OneDrive over Microsoft Graph, with dual authentication (personal Microsoft
account and business/school 365 work account).

Sanctioned inputs only:

1. The functional spec in the spec lane (tool names + input schemas — API
   metadata, not code).
2. Official Microsoft Graph docs (learn.microsoft.com).
3. Official MCP SDK (modelcontextprotocol org).

No code from ryaker/outlook-mcp or any fork of it, ever. This repository is
MIT licensed and must stand on its own.

## Gate (green required before every commit)

    .venv/bin/ruff check .
    .venv/bin/mypy src
    .venv/bin/pytest

## Repository protocol

- Commit identity, flags before the subcommand, in one command:

      git -c user.name=e3ndr-agent -c user.email=323943967+e3ndr-agent@users.noreply.github.com commit -m "<message>"

- Plain engineering English in code, comments, and commit messages.
- Push only at phase boundaries: `git push origin main`.
- Identity filter: every pushed diff must return 0 for a case-insensitive
  whole-word grep for the project's filtered first name (a 3-letter word,
  deliberately not spelled out in this file). Commit messages are checked the
  same way.

## Shell caveats (this machine runs dash)

- No single quotes inside shell commands (the harness wraps commands in
  single quotes).
- No `${PIPESTATUS}`. Use:
  `cmd > /tmp/x.log 2>&1; echo EXIT=$?; tail -5 /tmp/x.log`
- For the gate, read the full log, not just the tail.

## Layout

- `src/microsoft_outlook_mcp/main.py` — server construction + entry point (stdio default; streamable HTTP at /mcp or SSE at /sse via `--transport http|sse` / `MCP_TRANSPORT` env)
- `src/microsoft_outlook_mcp/config.py` — env-driven configuration
- `src/microsoft_outlook_mcp/context.py` — `AppContext` shared by all tools
- `src/microsoft_outlook_mcp/auth/` — MSAL auth (device code primary, loopback optional)
- `src/microsoft_outlook_mcp/graph/` — typed Graph client with token provider
- `src/microsoft_outlook_mcp/tools/` — `common.py`, `email.py`, `calendar.py`, `onedrive.py`
- `tests/` — unit tests with a fake Graph client; no live credentials

## Hard behavioral requirements (each has tests)

1. Nested mail folders resolve by slash path, e.g. `Inbox/Sub/Deep`
   (case-insensitive segment match, following `@odata.nextLink`).
2. An unknown folder name is an explicit error naming the folder. Never
   silently fall back to inbox.
3. Graph errors propagate as `ToolError` carrying Graph's message. Never
   swallowed into a fake success.
4. All token/credential diagnostics go to stderr. The MCP wire is stdout.

## Deployed by Eepy-Host

This repository is consumed as a git submodule of
Kulik-Labs-Development/Eepy-Host (path `integrations/outlook-mcp`, pinned by
commit on Eepy-Host main). Eepy-Host builds it into
`ghcr.io/kulik-labs-development/eepy-host-outlook` (its
`integrations/Dockerfile.outlook`, repo-root build context) and runs it as the
Outlook sidecar: stateless streamable HTTP on :8080 at /mcp, mode selected by
`OUTLOOK_MCP_MODE`, token cache on a named volume at
`/home/appuser/.cache/microsoft-outlook-mcp`. Pin bumps and Eepy-Host CI are
the deploy path. This repo ships its own `Dockerfile` for standalone
self-hosting.

## Microsoft Graph notes (live-verified against the deployed sidecar)

- `$search` values must be a DOUBLE-quoted OData phrase; single quotes 400
  ("Syntax error: character ''' is not valid at position 0"). `$search` and
  `$orderby` are mutually exclusive in one call (400, code SearchWithOrderBy)
  - never combine them.
- Attachment bytes: `$select=contentBase64` can return 200 with an EMPTY
  field. The working byte path is `$value`.
- `offline_access` must NOT be in the requested scope list - it is a reserved
  scope and Microsoft rejects a device-code request that includes it.
- Scope split, base vs elevated (Max 12-09): the card connection flow
  requests BASE_SCOPES only, so the server stays connectable by any general
  Work-or-School user. ELEVATED_SCOPES (Sites.Read.All, Sites.Manage.All) are
  added by the opt-in elevated connect (connect-sharepoint-start /
  connect-sharepoint-complete) and only reach a token where an org IT admin
  granted admin consent for the app; SharePoint tools must fail with a clear
  error when the token lacks them, never block the base connection. A
  dedicated Entra/Azure MCP server is the planned future home for admin-class
  tooling; this repo stays delegated-scoped.
- Scope string must match the app exactly (12-10 live AADSTS70011): the Eepy Host - MCP app registration exposes Sites.Manage.All (the .All variant), so the code requests Sites.Manage.All; a plain Sites.Manage in the requested scope string is rejected by AAD even with admin consent on the .All sibling.

