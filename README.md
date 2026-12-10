<p align="center">
  <img src="assets/mcp-logo.png" width="96" alt="MCP logo" />
</p>

<h1 align="center">Microsoft Outlook MCP Server</h1>

<p align="center">
  <img src="https://img.shields.io/badge/MCP-stdio%20%C2%B7%20streamable--http%20%C2%B7%20sse-8B5CF6" alt="MCP transports" />
  <img src="https://img.shields.io/badge/python-3.12%2B-3776AB?logo=python&logoColor=white" alt="Python 3.12+" />
  <img src="https://img.shields.io/badge/Microsoft%20Graph-mail%20%C2%B7%20calendar%20%C2%B7%20onedrive-0078D4" alt="Microsoft Graph" />
  <img src="https://img.shields.io/badge/tools-16%20read%20%C2%B7%2018%20write-FF5A00" alt="34 tools" />
</p>

<p align="center">
  A <a href="https://modelcontextprotocol.io/">Model Context Protocol (MCP)</a> server that connects AI agents to
  Microsoft 365 <strong>— Outlook email, calendar, and OneDrive —</strong> over the
  <a href="https://learn.microsoft.com/graph/overview">Microsoft Graph</a> API. Designed to be
  <strong>headless friendly</strong> — device-code auth that works inside a container, dual mode for personal and
  work/school accounts, and one image that serves both.
</p>

<p align="center">
  <strong>Community project</strong> — not affiliated with or endorsed by Microsoft.
</p>

---

## Features

- **Dual mode, one image** — personal Microsoft accounts and business/school (365) work accounts from the same codebase; `OUTLOOK_MCP_MODE` selects the mode.
- **Headless device-code auth** — the MSAL public-client flow prints a code to stderr that you approve on any device. No client secret, no redirect URI, no browser on the server.
- **Persistent token cache** — tokens are persisted as a `0600` file under a `0700` directory, so a completed login survives container restarts and sidecar reaps.
- **Context-safe listings** — `list-emails` / `list-events` / `onedrive-list` return compact metadata tables; `read-email` sanitizes HTML to visible text unless raw HTML is explicitly requested.
- **Nested folder resolution** — mail folders resolve by slash path (`Inbox/Sub/Deep`). An unknown folder name is an explicit error naming the folder, never a silent fallback to inbox.
- **Honest errors** — Microsoft Graph errors propagate as tool errors carrying Graph's message; nothing is swallowed into a fake success.
- **Three transports** — stdio (default), Streamable HTTP (stateless, at `/mcp`), and SSE (at `/sse`), selected with `MCP_TRANSPORT` or `--transport`.
- **34 tools** — 19 email, 7 calendar, 8 OneDrive.

---

## Tools

### Read Tools (16)

| Tool | Description |
|---|---|
| `about` | Server identity and the tool surface, at a glance. |
| `authenticate` | Sign in with the Microsoft device code flow (the code prints to stderr). Re-run with `force=true` to clear the cache and re-authenticate. |
| `check-auth-status` | Whether a cached silent token currently works, and which account is signed in. Run first when debugging a new setup. |
| `list-folders` | Mail folders in the account (nested folders follow by id). |
| `list-emails` | Recent emails in a folder as a compact table. |
| `search-emails` | Search emails by free-text criteria (Microsoft Graph `$search` under the hood). |
| `read-email` | The content of a specific email; HTML bodies sanitized to visible text unless `includeRawHtml` is true. |
| `list-rules` | Inbox rules in your Outlook account, with execution order. |
| `list-attachments` | The attachments of a specific email, with ids and content types. |
| `read-attachment` | The content of an attachment — text as text, binary base64-encoded. |
| `download-attachment` | Download an email attachment to a local file. |
| `list-events` | Upcoming events from your calendar. |
| `check-availability` | Free/busy availability for attendees over a time range. |
| `onedrive-list` | Files and folders in OneDrive at a specific path. |
| `onedrive-search` | Search for files in OneDrive by name or content. |
| `onedrive-download` | A download URL for a file. Provide `itemId` or `path`. |

### Write Tools (18)

| Tool | Description |
|---|---|
| `create-folder` | Create a new mail folder. |
| `send-email` | Compose and send a new email. Supports plain text and HTML. |
| `draft-email` | Create and save an email draft in Outlook. |
| `mark-as-read` | Mark an email as read or unread. |
| `delete-email` | Delete an email by moving it to Deleted Items (trash). `permanent=true` hard-deletes. |
| `move-emails` | Move emails from one folder to another. |
| `create-rule` | Create a new inbox rule. |
| `edit-rule-sequence` | Change the execution order of an existing inbox rule. |
| `create-event` | Create a new calendar event. |
| `update-event` | Update an existing calendar event. |
| `delete-event` | Delete a calendar event. |
| `cancel-event` | Cancel a calendar event. |
| `decline-event` | Decline a calendar event. |
| `onedrive-upload` | Upload a small file (under 4MB) to OneDrive. |
| `onedrive-upload-large` | Upload a large file (4MB or more) to OneDrive using chunked upload. |
| `onedrive-share` | Create a sharing link for a file or folder. Provide `itemId` or `path`. |
| `onedrive-create-folder` | Create a new folder in OneDrive. |
| `onedrive-delete` | Delete a file or folder from OneDrive. Provide `itemId` or `path`. |

---

## Deployment

### Option 1 — Container (Recommended)

Running as a container means every client always uses the latest version. The
maintained image is built by the
[Eepy-Host](https://github.com/Kulik-Labs-Development/Eepy-Host) repository on
every push to `main` and published to GitHub Container Registry; this repo
also ships its own `Dockerfile` for self-building:

```bash
docker build -t outlook-mcp .
```

#### docker-compose

```yaml
services:
  outlook-mcp:
    image: ghcr.io/kulik-labs-development/eepy-host-outlook:latest
    container_name: outlook-mcp
    restart: unless-stopped
    ports:
      - "8080:8080"
    volumes:
      - outlook-cache:/home/appuser/.cache/microsoft-outlook-mcp
    environment:
      # personal or business
      OUTLOOK_MCP_MODE: "personal"
      OUTLOOK_MCP_PERSONAL_CLIENT_ID: "your-client-id"
      # business mode: OUTLOOK_MCP_BUSINESS_CLIENT_ID instead
      MCP_TRANSPORT: "streamable-http"
      MCP_PORT: "8080"

volumes:
  outlook-cache:
```

```bash
docker compose up -d
```

The MCP endpoint is available at the **/mcp** path:

```
http://<host>:8080/mcp
```

With `MCP_TRANSPORT=sse` the endpoint is `http://<host>:8080/sse`.

> **Tip:** the cache volume is what makes a device-code login survive container
> restarts. Without it the next container start is a fresh (unauthenticated)
> session.

#### Connecting your AI client to the container

| Field | Value |
|---|---|
| **Transport** | Streamable HTTP |
| **URL** | `http://<your-server-ip>:8080/mcp` |

In `claude_desktop_config.json`:
```json
{
  "mcpServers": {
    "outlook": {
      "type": "http",
      "url": "http://<your-server-ip>:8080/mcp"
    }
  }
}
```

---

### Option 2 — Local (stdio)

Run the server as a local process on the same machine as your AI client.
No container required, but each machine needs its own install.

#### Install

```bash
git clone https://github.com/Glitch3dPenguin/microsoft-outlook-mcp.git
cd microsoft-outlook-mcp
pip install -e .
```

#### AI client configuration

In `claude_desktop_config.json` (or equivalent):
```json
{
  "mcpServers": {
    "outlook": {
      "command": "microsoft-outlook-mcp",
      "env": {
        "OUTLOOK_MCP_MODE": "personal",
        "OUTLOOK_MCP_PERSONAL_CLIENT_ID": "your-client-id"
      }
    }
  }
}
```

---

## Configuration

One environment variable shape covers both auth modes.

| Variable | Required | Default | Meaning |
| --- | --- | --- | --- |
| `OUTLOOK_MCP_MODE` | yes | — | `personal` or `business` |
| `OUTLOOK_MCP_PERSONAL_CLIENT_ID` | in personal mode | — | app registration client id |
| `OUTLOOK_MCP_BUSINESS_CLIENT_ID` | in business mode | — | app registration client id |
| `OUTLOOK_MCP_BUSINESS_TENANT` | no | `common` | tenant id (business mode only) |
| `OUTLOOK_MCP_CACHE_DIR` | no | `~/.microsoft-outlook-mcp` | token cache directory |
| `OUTLOOK_MCP_AUTH_FLOW` | no | `device` | `device` or `loopback` |
| `OUTLOOK_MCP_LOOPBACK_PORT` | no | `8400` | loopback redirect port |
| `MCP_TRANSPORT` | no | `stdio` | `stdio`, `http` (streamable), or `sse` |
| `MCP_HOST` | no | `0.0.0.0` | HTTP bind host |
| `MCP_PORT` | no | `8080` | HTTP port |

The command-line flags `--transport`, `--host`, and `--port` take precedence
over the `MCP_*` variables.

Base scopes, requested by every connection in both modes:
`Mail.ReadWrite`, `Calendars.ReadWrite`, `Files.ReadWrite`. The connection
stays general Work or School: any tenant that allows user consent for those
scopes can connect.

Elevated scopes (opt-in, SharePoint tools only): `Sites.Read.All`,
`Sites.Manage.All`. They are added by a separate elevated connect
(`connect-sharepoint-start` returns a one-time device code;
`connect-sharepoint-complete` activates the scopes on the cached token). The
app registration must have them granted by an org IT (Entra) admin with admin
consent before that connect can succeed. Where the tenant does not have that
consent, the elevated connect fails and the SharePoint-facing tools fail
with a clear "ask your IT admin" error while everything else works as usual;
a self-registered personal app does not get them without org-admin approval.

`offline_access` is deliberately not requested (a reserved scope the
device-code flow handles on its own).

## Authentication

Both modes use the MSAL device code flow by default, which is friendly to
headless sidecars:

1. Start the server and call the `authenticate` tool.
2. The device code message (URL + code) is printed to **stderr**.
3. On any device, open the URL, enter the code, sign in, and accept the
   consent prompt.
4. Tokens are persisted to a per-`(mode, client id)` cache file with `0600`
   permissions under `OUTLOOK_MCP_CACHE_DIR`.

`check-auth-status` reports whether a cached silent token currently works.
`authenticate` with `force: true` deletes the cache and re-runs the flow.

## Security

- Token and refresh tokens are stored on disk as JSON under
  `OUTLOOK_MCP_CACHE_DIR`. The cache directory is created with `0700` and each
  per-account cache file with `0600`. If an existing cache file or directory is
  ever found group/world-accessible, the server tightens it back to owner-only
  on startup, and refuses a cache file that is still too permissive.
- Restrict access to `OUTLOOK_MCP_CACHE_DIR` accordingly; the tokens are protected
  by file permissions only. Encrypted-at-rest caching is a follow-up.
- All token/credential diagnostics are written to stderr only. The MCP wire
  is stdout (stdio mode) or the HTTP surface and is never polluted with secrets.
- `read-email` strips HTML to visible text by default; raw HTML is only
  returned when explicitly requested.

---

## Other Outlook MCP options

This is a **community project**. Microsoft's official servers are catalogued
in [microsoft/mcp](https://github.com/microsoft/mcp); every other Outlook MCP
integration is third-party, and this is not the only one:

| Option | Type | What it is |
|---|---|---|
| **This server** | Self-hosted | Clean-room Microsoft 365 MCP server — mail, calendar, and OneDrive in dual mode (personal + work/school), device-code auth, three transports, persistent token cache. |
| [ryaker/outlook-mcp](https://github.com/ryaker/outlook-mcp) | Self-hosted | The original Python Outlook MCP server against Microsoft Graph (460+ stars) — mail-focused. |
| [softeria/ms-365-mcp-server](https://github.com/softeria/ms-365-mcp-server) | Self-hosted | TypeScript server for the wider Microsoft 365 and Office surface via Graph, with multi-cloud support and tool presets. |
| [microsoft/mcp](https://github.com/microsoft/mcp) | Official | Microsoft's catalog of official MCP server implementations — the vendor-managed route when an org wants it. |

If you just need a quick mail hook, one of the above may save you the ops
work. This server is for teams that want personal and work/school accounts
behind one headless sidecar, with tokens that survive restarts.

---

## Branding & trademarks

Microsoft, Outlook, OneDrive, Microsoft 365, and Microsoft Graph are
trademarks of the Microsoft group of companies. This project is
**not affiliated with, endorsed by, or sponsored by** Microsoft. It is a
community server that talks to Microsoft's public Graph API using your own
credentials.

---

## Development

Gate for every commit (all must pass):

```bash
ruff check .
mypy src
pytest
```

Tests are unit tests against a mocked Graph client; no live credentials are
used anywhere in the test suite.
