# msoutlook-mcp

[![npm version](https://img.shields.io/npm/v/msoutlook-mcp.svg)](https://www.npmjs.com/package/msoutlook-mcp)
[![npm downloads](https://img.shields.io/npm/dm/msoutlook-mcp.svg)](https://www.npmjs.com/package/msoutlook-mcp)
[![node](https://img.shields.io/node/v/msoutlook-mcp.svg)](https://www.npmjs.com/package/msoutlook-mcp)
[![license](https://img.shields.io/npm/l/msoutlook-mcp.svg)](./LICENSE)

MCP server for Microsoft Outlook Web. No app registration required.

Give any MCP client (Claude, Cursor, Devin, ...) read and write access to your Outlook mail, calendar, contacts, and the org directory. It works by reusing your existing Outlook Web session, the same way [@shayanline/msteams-mcp](https://github.com/shayanline/msteams-mcp) reuses the Teams web session: you sign in once in a browser, then tokens are cached and refreshed automatically.

## Why

Most Outlook MCP servers make you register an Azure AD application, grant admin consent, and manage client secrets. This one needs none of that. It reuses Outlook Web's own first party client ID, so your access is exactly what your account already has, and nothing leaves your own machine.

## Highlights

- **Zero setup auth.** No Azure app registration, no admin consent, no client secrets. Sign in once in a browser; tokens are cached encrypted and refreshed silently after that.
- **Over 50 tools** across mail, calendar, contacts, people, the org directory, and your own account settings.
- **Safe by default.** Email bodies are sent as HTML so line breaks always render, and the draft tools let you compose and review before anything is sent.
- **Scheduling and availability.** Read free/busy, find meeting times across attendees, and check who is out of office.
- **Cross platform.** macOS, Linux, and Windows, with automatic browser detection.

## How it works

Microsoft Outlook Web (OWA) uses MSAL to store OAuth tokens in `localStorage`. This server:

1. Connects to the running default Chrome or Edge profile when remote debugging is available, otherwise opens a separate persistent MCP browser profile via Playwright
2. Extracts the MSAL token cache from `localStorage`, using OWA's own first party client ID (`9199bf20-a13f-4107-85dc-02114787ef48`)
3. Caches the access token, refresh token, and session state in `~/.msoutlook-mcp-server/` (AES-256-GCM encrypted)
4. Refreshes tokens automatically using the refresh token (HTTP, no browser) or a headless browser as fallback

No Azure app registration. No admin consent. No client secrets. Your access is limited to what your account can already do.

## Quick start

The top-level key depends on your client. Most clients (Claude Desktop, Cursor, Windsurf) use `mcpServers`, while VS Code's `.vscode/mcp.json` uses `servers`. Copy the matching block below.

**Claude Desktop, Cursor, Windsurf** (`mcpServers`):

```json
{
  "mcpServers": {
    "outlook": {
      "command": "npx",
      "args": ["-y", "msoutlook-mcp@latest"]
    }
  }
}
```

**VS Code** (`.vscode/mcp.json`, uses `servers`):

```json
{
  "servers": {
    "outlook": {
      "command": "npx",
      "args": ["-y", "msoutlook-mcp@latest"]
    }
  }
}
```

Then run `outlook_login` from your MCP client. When your default Chrome or Edge browser is running with remote debugging enabled, login opens a dedicated Outlook tab in that browser and uses its existing signed in profile. Approve browser access if prompted. The login tab closes automatically, while your browser and existing tabs stay open.

If the running browser cannot be reached, login uses the separate MCP browser profile, which imports Microsoft SSO cookies when possible or lets you sign in manually. Leave that window open until it closes automatically. Cached tokens and the saved session allow subsequent logins to complete silently.

### Reusing your browser profile

Enable remote debugging through `chrome://inspect/#remote-debugging` or `edge://inspect/#remote-debugging` when your browser offers that setting. Login first tries the selected browser's discovery file, then checks the local debugging port `9222`. It also supports browsers that accept a direct WebSocket connection without exposing HTTP discovery.

For another port or a custom browser data directory, set `MSOUTLOOK_CDP_ENDPOINT` to the browser's HTTP or WebSocket debugging endpoint, such as `http://127.0.0.1:9333` or `ws://127.0.0.1:9222/devtools/browser`. Automatic discovery checks that a browser found on port `9222` matches the selected Chrome or Edge browser. An explicit endpoint selects that browser directly.

Remote debugging grants access to your browser session, so keep it local and only approve clients you trust. This server does not enable remote debugging or restart your browser. If the feature is unavailable or access is denied, the separate MCP browser remains available. Safari and Firefox profiles cannot be reused through CDP.

Set `force_new: true` on `outlook_login` to bypass the running browser and clear only the saved MCP session before login. Cookies in your normal browser remain untouched. A session captured through CDP can also restore the separate MCP profile for later silent login when the debugging port is unavailable.

## Sending mail: behaviour to know

- **HTML by default.** `outlook_send_email`, `outlook_create_draft`, and the reply/forward tools render their body as HTML, so use `<br>`, `<br><br>`, and `<ul><li>` for structure. Plain text is still accepted: its newlines are converted to `<br>` automatically, so a message never arrives as one collapsed block.
- **Outlook signatures by default.** New messages use the signature selected in Outlook for new mail. Replies and forwards use the selected reply signature. Stored signature HTML is preserved, including whitespace, embedded images and links. Named HTML signatures include Outlook's signature marker so selecting the signature in Outlook on the web replaces the existing copy. Bodies that already contain a named Outlook signature keep it without adding another copy. Pass `include_signature: false` to any composition tool to omit it. If no signature is selected or Outlook's internal settings endpoint is unavailable, composition continues without a signature.
- **Review before sending.** Prefer the draft tools (`outlook_create_draft`, `outlook_create_reply_draft`, `outlook_create_forward_draft`) so you can review or edit with `outlook_update_draft` and then send with `outlook_send_draft`. The immediate tools (`outlook_send_email`, `outlook_reply`, `outlook_forward`) send straight away.
- **Presence caveat.** `outlook_get_availability` reports free/busy and out of office, which is what Outlook can read. The live Teams presence dot (Available / Away / DoNotDisturb) needs a Teams token and is not available here.

## Tools

### Auth

| Tool | Description |
|------|-------------|
| `outlook_login` | Open browser to sign in to Outlook Web |
| `outlook_status` | Check authentication status and token validity |
| `outlook_logout` | Clear saved session and tokens |

### Email

| Tool | Description |
|------|-------------|
| `outlook_list_emails` | List emails from any folder (Inbox by default) |
| `outlook_get_email` | Read full email content by ID |
| `outlook_get_unread` | Get unread emails from Inbox |
| `outlook_search_emails` | Search emails by keyword, with optional received date range and pagination. Omit the keyword to list everything in a date range |
| `outlook_send_email` | Send an email with the selected new mail signature by default (HTML body by default, supports file `attachments`) |
| `outlook_create_draft` | Create a new draft with the selected new mail signature by default (review first flow, supports file `attachments`) |
| `outlook_send_draft` | Send a previously created draft |
| `outlook_update_draft` | Edit a draft's subject, recipients, body, or importance |
| `outlook_reply` | Reply immediately with the selected reply signature by default (or reply all) |
| `outlook_create_reply_draft` | Create a reply with the selected reply signature by default as a draft to review before sending |
| `outlook_forward` | Forward immediately with the selected reply signature by default |
| `outlook_create_forward_draft` | Create a forward with the selected reply signature by default as a draft to review before sending |
| `outlook_add_attachment` | Attach a local file to an existing draft |
| `outlook_list_attachments` | List attachments on an email |
| `outlook_save_attachment` | Download an attachment to a local file |
| `outlook_get_conversation` | Get every message in a thread by conversation ID |
| `outlook_set_categories` | Set colour categories (labels) on an email |
| `outlook_mark_read` | Mark email as read or unread |
| `outlook_flag` | Flag or unflag an email |
| `outlook_move_email` | Move email to a different folder |
| `outlook_delete_email` | Delete an email |
| `outlook_batch` | Run one bulk action (mark read, mark unread, flag, unflag, move, delete) over many emails at once |
| `outlook_list_folders` | List all mail folders with unread counts |
| `outlook_create_folder` | Create a mail folder (optionally nested) |
| `outlook_rename_folder` | Rename a mail folder |
| `outlook_delete_folder` | Delete a mail folder |

### Calendar

| Tool | Description |
|------|-------------|
| `outlook_list_events` | List calendar events in a date range (expands recurring series into instances) |
| `outlook_get_event` | Get full event details including attendees |
| `outlook_create_event` | Create a meeting or appointment, optionally recurring with a reminder |
| `outlook_update_event` | Update an existing event, including recurrence and reminder |
| `outlook_delete_event` | Delete an event |
| `outlook_respond_to_event` | Accept, decline, or tentatively accept an invite, with an optional proposed time |
| `outlook_search_events` | Search events by keyword |
| `outlook_list_calendars` | List all calendars |
| `outlook_get_schedule` | Free/busy schedule (busy blocks + working hours) for people over a window |
| `outlook_find_meeting_times` | Suggest meeting slots that work across attendees |
| `outlook_cancel_event` | Cancel an event you organize and notify attendees |
| `outlook_forward_event` | Forward a meeting invite to more people |

#### Calendar: behaviour to know

- **Recurrence.** `outlook_create_event` and `outlook_update_event` take an optional `recurrence` object that maps to Microsoft Graph's `patternedRecurrence` (a `pattern` plus a `range`). Supported patterns: `daily`, `weekly` (with `days_of_week`), `absoluteMonthly` (`day_of_month`), `relativeMonthly` (e.g. last Friday via `index` + `days_of_week`), `absoluteYearly` (`month` + `day_of_month`), and `relativeYearly`. Set `interval` for "every N" (e.g. every 3 weeks). The `range` ends with `endDate` (`end_date`), `numbered` (`count`), or `noEnd`, and carries the recurrence `time_zone`. `range.start_date` defaults to the event's start date.
- **Reminders.** Use `reminder_minutes_before_start` and `is_reminder_on`. Graph and Outlook support only **one** reminder per event, so you cannot set, for example, both a one-month and a one-week reminder on a single event. Mirror the same event into separate calendars if you need several lead times.
- **Proposing a new time.** Add `proposed_new_time` with `start` and `end`, each containing `date_time` and `time_zone`. The response must be `decline` or `tentativelyAccept`, and the event must allow proposals. The Graph token needs `Calendars.ReadWrite`. The organizer updates the event after accepting the proposal.
- **Date window.** `outlook_list_events` uses Graph's `calendarView`, so a `start_date`/`end_date` window genuinely scopes the results and recurring series are expanded into individual instances. When only `start_date` is given, the window runs a week forward from it.
- **Mirroring personal events.** `show_as` (`free`/`tentative`/`busy`/`oof`/`workingElsewhere`), `categories`, and `is_private` help when copying personal events into a work calendar.

### Contacts & People

| Tool | Description |
|------|-------------|
| `outlook_list_contacts` | List/search contacts |
| `outlook_get_contact` | Get contact details by ID |
| `outlook_create_contact` | Create a new contact |
| `outlook_delete_contact` | Delete a contact |
| `outlook_search_people` | Search the organisation directory |
| `outlook_get_availability` | Check whether people are free/busy now, their out-of-office status, and working hours (free/busy and mail tips; not the live Teams presence dot) |
| `outlook_get_user_profile` | Get a colleague's directory profile (title, department, office, phone) |
| `outlook_get_manager` | Get a person's manager from the org directory |
| `outlook_get_direct_reports` | List a person's direct reports |
| `outlook_get_user_photo` | Download a person's profile photo to a file |

### Account / Out of office

| Tool | Description |
|------|-------------|
| `outlook_get_automatic_replies` | Read your out-of-office / automatic reply settings |
| `outlook_set_automatic_replies` | Turn your out-of-office on (always or scheduled) or off |

## Session storage

Authentication data lives in `~/.msoutlook-mcp-server/` on macOS and Linux, or `%APPDATA%\msoutlook-mcp-server\` on Windows.

- `auth-state.json` stores the tokens and Playwright browser session together in an atomic AES GCM encrypted snapshot.
- `browser-profile/` contains the separate Chromium profile for silent recovery. Chromium manages its storage separately, so treat the whole configuration directory as sensitive.
- Windows also stores `storage-key.dpapi`, which contains only the encryption key protected by DPAPI for the current OS user.

The snapshot uses a random encryption key, preferably protected by macOS Keychain, the Linux Secret Service through `secret-tool`, or Windows DPAPI. Debian and Ubuntu provide `secret-tool` through `libsecret-tools`. If the native credential store is unavailable while creating credentials, the server saves a random key in `storage-key.local` with private file permissions instead. This allows headless installations to keep working without a desktop keyring.

A copy of the entire configuration directory includes a local fallback key, so file permissions and disk security protect that mode. Native secure storage or `MSOUTLOOK_ENCRYPTION_KEY` supplied by a secret manager provides stronger separation. Once a local key exists, the server keeps using it even if a native store becomes available later. It never creates a replacement key just to read an existing encrypted session.

Existing `token-cache.json` and `session-state.json` files migrate automatically, including plaintext and version 1 encryption. The old files are removed only after the new snapshot is saved successfully. If the new snapshot or its key cannot be saved, the existing files remain recoverable.

When upgrading from 0.6.x, restart every MCP client that uses this server so all instances understand the new snapshot format. Cached logins migrate on first use without changing your Outlook account or mailbox. Older versions cannot read the new snapshots, so rolling back requires signing in again. Your normal browser profile remains unchanged.

Logout invalidates pending refresh and login results. A small tombstone remains in `auth-state.json` without credentials. If the MCP browser profile is still open, its reset is deferred until it can be used safely again. Your normal browser profile is unaffected.

The server selects the active Outlook MSAL account and keeps its access tokens, refresh token, and tenant together. If several accounts are cached without an active account selection, it refuses to choose arbitrarily. Select the intended account in Outlook before retrying login.

## Token refresh

Tokens are refreshed automatically:

1. HTTP renewal uses OWA's client ID and starts within five minutes of access token expiry. Concurrent callers share the renewal, while resource updates preserve the other cached tokens.
2. Outlook recovery can use the saved browser session when HTTP renewal requires authentication. Normal Microsoft sign in redirects are allowed, and interactive sign in allows five minutes for MFA.

Transient network or service failures retain a token until its actual expiry without opening competing browser windows. Delayed responses cannot recreate credentials after logout or replace a newer account session.

[Microsoft documents a 24 hour lifetime for SPA refresh tokens](https://learn.microsoft.com/en-us/entra/identity-platform/refresh-tokens). Renewing a refresh token does not restart that lifetime, so browser SSO recovery is a routine part of authentication.

## Requirements

- Node.js 20+
- A Chromium based browser: Edge or Chrome (detected automatically from system default)
- A Microsoft 365 work/school account or personal Microsoft account

## Platform support

| Feature | macOS | Linux | Windows |
|---------|-------|-------|---------|
| Browser detection | System default (Edge/Chrome) | System default (Edge/Chrome), then Chrome | System default (Edge/Chrome), then Edge |
| Running browser profile via CDP | Chrome + Edge when enabled | Chrome + Edge when enabled | Chrome + Edge when enabled |
| Preferred credential key protection | Keychain | Secret Service through `secret-tool` | DPAPI for the current OS user |
| SSO cookie import | ✅ Chrome + Edge via Keychain | ✅ Chrome + Edge via libsecret / `"peanuts"` fallback | ✅ Edge via DPAPI (PowerShell) |
| Windows Chrome 127+ cookies | n/a | n/a | ⚠️ App-Bound Encryption (not supported). Use Edge instead. |
| Headed browser fallback | ✅ | ✅ | ✅ |

Cookie import is a best effort optimisation. If it cannot run (e.g. no matching browser installed, Keychain denied), the MCP falls back to opening a headed browser where you sign in once manually, and the session then persists.

## Security notes

- Uses the same auth as the Outlook web client, so your access is limited to what your account can do
- Tokens and saved browser session snapshots use AES GCM encryption with a random key. Native secure storage is preferred, while a local key fallback depends on private file permissions and disk security.
- Uses undocumented internal APIs, which Microsoft may change without notice
- Always confirm email content with the user before sending

## Environment variables

| Variable | Description |
|----------|-------------|
| `MSOUTLOOK_DEBUG=true` | Enable debug logging to stderr |
| `MSOUTLOOK_BROWSER=chrome` | Force a specific browser: `chrome` or `msedge`. If unset, detects the supported system default browser, then falls back to Chrome on macOS/Linux or Edge on Windows. |
| `MSOUTLOOK_CDP_ENDPOINT` | Use a specific browser debugging HTTP or WebSocket endpoint instead of automatic discovery. Only configure an endpoint you trust. |
| `MSOUTLOOK_ENCRYPTION_KEY` | Optionally supply 32 random bytes encoded as standard Base64 through a secret manager instead of the native credential store. Keep the value stable across restarts and consistent across MCP clients. Changing it makes existing snapshots unreadable until the original key is restored. Never put it in logs or source control. |
| `MSOUTLOOK_CHROME_PROFILE` | Pin a specific Chrome profile dir for cookie import (e.g. `Profile 1`). Defaults to `Default`. |
| `MSOUTLOOK_EDGE_PROFILE` | Pin a specific Edge profile dir for cookie import (e.g. `Profile 1`). Defaults to `Default`. |
| `MSOUTLOOK_SKIP_COOKIE_IMPORT=true` | Skip importing SSO cookies from your real browser (avoids the one time Keychain/keyring prompt). You'll sign in once manually in the browser; the persistent profile then remembers the session. |

## Troubleshooting

**A macOS Keychain prompt appears on first login.** Keychain protects the server's credential storage key and may also authorize browser cookie import. Reusing a running browser through CDP avoids cookie import. `MSOUTLOOK_SKIP_COOKIE_IMPORT=true` disables browser cookie import while keeping secure credential storage enabled.

**Secure credential storage is unavailable.** Unlock Keychain or your Linux secret service, and ensure `secret-tool` is installed on Linux. New credentials can use the private local key fallback. Reading an existing encrypted session still requires its original key, and the server preserves the file if that key cannot be read. A headless installation can use a stable `MSOUTLOOK_ENCRYPTION_KEY` supplied by a secret manager.

**Login says it failed but the browser showed my inbox.** Run `outlook_login` again and let the window close on its own. If it persists, run with `MSOUTLOOK_DEBUG=true` and check the stderr logs.

**It opens the wrong browser.** Set `MSOUTLOOK_BROWSER=chrome` or `MSOUTLOOK_BROWSER=msedge` to force one. Only Chromium based browsers (Chrome, Edge) are supported; Safari and Firefox fall back to Chrome/Edge.

**Tokens stopped working after a long break.** SPA refresh tokens generally expire after 24 hours, and account policies can require authentication sooner. Run `outlook_login` to recover the session.

## License

MIT. See [LICENSE](./LICENSE).
