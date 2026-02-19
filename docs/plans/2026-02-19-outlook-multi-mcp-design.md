# outlook-multi-mcp Design

**Date:** 2026-02-19
**Status:** Approved

## Overview

Multi-account Outlook/Microsoft 365 MCP server that mirrors the gmail-multi-mcp architecture. Enables Claude to search, read, send, and manage email across multiple Microsoft accounts with cross-account fan-out search. Falls back to the Claude.ai managed `ms365` MCP if this server is unavailable.

## Architecture

### Approach

Direct port of gmail-multi-mcp using `msal` (Microsoft Authentication Library) for OAuth2 and `httpx` for Microsoft Graph REST API calls. No heavy SDK — raw JSON in/out via Graph API v1.0.

### Layer Diagram

```
Claude / MCP Client
        |
        v
server.py (FastMCP tool handlers)        <- MCP Protocol layer
        |
        v
accounts.py (AccountManager)             <- Account resolution, credential management
        |
        v
outlook_client.py (stateless functions)   <- Graph API abstraction layer
        |
        v
Microsoft Graph REST API v1.0
```

## Project Structure

```
~/repos/outlook-multi-mcp/
├── pyproject.toml
├── src/outlook_multi_mcp/
│   ├── __init__.py
│   ├── server.py
│   ├── accounts.py
│   ├── outlook_client.py
│   └── auth.py
├── tests/
│   ├── conftest.py
│   ├── test_accounts.py
│   ├── test_outlook_client.py
│   ├── test_server.py
│   └── test_auth.py
└── docs/plans/

~/.outlook-mcp/
├── azure-app.json          # {client_id, tenant_id}
├── config.json             # {accounts: {name: email}, default: name}
└── accounts/
    └── <name>.json         # MSAL serialized token cache
```

## Authentication

### Azure AD App Registration (one-time)

- Azure Portal > App Registrations > New
- Platform: Mobile/Desktop
- Redirect URI: not required (device code flow)
- API permissions: `Mail.ReadWrite`, `Mail.Send`, `MailboxSettings.ReadWrite`
- Store `client_id` and `tenant_id` in `~/.outlook-mcp/azure-app.json`

### Auth CLI (`outlook-auth --name <label>`)

1. Load Azure app config from `~/.outlook-mcp/azure-app.json`
2. Create `msal.PublicClientApplication(client_id, authority)`
3. Initiate device code flow — user visits URL, enters code
4. Serialize MSAL token cache to `~/.outlook-mcp/accounts/<name>.json`
5. Call `GET /me` to discover email address
6. Update `~/.outlook-mcp/config.json` with `name: email` mapping

### Token Refresh

MSAL handles refresh internally. On each `get_client()` call:
1. Deserialize token cache from disk
2. Call `acquire_token_silent(scopes, account)` — MSAL refreshes if needed
3. If silent fails, raise error (re-auth required)
4. Serialize updated cache back to disk

## Account Manager

Same interface as gmail-multi-mcp `AccountManager`:

- `resolve(account: str | None) -> str` — explicit or active default
- `switch(name: str)` — change active account
- `get_client(account: str | None) -> httpx.Client` — authenticated client (lazy, cached)
- `add_account(name, email, token_cache)` — runtime account addition
- `list_accounts_info() -> list[dict]` — all accounts with active flag
- `account_names -> list[str]` — all account labels
- `get_email(name: str) -> str` — email for account label

## Outlook Client (Stateless)

Every function: `fn(client: httpx.Client, ...) -> dict`

Base URL: `https://graph.microsoft.com/v1.0`

### Email Operations

| Function | Method | Endpoint |
|----------|--------|----------|
| `search_emails` | GET | `/me/messages?$search="..."&$top=N&$select=...` |
| `read_email` | GET | `/me/messages/{id}` |
| `send_email` | POST | `/me/sendMail` |
| `draft_email` | POST | `/me/messages` |
| `delete_email` | POST | `/me/messages/{id}/move` (to deleteditems) |
| `batch_delete_emails` | loop | Same as delete, batched |
| `modify_email` | PATCH | `/me/messages/{id}` |
| `batch_modify_emails` | loop | Same as modify, batched |
| `download_attachment` | GET | `/me/messages/{id}/attachments/{aid}` |

### Folder Operations (Outlook's "labels")

| Function | Method | Endpoint |
|----------|--------|----------|
| `list_folders` | GET | `/me/mailFolders?$top=100` |
| `create_folder` | POST | `/me/mailFolders` |
| `update_folder` | PATCH | `/me/mailFolders/{id}` |
| `delete_folder` | DELETE | `/me/mailFolders/{id}` |

### Rule Operations (Outlook's "filters")

| Function | Method | Endpoint |
|----------|--------|----------|
| `list_rules` | GET | `/me/mailFolders/inbox/messageRules` |
| `get_rule` | GET | `/me/mailFolders/inbox/messageRules/{id}` |
| `create_rule` | POST | `/me/mailFolders/inbox/messageRules` |
| `delete_rule` | DELETE | `/me/mailFolders/inbox/messageRules/{id}` |

## MCP Server Tools (20 tools)

| # | Tool Name | Category |
|---|-----------|----------|
| 1 | `outlook_list_accounts` | Account management |
| 2 | `outlook_switch_account` | Account management |
| 3 | `outlook_current_account` | Account management |
| 4 | `outlook_search_emails` | Email (cross-account fan-out) |
| 5 | `outlook_read_email` | Email |
| 6 | `outlook_send_email` | Email |
| 7 | `outlook_draft_email` | Email |
| 8 | `outlook_delete_email` | Email |
| 9 | `outlook_batch_delete_emails` | Email |
| 10 | `outlook_modify_email` | Email |
| 11 | `outlook_batch_modify_emails` | Email |
| 12 | `outlook_list_folders` | Folders |
| 13 | `outlook_create_folder` | Folders |
| 14 | `outlook_update_folder` | Folders |
| 15 | `outlook_delete_folder` | Folders |
| 16 | `outlook_list_rules` | Rules |
| 17 | `outlook_get_rule` | Rules |
| 18 | `outlook_create_rule` | Rules |
| 19 | `outlook_delete_rule` | Rules |
| 20 | `outlook_download_attachment` | Attachments |

## Cross-Account Search

When `outlook_search_emails` is called without `account`:
1. Iterate all `account_names`
2. For each: `search_emails(client, query, max_results)`
3. Inject `_account` and `_email` on each result
4. Catch per-account errors, append as error entries
5. Return aggregated results with `accounts_searched` and `total_results`

## Fallback Strategy

- Primary: `outlook-multi-mcp` (this server)
- Fallback: `ms365` MCP (Claude.ai managed, single-account)

## Dependencies

```toml
dependencies = [
    "mcp[cli]>=1.0.0",
    "msal>=1.25.0",
    "httpx>=0.27.0",
    "pydantic>=2.0.0",
]
```

## Key Differences from gmail-multi-mcp

| Aspect | Gmail | Outlook |
|--------|-------|---------|
| Auth library | `google-auth-oauthlib` | `msal` |
| API client | `google-api-python-client` (service object) | `httpx.Client` (raw REST) |
| Auth flow | Browser localhost redirect | Device code flow |
| Token refresh | Manual (`creds.refresh()`) | Automatic (`acquire_token_silent()`) |
| Send email | MIME-encoded base64 message | JSON body (no encoding) |
| Search | Two-step (list IDs, then get each) | Single request returns metadata |
| Labels/Folders | Labels (flat, can stack) | Folders (hierarchical) |
| Filters/Rules | Gmail filters | Inbox message rules |
