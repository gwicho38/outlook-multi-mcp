# outlook-multi-mcp

Multi-account Outlook MCP server with cross-account search.

## Quick Reference

- **Config dir:** `~/.outlook-mcp/`
- **Azure app:** `~/.outlook-mcp/azure-app.json`
- **Token caches:** `~/.outlook-mcp/accounts/<name>.json`
- **Config registry:** `~/.outlook-mcp/config.json`

## Commands

```bash
# Run tests
.venv/bin/python -m pytest tests/ -v

# Add an account
outlook-auth --name <label>

# Start MCP server
outlook-multi-mcp
```

## Architecture

```
server.py -> accounts.py -> outlook_client.py -> Microsoft Graph API v1.0
```

- `server.py`: 20 FastMCP tool handlers
- `accounts.py`: MSAL-based account manager
- `outlook_client.py`: Stateless httpx wrapper for Graph API
- `auth.py`: Device code flow CLI
