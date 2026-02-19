"""FastMCP server with multi-account Outlook tools."""

import json
import logging
import sys
from contextlib import asynccontextmanager
from pathlib import Path
from typing import Annotated, Optional

from mcp.server.fastmcp import FastMCP
from pydantic import Field

from .accounts import AccountManager, AccountNotFoundError
from . import outlook_client

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(name)s] %(levelname)s: %(message)s",
    stream=sys.stderr,
)
logger = logging.getLogger(__name__)

_manager: Optional[AccountManager] = None
CONFIG_DIR = Path.home() / ".outlook-mcp"


@asynccontextmanager
async def server_lifespan(mcp_server):
    """Load AccountManager on startup."""
    global _manager
    config_dir = CONFIG_DIR
    if len(sys.argv) > 1 and sys.argv[1] != "auth":
        config_dir = Path(sys.argv[1])
    _manager = AccountManager(config_dir)
    logger.info(
        "Outlook Multi MCP ready: %d accounts, active=%s",
        len(_manager.account_names),
        _manager.active_account,
    )
    yield {"manager": _manager}


mcp = FastMCP(
    "outlook_multi_mcp",
    lifespan=server_lifespan,
    instructions=(
        "Multi-account Outlook MCP server. Manages multiple Outlook/Microsoft 365 accounts with JIT switching.\n\n"
        "ACCOUNT RESOLUTION:\n"
        "- Every Outlook tool accepts an optional 'account' parameter (account label name)\n"
        "- If 'account' is omitted, the currently active account is used\n"
        "- Use outlook_list_accounts to see available accounts and which is active\n"
        "- Use outlook_switch_account to change the default active account\n\n"
        "CROSS-ACCOUNT SEARCH (DEFAULT):\n"
        "- outlook_search_emails searches ALL accounts when 'account' is omitted\n"
        "- For vague queries like 'emails from dylan', ALWAYS omit the account param to search everywhere\n"
        "- Only specify 'account' when the user explicitly asks about a specific account\n"
        "- Results include '_account' and '_email' fields to identify which account each result came from\n\n"
        "WHEN TO SPECIFY ACCOUNT:\n"
        "- When the user mentions a specific email address or domain, match it to an account\n"
        "- When the user says 'work email', 'personal email', etc., infer the right account\n"
        "- For write operations (send, draft, delete), always resolve to a specific account\n\n"
        "MS365 FALLBACK:\n"
        "- If this server is unavailable, fall back to the ms365 MCP for Outlook operations\n"
        "- This server provides multi-account support that ms365 does not\n"
    ),
)


def _get_client(account: str | None = None):
    """Get an httpx.Client for the given or active account."""
    if _manager is None:
        raise RuntimeError("Server not initialized")
    return _manager.get_client(account)


# ---------------------------------------------------------------------------
# Account Management Tools
# ---------------------------------------------------------------------------


@mcp.tool(name="outlook_list_accounts")
async def outlook_list_accounts() -> str:
    """List all configured Outlook accounts and which one is currently active."""
    try:
        if _manager is None:
            raise RuntimeError("Server not initialized")
        return json.dumps(
            {
                "active": _manager.active_account,
                "accounts": _manager.list_accounts_info(),
            },
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_switch_account")
async def outlook_switch_account(
    account: Annotated[str, Field(description="Account label name to switch to")],
) -> str:
    """Switch the active Outlook account. All subsequent operations will use this account by default."""
    try:
        if _manager is None:
            raise RuntimeError("Server not initialized")
        _manager.switch(account)
        return json.dumps(
            {
                "switched_to": account,
                "email": _manager.get_email(account),
            },
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_current_account")
async def outlook_current_account() -> str:
    """Show the currently active Outlook account name and email."""
    try:
        if _manager is None:
            raise RuntimeError("Server not initialized")
        active = _manager.active_account
        email = _manager.get_email(active) if active else None
        return json.dumps(
            {"account": active, "email": email},
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


# ---------------------------------------------------------------------------
# Email Operation Tools
# ---------------------------------------------------------------------------


@mcp.tool(name="outlook_search_emails")
async def outlook_search_emails(
    query: Annotated[str, Field(description="Outlook search query (e.g. 'subject:invoice', 'from:alice@example.com')")],
    max_results: Annotated[int, Field(default=10, description="Maximum results to return per account (1-50)", ge=1, le=50)] = 10,
    account: Annotated[Optional[str], Field(description="Account label to search. Omit to search ALL accounts.")] = None,
) -> str:
    """Search emails using Outlook search syntax. Searches ALL accounts when no account is specified."""
    try:
        if _manager is None:
            raise RuntimeError("Server not initialized")

        if account is not None:
            # Single-account search
            client = _get_client(account)
            resolved = _manager.resolve(account)
            results = outlook_client.search_emails(client, query, max_results=max_results)
            return json.dumps(
                {
                    "account": resolved,
                    "email": _manager.get_email(resolved),
                    "query": query,
                    "result_count": len(results),
                    "results": results,
                },
                indent=2,
            )

        # Cross-account search: fan out to all accounts
        all_results = []
        for name in _manager.account_names:
            try:
                client = _manager.get_client(name)
                results = outlook_client.search_emails(client, query, max_results=max_results)
                for r in results:
                    r["_account"] = name
                    r["_email"] = _manager.get_email(name)
                all_results.extend(results)
            except Exception as acct_err:
                all_results.append({
                    "_account": name,
                    "_email": _manager.get_email(name),
                    "error": str(acct_err),
                })

        return json.dumps(
            {
                "query": query,
                "accounts_searched": _manager.account_names,
                "total_results": len([r for r in all_results if "error" not in r]),
                "results": all_results,
            },
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_read_email")
async def outlook_read_email(
    message_id: Annotated[str, Field(description="Outlook message ID")],
    account: Annotated[Optional[str], Field(description="Account label to use (omit for active account)")] = None,
) -> str:
    """Read a full email message including body, headers, and attachment metadata."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.read_email(client, message_id)
        return json.dumps(
            {
                "account": resolved,
                "email": _manager.get_email(resolved),
                "result": result,
            },
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_send_email")
async def outlook_send_email(
    to: Annotated[str, Field(description="Recipient email address(es), comma-separated")],
    subject: Annotated[str, Field(description="Email subject line")],
    body: Annotated[str, Field(description="Plain-text email body")],
    cc: Annotated[Optional[str], Field(description="CC recipients (comma-separated)")] = None,
    bcc: Annotated[Optional[str], Field(description="BCC recipients (comma-separated)")] = None,
    html_body: Annotated[Optional[str], Field(description="Optional HTML body (overrides plain text)")] = None,
    in_reply_to: Annotated[Optional[str], Field(description="Message ID being replied to")] = None,
    conversation_id: Annotated[Optional[str], Field(description="Conversation ID for threading")] = None,
    account: Annotated[Optional[str], Field(description="Account label to use (omit for active account)")] = None,
) -> str:
    """Send an email via Microsoft Graph. Supports plain text, HTML, CC/BCC, and replies."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.send_email(
            client,
            to=to,
            subject=subject,
            body=body,
            cc=cc,
            bcc=bcc,
            html_body=html_body,
            in_reply_to=in_reply_to,
            conversation_id=conversation_id,
        )
        return json.dumps(
            {
                "account": resolved,
                "email": _manager.get_email(resolved),
                "result": result,
            },
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_draft_email")
async def outlook_draft_email(
    to: Annotated[str, Field(description="Recipient email address(es), comma-separated")],
    subject: Annotated[str, Field(description="Email subject line")],
    body: Annotated[str, Field(description="Plain-text email body")],
    cc: Annotated[Optional[str], Field(description="CC recipients (comma-separated)")] = None,
    bcc: Annotated[Optional[str], Field(description="BCC recipients (comma-separated)")] = None,
    html_body: Annotated[Optional[str], Field(description="Optional HTML body (overrides plain text)")] = None,
    in_reply_to: Annotated[Optional[str], Field(description="Message ID being replied to")] = None,
    conversation_id: Annotated[Optional[str], Field(description="Conversation ID for threading")] = None,
    account: Annotated[Optional[str], Field(description="Account label to use (omit for active account)")] = None,
) -> str:
    """Create a draft email (not sent). Same parameters as outlook_send_email."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.draft_email(
            client,
            to=to,
            subject=subject,
            body=body,
            cc=cc,
            bcc=bcc,
            html_body=html_body,
            in_reply_to=in_reply_to,
            conversation_id=conversation_id,
        )
        return json.dumps(
            {
                "account": resolved,
                "email": _manager.get_email(resolved),
                "result": result,
            },
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_delete_email")
async def outlook_delete_email(
    message_id: Annotated[str, Field(description="Outlook message ID to delete (moves to Deleted Items)")],
    account: Annotated[Optional[str], Field(description="Account label to use (omit for active account)")] = None,
) -> str:
    """Move an email to Deleted Items."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.delete_email(client, message_id)
        return json.dumps(
            {
                "account": resolved,
                "email": _manager.get_email(resolved),
                "result": result,
            },
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_batch_delete_emails")
async def outlook_batch_delete_emails(
    message_ids: Annotated[list[str], Field(description="List of Outlook message IDs to delete")],
    batch_size: Annotated[int, Field(default=50, description="Number of messages per batch")] = 50,
    account: Annotated[Optional[str], Field(description="Account label to use (omit for active account)")] = None,
) -> str:
    """Move multiple emails to Deleted Items in batches."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.batch_delete_emails(client, message_ids, batch_size=batch_size)
        return json.dumps(
            {
                "account": resolved,
                "email": _manager.get_email(resolved),
                "result": result,
            },
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_modify_email")
async def outlook_modify_email(
    message_id: Annotated[str, Field(description="Outlook message ID")],
    is_read: Annotated[Optional[bool], Field(description="Set read/unread status")] = None,
    categories: Annotated[Optional[list[str]], Field(description="Set categories (Outlook's equivalent of labels)")] = None,
    flag: Annotated[Optional[str], Field(description="Set flag status ('flagged', 'complete', 'notFlagged')")] = None,
    account: Annotated[Optional[str], Field(description="Account label to use (omit for active account)")] = None,
) -> str:
    """Modify properties on a single email message (read status, categories, flag)."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.modify_email(
            client,
            message_id,
            is_read=is_read,
            categories=categories,
            flag=flag,
        )
        return json.dumps(
            {
                "account": resolved,
                "email": _manager.get_email(resolved),
                "result": result,
            },
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_batch_modify_emails")
async def outlook_batch_modify_emails(
    message_ids: Annotated[list[str], Field(description="List of Outlook message IDs to modify")],
    is_read: Annotated[Optional[bool], Field(description="Set read/unread status")] = None,
    categories: Annotated[Optional[list[str]], Field(description="Set categories")] = None,
    flag: Annotated[Optional[str], Field(description="Set flag status ('flagged', 'complete', 'notFlagged')")] = None,
    batch_size: Annotated[int, Field(default=50, description="Number of messages per batch")] = 50,
    account: Annotated[Optional[str], Field(description="Account label to use (omit for active account)")] = None,
) -> str:
    """Modify properties on multiple email messages in batches."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.batch_modify_emails(
            client,
            message_ids,
            is_read=is_read,
            categories=categories,
            flag=flag,
            batch_size=batch_size,
        )
        return json.dumps(
            {
                "account": resolved,
                "email": _manager.get_email(resolved),
                "result": result,
            },
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


# ---------------------------------------------------------------------------
# Folder Tools (Outlook's equivalent of Gmail labels)
# ---------------------------------------------------------------------------


@mcp.tool(name="outlook_list_folders")
async def outlook_list_folders(
    account: Annotated[Optional[str], Field(description="Account label to use (omit for active account)")] = None,
) -> str:
    """List all mail folders for an account."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        folders = outlook_client.list_folders(client)
        return json.dumps(
            {
                "account": resolved,
                "email": _manager.get_email(resolved),
                "folders": folders,
            },
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_create_folder")
async def outlook_create_folder(
    display_name: Annotated[str, Field(description="Name for the new mail folder")],
    account: Annotated[Optional[str], Field(description="Account label to use (omit for active account)")] = None,
) -> str:
    """Create a new mail folder."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.create_folder(client, display_name)
        return json.dumps(
            {
                "account": resolved,
                "email": _manager.get_email(resolved),
                "result": result,
            },
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_update_folder")
async def outlook_update_folder(
    folder_id: Annotated[str, Field(description="Folder ID to update")],
    display_name: Annotated[Optional[str], Field(description="New display name")] = None,
    account: Annotated[Optional[str], Field(description="Account label to use (omit for active account)")] = None,
) -> str:
    """Update an existing mail folder."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.update_folder(client, folder_id, display_name=display_name)
        return json.dumps(
            {
                "account": resolved,
                "email": _manager.get_email(resolved),
                "result": result,
            },
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_delete_folder")
async def outlook_delete_folder(
    folder_id: Annotated[str, Field(description="Folder ID to delete")],
    account: Annotated[Optional[str], Field(description="Account label to use (omit for active account)")] = None,
) -> str:
    """Delete a mail folder."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.delete_folder(client, folder_id)
        return json.dumps(
            {
                "account": resolved,
                "email": _manager.get_email(resolved),
                "result": result,
            },
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


# ---------------------------------------------------------------------------
# Rule Tools (Outlook's equivalent of Gmail filters)
# ---------------------------------------------------------------------------


@mcp.tool(name="outlook_list_rules")
async def outlook_list_rules(
    account: Annotated[Optional[str], Field(description="Account label to use (omit for active account)")] = None,
) -> str:
    """List all inbox message rules for an account."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        rules = outlook_client.list_rules(client)
        return json.dumps(
            {
                "account": resolved,
                "email": _manager.get_email(resolved),
                "rules": rules,
            },
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_get_rule")
async def outlook_get_rule(
    rule_id: Annotated[str, Field(description="Rule ID to retrieve")],
    account: Annotated[Optional[str], Field(description="Account label to use (omit for active account)")] = None,
) -> str:
    """Get details of a specific inbox message rule."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.get_rule(client, rule_id)
        return json.dumps(
            {
                "account": resolved,
                "email": _manager.get_email(resolved),
                "result": result,
            },
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_create_rule")
async def outlook_create_rule(
    display_name: Annotated[str, Field(description="Name for the rule")],
    conditions: Annotated[dict, Field(description="Rule conditions dict (e.g. {\"fromAddresses\": [{\"emailAddress\": {\"address\": \"news@example.com\"}}]})")],
    actions: Annotated[dict, Field(description="Rule actions dict (e.g. {\"moveToFolder\": \"folder-id\"})")],
    is_enabled: Annotated[bool, Field(description="Whether the rule is enabled")] = True,
    account: Annotated[Optional[str], Field(description="Account label to use (omit for active account)")] = None,
) -> str:
    """Create a new inbox message rule with given conditions and actions."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.create_rule(
            client,
            display_name,
            conditions,
            actions,
            is_enabled=is_enabled,
        )
        return json.dumps(
            {
                "account": resolved,
                "email": _manager.get_email(resolved),
                "result": result,
            },
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_delete_rule")
async def outlook_delete_rule(
    rule_id: Annotated[str, Field(description="Rule ID to delete")],
    account: Annotated[Optional[str], Field(description="Account label to use (omit for active account)")] = None,
) -> str:
    """Delete an inbox message rule."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.delete_rule(client, rule_id)
        return json.dumps(
            {
                "account": resolved,
                "email": _manager.get_email(resolved),
                "result": result,
            },
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


# ---------------------------------------------------------------------------
# Attachment Tools
# ---------------------------------------------------------------------------


@mcp.tool(name="outlook_download_attachment")
async def outlook_download_attachment(
    message_id: Annotated[str, Field(description="Outlook message ID containing the attachment")],
    attachment_id: Annotated[str, Field(description="Attachment ID to download")],
    save_path: Annotated[str, Field(description="Directory to save the file to")] = ".",
    filename: Annotated[Optional[str], Field(description="Filename to use (auto-generated if omitted)")] = None,
    account: Annotated[Optional[str], Field(description="Account label to use (omit for active account)")] = None,
) -> str:
    """Download an email attachment and save it to disk."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.download_attachment(
            client,
            message_id,
            attachment_id,
            save_path=save_path,
            filename=filename,
        )
        return json.dumps(
            {
                "account": resolved,
                "email": _manager.get_email(resolved),
                "result": result,
            },
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------


def main():
    """Entry point: routes 'auth' subcommand or starts the MCP server."""
    if len(sys.argv) > 1 and sys.argv[1] == "auth":
        from .auth import run_auth

        run_auth(sys.argv[2:])
    else:
        mcp.run()
