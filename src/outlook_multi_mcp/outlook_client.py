"""Microsoft Graph API wrapper functions for Outlook mail.

All functions are stateless: they accept an httpx.Client with Bearer auth,
call the appropriate Graph endpoint, and return results. No credentials
or account management is handled here.
"""

import base64
import logging
from pathlib import Path

import httpx

logger = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# Private helpers
# ---------------------------------------------------------------------------


def _format_address(addr: dict) -> str:
    """Format a Graph emailAddress dict as 'Name <email>' or just 'email'."""
    ea = addr.get("emailAddress", {})
    name = ea.get("name", "")
    address = ea.get("address", "")
    if name and name != address:
        return f"{name} <{address}>"
    return address


def _format_recipients(recipients: list[dict]) -> str:
    """Format a list of recipient dicts as comma-separated string."""
    return ", ".join(_format_address(r) for r in recipients)


def _build_recipient_list(addresses: str) -> list[dict]:
    """Convert a comma-separated email string to Graph recipient format."""
    return [
        {"emailAddress": {"address": addr.strip()}}
        for addr in addresses.split(",")
        if addr.strip()
    ]


def _summarize_message(msg: dict) -> dict:
    """Extract key fields from a Graph message into a flat summary dict."""
    return {
        "id": msg["id"],
        "conversationId": msg.get("conversationId", ""),
        "from": _format_address(msg.get("from", {})),
        "to": _format_recipients(msg.get("toRecipients", [])),
        "subject": msg.get("subject", ""),
        "date": msg.get("receivedDateTime", ""),
        "snippet": msg.get("bodyPreview", ""),
        "folderId": msg.get("parentFolderId", ""),
        "isRead": msg.get("isRead", False),
        "categories": msg.get("categories", []),
    }


# ---------------------------------------------------------------------------
# Email operations
# ---------------------------------------------------------------------------


def search_emails(
    client: httpx.Client, query: str, max_results: int = 10
) -> list[dict]:
    """Search messages using Outlook search syntax.

    Args:
        client: Authenticated httpx.Client with Graph base URL.
        query: Search query string.
        max_results: Maximum number of messages to return.

    Returns:
        List of message summary dicts.
    """
    resp = client.get(
        "/me/messages",
        params={
            "$search": f'"{query}"',
            "$top": max_results,
            "$select": "id,conversationId,subject,from,toRecipients,receivedDateTime,bodyPreview,parentFolderId,isRead,categories",
        },
    )
    resp.raise_for_status()
    messages = resp.json().get("value", [])
    return [_summarize_message(m) for m in messages]


def read_email(client: httpx.Client, message_id: str) -> dict:
    """Get a full message with body and attachment metadata.

    Args:
        client: Authenticated httpx.Client.
        message_id: The Outlook message ID.

    Returns:
        Dict with full message data including body and attachments.
    """
    resp = client.get(f"/me/messages/{message_id}")
    resp.raise_for_status()
    msg = resp.json()

    result = _summarize_message(msg)
    result["body"] = msg.get("body", {}).get("content", "")
    result["bodyContentType"] = msg.get("body", {}).get("contentType", "text")

    # Fetch attachments if present
    attachments = []
    if msg.get("hasAttachments"):
        att_resp = client.get(f"/me/messages/{message_id}/attachments")
        att_resp.raise_for_status()
        for att in att_resp.json().get("value", []):
            attachments.append({
                "id": att["id"],
                "name": att.get("name", ""),
                "contentType": att.get("contentType", ""),
                "size": att.get("size", 0),
            })
    result["attachments"] = attachments

    return result


def send_email(
    client: httpx.Client,
    to: str,
    subject: str,
    body: str,
    cc: str | None = None,
    bcc: str | None = None,
    html_body: str | None = None,
    in_reply_to: str | None = None,
    conversation_id: str | None = None,
) -> dict:
    """Send an email via Microsoft Graph.

    Args:
        client: Authenticated httpx.Client.
        to: Recipient email address(es), comma-separated.
        subject: Email subject line.
        body: Plain-text body.
        cc: CC recipients, comma-separated.
        bcc: BCC recipients, comma-separated.
        html_body: Optional HTML body (overrides plain text).
        in_reply_to: Message ID being replied to.
        conversation_id: Conversation ID for threading.

    Returns:
        Dict with status "sent", "to", and "subject".
    """
    content_type = "HTML" if html_body else "Text"
    content = html_body or body

    message: dict = {
        "subject": subject,
        "body": {"contentType": content_type, "content": content},
        "toRecipients": _build_recipient_list(to),
    }

    if cc:
        message["ccRecipients"] = _build_recipient_list(cc)
    if bcc:
        message["bccRecipients"] = _build_recipient_list(bcc)
    if conversation_id:
        message["conversationId"] = conversation_id

    payload: dict = {"message": message, "saveToSentItems": True}

    resp = client.post("/me/sendMail", json=payload)
    resp.raise_for_status()

    return {"status": "sent", "to": to, "subject": subject}


def draft_email(
    client: httpx.Client,
    to: str,
    subject: str,
    body: str,
    cc: str | None = None,
    bcc: str | None = None,
    html_body: str | None = None,
    in_reply_to: str | None = None,
    conversation_id: str | None = None,
) -> dict:
    """Create a draft message (not sent).

    Args:
        client: Authenticated httpx.Client.
        to: Recipient email address(es), comma-separated.
        subject: Email subject line.
        body: Plain-text body.
        cc: CC recipients, comma-separated.
        bcc: BCC recipients, comma-separated.
        html_body: Optional HTML body (overrides plain text).
        in_reply_to: Message ID being replied to.
        conversation_id: Conversation ID for threading.

    Returns:
        The created draft message dict.
    """
    content_type = "HTML" if html_body else "Text"
    content = html_body or body

    message: dict = {
        "subject": subject,
        "body": {"contentType": content_type, "content": content},
        "toRecipients": _build_recipient_list(to),
    }

    if cc:
        message["ccRecipients"] = _build_recipient_list(cc)
    if bcc:
        message["bccRecipients"] = _build_recipient_list(bcc)

    resp = client.post("/me/messages", json=message)
    resp.raise_for_status()
    return resp.json()


def delete_email(client: httpx.Client, message_id: str) -> dict:
    """Move a message to Deleted Items.

    Args:
        client: Authenticated httpx.Client.
        message_id: The Outlook message ID.

    Returns:
        The moved message dict.
    """
    resp = client.post(
        f"/me/messages/{message_id}/move",
        json={"destinationId": "deleteditems"},
    )
    resp.raise_for_status()
    return resp.json()


def batch_delete_emails(
    client: httpx.Client, message_ids: list[str], batch_size: int = 50
) -> dict:
    """Move multiple messages to Deleted Items in batches.

    Args:
        client: Authenticated httpx.Client.
        message_ids: List of message IDs to delete.
        batch_size: Number of messages to process per batch.

    Returns:
        Dict with 'deleted' (list of IDs) and 'errors' (list of error dicts).
    """
    deleted: list[str] = []
    errors: list[dict] = []

    for i in range(0, max(len(message_ids), 1), batch_size):
        batch = message_ids[i : i + batch_size]
        for msg_id in batch:
            try:
                delete_email(client, msg_id)
                deleted.append(msg_id)
            except Exception as exc:
                logger.warning("Failed to delete message %s: %s", msg_id, exc)
                errors.append({"message_id": msg_id, "error": str(exc)})

    return {"deleted": deleted, "errors": errors}


def modify_email(
    client: httpx.Client,
    message_id: str,
    is_read: bool | None = None,
    categories: list[str] | None = None,
    flag: str | None = None,
) -> dict:
    """Update properties on a single message.

    Args:
        client: Authenticated httpx.Client.
        message_id: The Outlook message ID.
        is_read: Set read/unread status.
        categories: Set categories (Outlook's equivalent of labels).
        flag: Set flag status ("flagged", "complete", "notFlagged").

    Returns:
        The updated message dict.
    """
    body: dict = {}
    if is_read is not None:
        body["isRead"] = is_read
    if categories is not None:
        body["categories"] = categories
    if flag is not None:
        body["flag"] = {"flagStatus": flag}

    resp = client.patch(f"/me/messages/{message_id}", json=body)
    resp.raise_for_status()
    return resp.json()


def batch_modify_emails(
    client: httpx.Client,
    message_ids: list[str],
    is_read: bool | None = None,
    categories: list[str] | None = None,
    flag: str | None = None,
    batch_size: int = 50,
) -> dict:
    """Modify properties on multiple messages in batches.

    Args:
        client: Authenticated httpx.Client.
        message_ids: List of message IDs to modify.
        is_read: Set read/unread status.
        categories: Set categories.
        flag: Set flag status.
        batch_size: Number of messages per batch.

    Returns:
        Dict with 'modified' (list of response dicts) and 'errors' (list of error dicts).
    """
    modified: list[dict] = []
    errors: list[dict] = []

    for i in range(0, max(len(message_ids), 1), batch_size):
        batch = message_ids[i : i + batch_size]
        for msg_id in batch:
            try:
                result = modify_email(
                    client, msg_id,
                    is_read=is_read,
                    categories=categories,
                    flag=flag,
                )
                modified.append(result)
            except Exception as exc:
                logger.warning("Failed to modify message %s: %s", msg_id, exc)
                errors.append({"message_id": msg_id, "error": str(exc)})

    return {"modified": modified, "errors": errors}


# ---------------------------------------------------------------------------
# Folders (Outlook's equivalent of Gmail labels)
# ---------------------------------------------------------------------------


def list_folders(client: httpx.Client) -> list[dict]:
    """List all mail folders.

    Returns:
        List of folder dicts.
    """
    resp = client.get("/me/mailFolders", params={"$top": 100})
    resp.raise_for_status()
    return resp.json().get("value", [])


def create_folder(client: httpx.Client, display_name: str) -> dict:
    """Create a new mail folder.

    Args:
        client: Authenticated httpx.Client.
        display_name: Name for the new folder.

    Returns:
        The created folder dict.
    """
    resp = client.post("/me/mailFolders", json={"displayName": display_name})
    resp.raise_for_status()
    return resp.json()


def update_folder(
    client: httpx.Client, folder_id: str, display_name: str | None = None
) -> dict:
    """Update a mail folder.

    Args:
        client: Authenticated httpx.Client.
        folder_id: The folder ID to update.
        display_name: New display name (optional).

    Returns:
        The updated folder dict.
    """
    body: dict = {}
    if display_name is not None:
        body["displayName"] = display_name

    resp = client.patch(f"/me/mailFolders/{folder_id}", json=body)
    resp.raise_for_status()
    return resp.json()


def delete_folder(client: httpx.Client, folder_id: str) -> dict:
    """Delete a mail folder.

    Args:
        client: Authenticated httpx.Client.
        folder_id: The folder ID to delete.

    Returns:
        Dict with 'deleted' (True) and 'folder_id'.
    """
    resp = client.delete(f"/me/mailFolders/{folder_id}")
    resp.raise_for_status()
    return {"deleted": True, "folder_id": folder_id}


# ---------------------------------------------------------------------------
# Rules (Outlook's equivalent of Gmail filters)
# ---------------------------------------------------------------------------


def list_rules(client: httpx.Client) -> list[dict]:
    """List all inbox message rules.

    Returns:
        List of rule dicts.
    """
    resp = client.get("/me/mailFolders/inbox/messageRules")
    resp.raise_for_status()
    return resp.json().get("value", [])


def get_rule(client: httpx.Client, rule_id: str) -> dict:
    """Get a specific inbox message rule.

    Args:
        client: Authenticated httpx.Client.
        rule_id: The rule ID.

    Returns:
        The rule dict.
    """
    resp = client.get(f"/me/mailFolders/inbox/messageRules/{rule_id}")
    resp.raise_for_status()
    return resp.json()


def create_rule(
    client: httpx.Client,
    display_name: str,
    conditions: dict,
    actions: dict,
    is_enabled: bool = True,
) -> dict:
    """Create a new inbox message rule.

    Args:
        client: Authenticated httpx.Client.
        display_name: Name for the rule.
        conditions: Rule conditions dict.
        actions: Rule actions dict.
        is_enabled: Whether the rule is enabled.

    Returns:
        The created rule dict.
    """
    body = {
        "displayName": display_name,
        "conditions": conditions,
        "actions": actions,
        "isEnabled": is_enabled,
    }
    resp = client.post("/me/mailFolders/inbox/messageRules", json=body)
    resp.raise_for_status()
    return resp.json()


def delete_rule(client: httpx.Client, rule_id: str) -> dict:
    """Delete an inbox message rule.

    Args:
        client: Authenticated httpx.Client.
        rule_id: The rule ID to delete.

    Returns:
        Dict with 'deleted' (True) and 'rule_id'.
    """
    resp = client.delete(f"/me/mailFolders/inbox/messageRules/{rule_id}")
    resp.raise_for_status()
    return {"deleted": True, "rule_id": rule_id}


# ---------------------------------------------------------------------------
# Attachments
# ---------------------------------------------------------------------------


def download_attachment(
    client: httpx.Client,
    message_id: str,
    attachment_id: str,
    save_path: str = ".",
    filename: str | None = None,
) -> dict:
    """Download an attachment and save it to disk.

    Args:
        client: Authenticated httpx.Client.
        message_id: The Outlook message ID containing the attachment.
        attachment_id: The attachment ID.
        save_path: Directory to save the file to.
        filename: Filename to use. Defaults to the attachment name.

    Returns:
        Dict with 'filename', 'path', and 'size'.
    """
    resp = client.get(f"/me/messages/{message_id}/attachments/{attachment_id}")
    resp.raise_for_status()
    att = resp.json()

    data = base64.b64decode(att.get("contentBytes", ""))
    if filename is None:
        filename = att.get("name", f"attachment_{attachment_id}")

    save_dir = Path(save_path)
    save_dir.mkdir(parents=True, exist_ok=True)
    file_path = save_dir / filename
    file_path.write_bytes(data)

    return {
        "filename": filename,
        "path": str(file_path),
        "size": len(data),
    }
