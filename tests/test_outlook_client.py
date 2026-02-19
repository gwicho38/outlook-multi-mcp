"""Tests for the stateless Outlook Graph API client."""

import base64
import json
import pytest
from unittest.mock import MagicMock, patch, call
from pathlib import Path

import httpx

from outlook_multi_mcp import outlook_client


# ---------------------------------------------------------------------------
# Test helpers
# ---------------------------------------------------------------------------


def _mock_client(status_code=200, json_data=None):
    """Create a mock httpx.Client that returns the given response."""
    client = MagicMock(spec=httpx.Client)
    response = MagicMock(spec=httpx.Response)
    response.status_code = status_code
    response.json.return_value = json_data or {}
    response.raise_for_status = MagicMock()
    if status_code >= 400:
        response.raise_for_status.side_effect = httpx.HTTPStatusError(
            "error", request=MagicMock(), response=response
        )
    client.get.return_value = response
    client.post.return_value = response
    client.patch.return_value = response
    client.delete.return_value = response
    return client


# ---------------------------------------------------------------------------
# Private helper tests
# ---------------------------------------------------------------------------


class TestFormatAddress:
    def test_name_and_email(self):
        addr = {"emailAddress": {"name": "Alice", "address": "alice@example.com"}}
        assert outlook_client._format_address(addr) == "Alice <alice@example.com>"

    def test_email_only_when_name_matches_address(self):
        addr = {"emailAddress": {"name": "alice@example.com", "address": "alice@example.com"}}
        assert outlook_client._format_address(addr) == "alice@example.com"

    def test_email_only_when_no_name(self):
        addr = {"emailAddress": {"name": "", "address": "alice@example.com"}}
        assert outlook_client._format_address(addr) == "alice@example.com"

    def test_empty_dict(self):
        assert outlook_client._format_address({}) == ""

    def test_missing_email_address_key(self):
        addr = {"emailAddress": {}}
        assert outlook_client._format_address(addr) == ""


class TestFormatRecipients:
    def test_single_recipient(self):
        recipients = [{"emailAddress": {"name": "Bob", "address": "bob@example.com"}}]
        assert outlook_client._format_recipients(recipients) == "Bob <bob@example.com>"

    def test_multiple_recipients(self):
        recipients = [
            {"emailAddress": {"name": "Bob", "address": "bob@example.com"}},
            {"emailAddress": {"name": "Carol", "address": "carol@example.com"}},
        ]
        result = outlook_client._format_recipients(recipients)
        assert result == "Bob <bob@example.com>, Carol <carol@example.com>"

    def test_empty_list(self):
        assert outlook_client._format_recipients([]) == ""


class TestBuildRecipientList:
    def test_single_address(self):
        result = outlook_client._build_recipient_list("alice@example.com")
        assert result == [{"emailAddress": {"address": "alice@example.com"}}]

    def test_multiple_addresses(self):
        result = outlook_client._build_recipient_list("a@b.com, c@d.com")
        assert len(result) == 2
        assert result[0]["emailAddress"]["address"] == "a@b.com"
        assert result[1]["emailAddress"]["address"] == "c@d.com"

    def test_strips_whitespace(self):
        result = outlook_client._build_recipient_list("  a@b.com  ,  c@d.com  ")
        assert result[0]["emailAddress"]["address"] == "a@b.com"
        assert result[1]["emailAddress"]["address"] == "c@d.com"

    def test_ignores_empty_entries(self):
        result = outlook_client._build_recipient_list("a@b.com,,c@d.com,")
        assert len(result) == 2


class TestSummarizeMessage:
    def test_full_message(self):
        msg = {
            "id": "msg1",
            "conversationId": "conv1",
            "subject": "Hello",
            "from": {"emailAddress": {"name": "Alice", "address": "alice@example.com"}},
            "toRecipients": [{"emailAddress": {"name": "Bob", "address": "bob@example.com"}}],
            "receivedDateTime": "2026-02-19T10:00:00Z",
            "bodyPreview": "Hi there",
            "parentFolderId": "inbox-id",
            "isRead": False,
            "categories": ["Important"],
        }
        result = outlook_client._summarize_message(msg)
        assert result["id"] == "msg1"
        assert result["conversationId"] == "conv1"
        assert result["from"] == "Alice <alice@example.com>"
        assert result["to"] == "Bob <bob@example.com>"
        assert result["subject"] == "Hello"
        assert result["date"] == "2026-02-19T10:00:00Z"
        assert result["snippet"] == "Hi there"
        assert result["folderId"] == "inbox-id"
        assert result["isRead"] is False
        assert result["categories"] == ["Important"]

    def test_missing_optional_fields(self):
        msg = {"id": "msg2"}
        result = outlook_client._summarize_message(msg)
        assert result["id"] == "msg2"
        assert result["conversationId"] == ""
        assert result["from"] == ""
        assert result["to"] == ""
        assert result["subject"] == ""
        assert result["date"] == ""
        assert result["snippet"] == ""
        assert result["folderId"] == ""
        assert result["isRead"] is False
        assert result["categories"] == []


# ---------------------------------------------------------------------------
# Email operations tests
# ---------------------------------------------------------------------------


class TestSearchEmails:
    def test_search_returns_message_list(self):
        messages = [
            {
                "id": "msg1",
                "conversationId": "conv1",
                "subject": "Hello",
                "from": {"emailAddress": {"name": "Alice", "address": "alice@example.com"}},
                "toRecipients": [{"emailAddress": {"name": "Bob", "address": "bob@example.com"}}],
                "receivedDateTime": "2026-02-19T10:00:00Z",
                "bodyPreview": "Hi there",
                "parentFolderId": "inbox-id",
                "isRead": False,
                "categories": [],
            }
        ]
        client = _mock_client(json_data={"value": messages})
        results = outlook_client.search_emails(client, "Hello", max_results=10)
        assert len(results) == 1
        assert results[0]["id"] == "msg1"
        assert results[0]["from"] == "Alice <alice@example.com>"
        assert results[0]["subject"] == "Hello"

    def test_search_empty_results(self):
        client = _mock_client(json_data={"value": []})
        results = outlook_client.search_emails(client, "nonexistent")
        assert results == []

    def test_search_passes_correct_params(self):
        client = _mock_client(json_data={"value": []})
        outlook_client.search_emails(client, "test query", max_results=5)
        call_args = client.get.call_args
        assert call_args[0][0] == "/me/messages"
        params = call_args[1]["params"]
        assert params["$search"] == '"test query"'
        assert params["$top"] == 5
        assert "$select" in params

    def test_search_raises_on_error(self):
        client = _mock_client(status_code=401)
        with pytest.raises(httpx.HTTPStatusError):
            outlook_client.search_emails(client, "test")

    def test_search_multiple_results(self):
        messages = [
            {
                "id": f"msg{i}",
                "conversationId": f"conv{i}",
                "subject": f"Subject {i}",
                "from": {"emailAddress": {"name": "Sender", "address": "sender@example.com"}},
                "toRecipients": [],
                "receivedDateTime": f"2026-02-19T{10+i}:00:00Z",
                "bodyPreview": f"Preview {i}",
                "parentFolderId": "inbox-id",
                "isRead": True,
                "categories": [],
            }
            for i in range(3)
        ]
        client = _mock_client(json_data={"value": messages})
        results = outlook_client.search_emails(client, "Subject")
        assert len(results) == 3
        assert results[0]["id"] == "msg0"
        assert results[2]["id"] == "msg2"


class TestReadEmail:
    def test_read_returns_full_message(self):
        msg = {
            "id": "msg1",
            "conversationId": "conv1",
            "subject": "Hello",
            "from": {"emailAddress": {"name": "Alice", "address": "alice@example.com"}},
            "toRecipients": [{"emailAddress": {"name": "Bob", "address": "bob@example.com"}}],
            "receivedDateTime": "2026-02-19T10:00:00Z",
            "bodyPreview": "Hi there",
            "body": {"contentType": "text", "content": "Hi there, full body"},
            "parentFolderId": "inbox-id",
            "isRead": True,
            "categories": [],
            "hasAttachments": True,
        }
        attachments = [
            {
                "id": "att1",
                "name": "report.pdf",
                "contentType": "application/pdf",
                "size": 1024,
            }
        ]
        client = MagicMock(spec=httpx.Client)
        resp_msg = MagicMock(spec=httpx.Response)
        resp_msg.status_code = 200
        resp_msg.json.return_value = msg
        resp_msg.raise_for_status = MagicMock()

        resp_att = MagicMock(spec=httpx.Response)
        resp_att.status_code = 200
        resp_att.json.return_value = {"value": attachments}
        resp_att.raise_for_status = MagicMock()

        client.get.side_effect = [resp_msg, resp_att]

        result = outlook_client.read_email(client, "msg1")
        assert result["id"] == "msg1"
        assert result["body"] == "Hi there, full body"
        assert result["bodyContentType"] == "text"
        assert len(result["attachments"]) == 1
        assert result["attachments"][0]["id"] == "att1"
        assert result["attachments"][0]["name"] == "report.pdf"

    def test_read_without_attachments(self):
        msg = {
            "id": "msg2",
            "conversationId": "conv2",
            "subject": "No attachments",
            "from": {"emailAddress": {"name": "Alice", "address": "alice@example.com"}},
            "toRecipients": [],
            "receivedDateTime": "2026-02-19T10:00:00Z",
            "bodyPreview": "Plain message",
            "body": {"contentType": "text", "content": "Full plain message"},
            "parentFolderId": "inbox-id",
            "isRead": False,
            "categories": [],
            "hasAttachments": False,
        }
        client = _mock_client(json_data=msg)
        result = outlook_client.read_email(client, "msg2")
        assert result["id"] == "msg2"
        assert result["body"] == "Full plain message"
        assert result["attachments"] == []
        # Should only call GET once (no attachment fetch)
        assert client.get.call_count == 1

    def test_read_html_body(self):
        msg = {
            "id": "msg3",
            "subject": "HTML",
            "from": {"emailAddress": {"name": "Alice", "address": "alice@example.com"}},
            "toRecipients": [],
            "receivedDateTime": "2026-02-19T10:00:00Z",
            "bodyPreview": "HTML message",
            "body": {"contentType": "HTML", "content": "<p>Hello</p>"},
            "parentFolderId": "inbox-id",
            "isRead": True,
            "categories": [],
            "hasAttachments": False,
        }
        client = _mock_client(json_data=msg)
        result = outlook_client.read_email(client, "msg3")
        assert result["bodyContentType"] == "HTML"
        assert result["body"] == "<p>Hello</p>"


class TestSendEmail:
    def test_send_email_posts_to_sendmail(self):
        response = MagicMock(spec=httpx.Response)
        response.status_code = 202
        response.text = ""
        response.raise_for_status = MagicMock()
        client = MagicMock(spec=httpx.Client)
        client.post.return_value = response

        result = outlook_client.send_email(
            client, to="bob@example.com", subject="Hi", body="Hello"
        )
        assert result["status"] == "sent"
        assert result["to"] == "bob@example.com"
        assert result["subject"] == "Hi"
        client.post.assert_called_once()
        call_args = client.post.call_args
        assert call_args[0][0] == "/me/sendMail"

    def test_send_email_with_cc_and_bcc(self):
        response = MagicMock(spec=httpx.Response)
        response.status_code = 202
        response.raise_for_status = MagicMock()
        client = MagicMock(spec=httpx.Client)
        client.post.return_value = response

        outlook_client.send_email(
            client,
            to="bob@example.com",
            subject="Hi",
            body="Hello",
            cc="carol@example.com",
            bcc="dave@example.com",
        )
        call_args = client.post.call_args
        payload = call_args[1]["json"]
        assert "ccRecipients" in payload["message"]
        assert "bccRecipients" in payload["message"]

    def test_send_email_with_html_body(self):
        response = MagicMock(spec=httpx.Response)
        response.status_code = 202
        response.raise_for_status = MagicMock()
        client = MagicMock(spec=httpx.Client)
        client.post.return_value = response

        outlook_client.send_email(
            client,
            to="bob@example.com",
            subject="Hi",
            body="Plain text",
            html_body="<p>HTML content</p>",
        )
        call_args = client.post.call_args
        payload = call_args[1]["json"]
        assert payload["message"]["body"]["contentType"] == "HTML"
        assert payload["message"]["body"]["content"] == "<p>HTML content</p>"

    def test_send_email_with_conversation_id(self):
        response = MagicMock(spec=httpx.Response)
        response.status_code = 202
        response.raise_for_status = MagicMock()
        client = MagicMock(spec=httpx.Client)
        client.post.return_value = response

        outlook_client.send_email(
            client,
            to="bob@example.com",
            subject="Re: Hi",
            body="Reply",
            conversation_id="conv-123",
        )
        call_args = client.post.call_args
        payload = call_args[1]["json"]
        assert payload["message"]["conversationId"] == "conv-123"

    def test_send_email_saves_to_sent_items(self):
        response = MagicMock(spec=httpx.Response)
        response.status_code = 202
        response.raise_for_status = MagicMock()
        client = MagicMock(spec=httpx.Client)
        client.post.return_value = response

        outlook_client.send_email(
            client, to="bob@example.com", subject="Hi", body="Hello"
        )
        call_args = client.post.call_args
        payload = call_args[1]["json"]
        assert payload["saveToSentItems"] is True


class TestDraftEmail:
    def test_draft_creates_message(self):
        draft = {"id": "draft1", "subject": "Draft subject"}
        client = _mock_client(json_data=draft)
        result = outlook_client.draft_email(
            client, to="bob@example.com", subject="Draft subject", body="Draft body"
        )
        assert result["id"] == "draft1"
        client.post.assert_called_once()
        call_args = client.post.call_args
        assert call_args[0][0] == "/me/messages"

    def test_draft_with_cc(self):
        draft = {"id": "draft2", "subject": "With CC"}
        client = _mock_client(json_data=draft)
        outlook_client.draft_email(
            client,
            to="bob@example.com",
            subject="With CC",
            body="Body",
            cc="carol@example.com",
        )
        call_args = client.post.call_args
        payload = call_args[1]["json"]
        assert "ccRecipients" in payload

    def test_draft_with_html_body(self):
        draft = {"id": "draft3", "subject": "HTML Draft"}
        client = _mock_client(json_data=draft)
        outlook_client.draft_email(
            client,
            to="bob@example.com",
            subject="HTML Draft",
            body="Plain",
            html_body="<b>Bold</b>",
        )
        call_args = client.post.call_args
        payload = call_args[1]["json"]
        assert payload["body"]["contentType"] == "HTML"
        assert payload["body"]["content"] == "<b>Bold</b>"


class TestDeleteEmail:
    def test_delete_moves_to_deleted_items(self):
        moved = {"id": "msg1", "parentFolderId": "deleteditems-id"}
        client = _mock_client(json_data=moved)
        result = outlook_client.delete_email(client, "msg1")
        assert result["id"] == "msg1"
        client.post.assert_called_once()
        call_args = client.post.call_args
        assert call_args[0][0] == "/me/messages/msg1/move"
        assert call_args[1]["json"]["destinationId"] == "deleteditems"

    def test_delete_raises_on_error(self):
        client = _mock_client(status_code=404)
        with pytest.raises(httpx.HTTPStatusError):
            outlook_client.delete_email(client, "nonexistent")


class TestModifyEmail:
    def test_modify_patches_message(self):
        updated = {"id": "msg1", "isRead": True, "categories": ["Important"]}
        client = _mock_client(json_data=updated)
        result = outlook_client.modify_email(
            client, "msg1", is_read=True, categories=["Important"]
        )
        assert result["id"] == "msg1"
        client.patch.assert_called_once()
        call_args = client.patch.call_args
        assert call_args[0][0] == "/me/messages/msg1"

    def test_modify_is_read_only(self):
        updated = {"id": "msg1", "isRead": False}
        client = _mock_client(json_data=updated)
        outlook_client.modify_email(client, "msg1", is_read=False)
        call_args = client.patch.call_args
        body = call_args[1]["json"]
        assert body == {"isRead": False}

    def test_modify_categories_only(self):
        updated = {"id": "msg1", "categories": ["Red", "Blue"]}
        client = _mock_client(json_data=updated)
        outlook_client.modify_email(client, "msg1", categories=["Red", "Blue"])
        call_args = client.patch.call_args
        body = call_args[1]["json"]
        assert body == {"categories": ["Red", "Blue"]}

    def test_modify_flag(self):
        updated = {"id": "msg1", "flag": {"flagStatus": "flagged"}}
        client = _mock_client(json_data=updated)
        outlook_client.modify_email(client, "msg1", flag="flagged")
        call_args = client.patch.call_args
        body = call_args[1]["json"]
        assert body == {"flag": {"flagStatus": "flagged"}}

    def test_modify_no_changes(self):
        updated = {"id": "msg1"}
        client = _mock_client(json_data=updated)
        outlook_client.modify_email(client, "msg1")
        call_args = client.patch.call_args
        body = call_args[1]["json"]
        assert body == {}


class TestBatchDeleteEmails:
    def test_batch_delete(self):
        moved = {"id": "msg1", "parentFolderId": "deleteditems-id"}
        client = _mock_client(json_data=moved)
        result = outlook_client.batch_delete_emails(client, ["msg1", "msg2"])
        assert len(result["deleted"]) == 2
        assert result["errors"] == []

    def test_batch_delete_with_errors(self):
        client = MagicMock(spec=httpx.Client)
        good_resp = MagicMock(spec=httpx.Response)
        good_resp.status_code = 200
        good_resp.json.return_value = {"id": "msg1"}
        good_resp.raise_for_status = MagicMock()

        bad_resp = MagicMock(spec=httpx.Response)
        bad_resp.status_code = 404
        bad_resp.raise_for_status.side_effect = httpx.HTTPStatusError(
            "not found", request=MagicMock(), response=bad_resp
        )

        client.post.side_effect = [good_resp, bad_resp]

        result = outlook_client.batch_delete_emails(client, ["msg1", "msg2"])
        assert len(result["deleted"]) == 1
        assert len(result["errors"]) == 1
        assert result["errors"][0]["message_id"] == "msg2"

    def test_batch_delete_empty_list(self):
        client = _mock_client()
        result = outlook_client.batch_delete_emails(client, [])
        assert result["deleted"] == []
        assert result["errors"] == []


class TestBatchModifyEmails:
    def test_batch_modify(self):
        updated = {"id": "msg1", "isRead": True}
        client = _mock_client(json_data=updated)
        result = outlook_client.batch_modify_emails(
            client, ["msg1", "msg2"], is_read=True
        )
        assert len(result["modified"]) == 2
        assert result["errors"] == []

    def test_batch_modify_with_errors(self):
        client = MagicMock(spec=httpx.Client)
        good_resp = MagicMock(spec=httpx.Response)
        good_resp.status_code = 200
        good_resp.json.return_value = {"id": "msg1", "isRead": True}
        good_resp.raise_for_status = MagicMock()

        bad_resp = MagicMock(spec=httpx.Response)
        bad_resp.status_code = 500
        bad_resp.raise_for_status.side_effect = httpx.HTTPStatusError(
            "server error", request=MagicMock(), response=bad_resp
        )

        client.patch.side_effect = [good_resp, bad_resp]

        result = outlook_client.batch_modify_emails(
            client, ["msg1", "msg2"], is_read=True
        )
        assert len(result["modified"]) == 1
        assert len(result["errors"]) == 1

    def test_batch_modify_empty_list(self):
        client = _mock_client()
        result = outlook_client.batch_modify_emails(client, [])
        assert result["modified"] == []
        assert result["errors"] == []


# ---------------------------------------------------------------------------
# Folder operations tests
# ---------------------------------------------------------------------------


class TestListFolders:
    def test_list_folders(self):
        folders = [{"id": "inbox-id", "displayName": "Inbox", "totalItemCount": 42}]
        client = _mock_client(json_data={"value": folders})
        result = outlook_client.list_folders(client)
        assert len(result) == 1
        assert result[0]["displayName"] == "Inbox"
        # Verify correct endpoint
        call_args = client.get.call_args
        assert call_args[0][0] == "/me/mailFolders"
        assert call_args[1]["params"]["$top"] == 100

    def test_list_folders_empty(self):
        client = _mock_client(json_data={"value": []})
        result = outlook_client.list_folders(client)
        assert result == []


class TestCreateFolder:
    def test_create_folder(self):
        folder = {"id": "new-id", "displayName": "MyFolder"}
        client = _mock_client(json_data=folder)
        result = outlook_client.create_folder(client, "MyFolder")
        assert result["displayName"] == "MyFolder"
        call_args = client.post.call_args
        assert call_args[0][0] == "/me/mailFolders"
        assert call_args[1]["json"]["displayName"] == "MyFolder"


class TestUpdateFolder:
    def test_update_folder(self):
        folder = {"id": "f1", "displayName": "Renamed"}
        client = _mock_client(json_data=folder)
        result = outlook_client.update_folder(client, "f1", display_name="Renamed")
        assert result["displayName"] == "Renamed"
        call_args = client.patch.call_args
        assert call_args[0][0] == "/me/mailFolders/f1"
        assert call_args[1]["json"]["displayName"] == "Renamed"

    def test_update_folder_no_changes(self):
        folder = {"id": "f1", "displayName": "Original"}
        client = _mock_client(json_data=folder)
        outlook_client.update_folder(client, "f1")
        call_args = client.patch.call_args
        assert call_args[1]["json"] == {}


class TestDeleteFolder:
    def test_delete_folder(self):
        response = MagicMock(spec=httpx.Response)
        response.status_code = 204
        response.raise_for_status = MagicMock()
        client = MagicMock(spec=httpx.Client)
        client.delete.return_value = response
        result = outlook_client.delete_folder(client, "f1")
        assert result["deleted"] is True
        assert result["folder_id"] == "f1"
        client.delete.assert_called_once_with("/me/mailFolders/f1")


# ---------------------------------------------------------------------------
# Rule operations tests
# ---------------------------------------------------------------------------


class TestListRules:
    def test_list_rules(self):
        rules = [{"id": "r1", "displayName": "Rule 1", "isEnabled": True}]
        client = _mock_client(json_data={"value": rules})
        result = outlook_client.list_rules(client)
        assert len(result) == 1
        assert result[0]["displayName"] == "Rule 1"
        call_args = client.get.call_args
        assert call_args[0][0] == "/me/mailFolders/inbox/messageRules"

    def test_list_rules_empty(self):
        client = _mock_client(json_data={"value": []})
        result = outlook_client.list_rules(client)
        assert result == []


class TestGetRule:
    def test_get_rule(self):
        rule = {"id": "r1", "displayName": "Rule 1"}
        client = _mock_client(json_data=rule)
        result = outlook_client.get_rule(client, "r1")
        assert result["id"] == "r1"
        call_args = client.get.call_args
        assert call_args[0][0] == "/me/mailFolders/inbox/messageRules/r1"


class TestCreateRule:
    def test_create_rule(self):
        rule = {"id": "r2", "displayName": "New Rule"}
        client = _mock_client(json_data=rule)
        result = outlook_client.create_rule(
            client,
            display_name="New Rule",
            conditions={"senderContains": ["news@example.com"]},
            actions={"moveToFolder": "folder-id"},
        )
        assert result["id"] == "r2"
        call_args = client.post.call_args
        assert call_args[0][0] == "/me/mailFolders/inbox/messageRules"
        body = call_args[1]["json"]
        assert body["displayName"] == "New Rule"
        assert body["isEnabled"] is True

    def test_create_rule_disabled(self):
        rule = {"id": "r3", "displayName": "Disabled Rule", "isEnabled": False}
        client = _mock_client(json_data=rule)
        outlook_client.create_rule(
            client,
            display_name="Disabled Rule",
            conditions={},
            actions={},
            is_enabled=False,
        )
        call_args = client.post.call_args
        body = call_args[1]["json"]
        assert body["isEnabled"] is False


class TestDeleteRule:
    def test_delete_rule(self):
        response = MagicMock(spec=httpx.Response)
        response.status_code = 204
        response.raise_for_status = MagicMock()
        client = MagicMock(spec=httpx.Client)
        client.delete.return_value = response
        result = outlook_client.delete_rule(client, "r1")
        assert result["deleted"] is True
        assert result["rule_id"] == "r1"
        client.delete.assert_called_once_with("/me/mailFolders/inbox/messageRules/r1")


# ---------------------------------------------------------------------------
# Attachment tests
# ---------------------------------------------------------------------------


class TestDownloadAttachment:
    def test_download_attachment(self, tmp_path):
        content = base64.b64encode(b"file content").decode()
        attachment = {
            "id": "att1",
            "name": "report.pdf",
            "contentType": "application/pdf",
            "contentBytes": content,
        }
        client = _mock_client(json_data=attachment)
        result = outlook_client.download_attachment(
            client, "msg1", "att1", save_path=str(tmp_path), filename="report.pdf"
        )
        assert result["filename"] == "report.pdf"
        assert result["size"] == len(b"file content")
        assert (tmp_path / "report.pdf").exists()
        assert (tmp_path / "report.pdf").read_bytes() == b"file content"

    def test_download_attachment_default_filename(self, tmp_path):
        content = base64.b64encode(b"data").decode()
        attachment = {
            "id": "att2",
            "name": "document.docx",
            "contentBytes": content,
        }
        client = _mock_client(json_data=attachment)
        result = outlook_client.download_attachment(
            client, "msg1", "att2", save_path=str(tmp_path)
        )
        assert result["filename"] == "document.docx"
        assert (tmp_path / "document.docx").exists()

    def test_download_attachment_fallback_filename(self, tmp_path):
        content = base64.b64encode(b"data").decode()
        attachment = {
            "id": "att3",
            "contentBytes": content,
        }
        client = _mock_client(json_data=attachment)
        result = outlook_client.download_attachment(
            client, "msg1", "att3", save_path=str(tmp_path)
        )
        assert result["filename"] == "attachment_att3"

    def test_download_attachment_creates_directory(self, tmp_path):
        content = base64.b64encode(b"data").decode()
        attachment = {
            "id": "att4",
            "name": "file.txt",
            "contentBytes": content,
        }
        nested_dir = str(tmp_path / "nested" / "dir")
        client = _mock_client(json_data=attachment)
        result = outlook_client.download_attachment(
            client, "msg1", "att4", save_path=nested_dir, filename="file.txt"
        )
        assert Path(result["path"]).exists()

    def test_download_attachment_correct_endpoint(self, tmp_path):
        content = base64.b64encode(b"data").decode()
        attachment = {"id": "att5", "name": "f.txt", "contentBytes": content}
        client = _mock_client(json_data=attachment)
        outlook_client.download_attachment(
            client, "msg-abc", "att-xyz", save_path=str(tmp_path)
        )
        call_args = client.get.call_args
        assert call_args[0][0] == "/me/messages/msg-abc/attachments/att-xyz"
