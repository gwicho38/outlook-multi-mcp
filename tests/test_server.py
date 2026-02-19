"""Tests for the FastMCP server with multi-account Outlook tools."""

import json
import pytest
from unittest.mock import patch, MagicMock

from outlook_multi_mcp.accounts import AccountNotFoundError


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _make_mock_manager():
    """Create a mock AccountManager with two accounts."""
    mgr = MagicMock()
    mgr.account_names = ["work", "personal"]
    mgr.active_account = "work"
    mgr.list_accounts_info.return_value = [
        {"name": "work", "email": "work@example.com", "active": True},
        {"name": "personal", "email": "personal@outlook.com", "active": False},
    ]
    mgr.get_email.side_effect = lambda name: {
        "work": "work@example.com",
        "personal": "personal@outlook.com",
    }[name]
    mgr.resolve.side_effect = lambda account: account or "work"
    mgr.get_client.return_value = MagicMock()
    return mgr


# ---------------------------------------------------------------------------
# Account Tools
# ---------------------------------------------------------------------------


class TestOutlookListAccounts:
    @pytest.mark.asyncio
    async def test_list_accounts_returns_all(self):
        from outlook_multi_mcp.server import outlook_list_accounts

        mgr = _make_mock_manager()
        with patch("outlook_multi_mcp.server._manager", mgr):
            result = await outlook_list_accounts()
            data = json.loads(result)
            assert data["active"] == "work"
            assert len(data["accounts"]) == 2
            assert data["accounts"][0]["name"] == "work"
            assert data["accounts"][0]["active"] is True

    @pytest.mark.asyncio
    async def test_list_accounts_when_not_initialized(self):
        from outlook_multi_mcp.server import outlook_list_accounts

        with patch("outlook_multi_mcp.server._manager", None):
            result = await outlook_list_accounts()
            data = json.loads(result)
            assert "error" in data


class TestOutlookSwitchAccount:
    @pytest.mark.asyncio
    async def test_switch_account_valid(self):
        from outlook_multi_mcp.server import outlook_switch_account

        mgr = _make_mock_manager()
        with patch("outlook_multi_mcp.server._manager", mgr):
            result = await outlook_switch_account(account="personal")
            data = json.loads(result)
            assert data["switched_to"] == "personal"
            assert data["email"] == "personal@outlook.com"
            mgr.switch.assert_called_once_with("personal")

    @pytest.mark.asyncio
    async def test_switch_account_invalid(self):
        from outlook_multi_mcp.server import outlook_switch_account

        mgr = _make_mock_manager()
        mgr.switch.side_effect = AccountNotFoundError("Account 'missing' not found")
        with patch("outlook_multi_mcp.server._manager", mgr):
            result = await outlook_switch_account(account="missing")
            data = json.loads(result)
            assert "error" in data
            assert "missing" in data["error"]

    @pytest.mark.asyncio
    async def test_switch_account_not_initialized(self):
        from outlook_multi_mcp.server import outlook_switch_account

        with patch("outlook_multi_mcp.server._manager", None):
            result = await outlook_switch_account(account="work")
            data = json.loads(result)
            assert "error" in data


class TestOutlookCurrentAccount:
    @pytest.mark.asyncio
    async def test_current_account(self):
        from outlook_multi_mcp.server import outlook_current_account

        mgr = _make_mock_manager()
        with patch("outlook_multi_mcp.server._manager", mgr):
            result = await outlook_current_account()
            data = json.loads(result)
            assert data["account"] == "work"
            assert data["email"] == "work@example.com"

    @pytest.mark.asyncio
    async def test_current_account_none_active(self):
        from outlook_multi_mcp.server import outlook_current_account

        mgr = _make_mock_manager()
        mgr.active_account = None
        with patch("outlook_multi_mcp.server._manager", mgr):
            result = await outlook_current_account()
            data = json.loads(result)
            assert data["account"] is None

    @pytest.mark.asyncio
    async def test_current_account_not_initialized(self):
        from outlook_multi_mcp.server import outlook_current_account

        with patch("outlook_multi_mcp.server._manager", None):
            result = await outlook_current_account()
            data = json.loads(result)
            assert "error" in data


# ---------------------------------------------------------------------------
# Email Tools
# ---------------------------------------------------------------------------


class TestOutlookSearchEmails:
    @pytest.mark.asyncio
    async def test_search_emails_cross_account(self):
        """When account is omitted, search fans out to ALL accounts."""
        from outlook_multi_mcp.server import outlook_search_emails

        mgr = _make_mock_manager()
        work_results = [{"id": "msg1", "subject": "Test"}]
        personal_results = [{"id": "msg2", "subject": "Other"}]

        work_client = MagicMock()
        personal_client = MagicMock()
        mgr.get_client.side_effect = lambda name: {
            "work": work_client,
            "personal": personal_client,
        }[name]

        def search_by_client(client, query, max_results=10):
            if client == work_client:
                return work_results
            return personal_results

        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.search_emails", side_effect=search_by_client) as mock_search,
        ):
            result = await outlook_search_emails(query="is:unread", max_results=5)
            data = json.loads(result)
            assert data["accounts_searched"] == ["work", "personal"]
            assert data["total_results"] == 2
            assert len(data["results"]) == 2
            # Results should have _account metadata
            assert data["results"][0]["_account"] == "work"
            assert data["results"][0]["_email"] == "work@example.com"
            assert data["results"][1]["_account"] == "personal"
            assert data["results"][1]["_email"] == "personal@outlook.com"
            assert mock_search.call_count == 2

    @pytest.mark.asyncio
    async def test_search_emails_with_account(self):
        """When account is specified, search only that account."""
        from outlook_multi_mcp.server import outlook_search_emails

        mgr = _make_mock_manager()
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.search_emails", return_value=[]) as mock_search,
        ):
            result = await outlook_search_emails(query="test", account="personal")
            data = json.loads(result)
            assert data["account"] == "personal"
            assert data["email"] == "personal@outlook.com"
            assert data["query"] == "test"
            assert data["result_count"] == 0

    @pytest.mark.asyncio
    async def test_search_emails_cross_account_partial_error(self):
        """Cross-account search includes errors per account without failing overall."""
        from outlook_multi_mcp.server import outlook_search_emails

        mgr = _make_mock_manager()

        def get_client_with_error(name):
            if name == "personal":
                raise RuntimeError("Auth expired")
            return MagicMock()

        mgr.get_client.side_effect = get_client_with_error

        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.search_emails", return_value=[{"id": "msg1"}]),
        ):
            result = await outlook_search_emails(query="test")
            data = json.loads(result)
            assert data["accounts_searched"] == ["work", "personal"]
            # work succeeds, personal errors
            assert data["total_results"] == 1
            assert any("error" in r for r in data["results"])
            # The error entry should still have account info
            error_entry = [r for r in data["results"] if "error" in r][0]
            assert error_entry["_account"] == "personal"
            assert error_entry["_email"] == "personal@outlook.com"

    @pytest.mark.asyncio
    async def test_search_emails_not_initialized(self):
        """Search should return error JSON when server not initialized."""
        from outlook_multi_mcp.server import outlook_search_emails

        with patch("outlook_multi_mcp.server._manager", None):
            result = await outlook_search_emails(query="test")
            data = json.loads(result)
            assert "error" in data


class TestOutlookReadEmail:
    @pytest.mark.asyncio
    async def test_read_email_delegates(self):
        from outlook_multi_mcp.server import outlook_read_email

        mgr = _make_mock_manager()
        mock_msg = {"id": "msg1", "subject": "Test", "body": "Hello"}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.read_email", return_value=mock_msg) as mock_read,
        ):
            result = await outlook_read_email(message_id="msg1")
            data = json.loads(result)
            assert data["account"] == "work"
            assert data["email"] == "work@example.com"
            assert data["result"]["id"] == "msg1"
            mock_read.assert_called_once_with(mgr.get_client.return_value, "msg1")

    @pytest.mark.asyncio
    async def test_read_email_with_account(self):
        from outlook_multi_mcp.server import outlook_read_email

        mgr = _make_mock_manager()
        mock_msg = {"id": "msg1", "subject": "Test"}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.read_email", return_value=mock_msg),
        ):
            result = await outlook_read_email(message_id="msg1", account="personal")
            data = json.loads(result)
            assert data["account"] == "personal"
            assert data["email"] == "personal@outlook.com"

    @pytest.mark.asyncio
    async def test_read_email_error(self):
        from outlook_multi_mcp.server import outlook_read_email

        mgr = _make_mock_manager()
        mgr.get_client.side_effect = Exception("API error")
        with patch("outlook_multi_mcp.server._manager", mgr):
            result = await outlook_read_email(message_id="msg1")
            data = json.loads(result)
            assert "error" in data


class TestOutlookSendEmail:
    @pytest.mark.asyncio
    async def test_send_email_delegates(self):
        from outlook_multi_mcp.server import outlook_send_email

        mgr = _make_mock_manager()
        mock_resp = {"status": "sent", "to": "bob@example.com", "subject": "Hi"}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.send_email", return_value=mock_resp) as mock_send,
        ):
            result = await outlook_send_email(
                to="bob@example.com", subject="Hi", body="Hello"
            )
            data = json.loads(result)
            assert data["account"] == "work"
            assert data["email"] == "work@example.com"
            assert data["result"]["status"] == "sent"
            mock_send.assert_called_once_with(
                mgr.get_client.return_value,
                to="bob@example.com",
                subject="Hi",
                body="Hello",
                cc=None,
                bcc=None,
                html_body=None,
                in_reply_to=None,
                conversation_id=None,
            )

    @pytest.mark.asyncio
    async def test_send_email_with_all_params(self):
        from outlook_multi_mcp.server import outlook_send_email

        mgr = _make_mock_manager()
        mock_resp = {"status": "sent", "to": "bob@example.com", "subject": "Re: Hi"}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.send_email", return_value=mock_resp) as mock_send,
        ):
            result = await outlook_send_email(
                to="bob@example.com",
                subject="Re: Hi",
                body="Reply",
                cc="carol@example.com",
                bcc="dave@example.com",
                html_body="<p>Reply</p>",
                in_reply_to="orig-msg-id",
                conversation_id="conv-123",
                account="personal",
            )
            data = json.loads(result)
            assert data["account"] == "personal"
            mock_send.assert_called_once()


class TestOutlookDraftEmail:
    @pytest.mark.asyncio
    async def test_draft_email_delegates(self):
        from outlook_multi_mcp.server import outlook_draft_email

        mgr = _make_mock_manager()
        mock_resp = {"id": "draft1", "subject": "Draft"}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.draft_email", return_value=mock_resp) as mock_draft,
        ):
            result = await outlook_draft_email(
                to="bob@example.com", subject="Draft", body="Body"
            )
            data = json.loads(result)
            assert data["account"] == "work"
            assert data["result"]["id"] == "draft1"
            mock_draft.assert_called_once_with(
                mgr.get_client.return_value,
                to="bob@example.com",
                subject="Draft",
                body="Body",
                cc=None,
                bcc=None,
                html_body=None,
                in_reply_to=None,
                conversation_id=None,
            )


class TestOutlookDeleteEmail:
    @pytest.mark.asyncio
    async def test_delete_email_delegates(self):
        from outlook_multi_mcp.server import outlook_delete_email

        mgr = _make_mock_manager()
        mock_resp = {"id": "msg1", "parentFolderId": "deleteditems"}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.delete_email", return_value=mock_resp) as mock_del,
        ):
            result = await outlook_delete_email(message_id="msg1")
            data = json.loads(result)
            assert data["account"] == "work"
            assert data["result"]["id"] == "msg1"
            mock_del.assert_called_once_with(mgr.get_client.return_value, "msg1")


class TestOutlookBatchDeleteEmails:
    @pytest.mark.asyncio
    async def test_batch_delete_delegates(self):
        from outlook_multi_mcp.server import outlook_batch_delete_emails

        mgr = _make_mock_manager()
        mock_resp = {"deleted": ["msg1", "msg2"], "errors": []}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.batch_delete_emails", return_value=mock_resp) as mock_batch,
        ):
            result = await outlook_batch_delete_emails(message_ids=["msg1", "msg2"])
            data = json.loads(result)
            assert data["account"] == "work"
            assert data["result"]["deleted"] == ["msg1", "msg2"]
            mock_batch.assert_called_once_with(
                mgr.get_client.return_value, ["msg1", "msg2"], batch_size=50
            )


class TestOutlookModifyEmail:
    @pytest.mark.asyncio
    async def test_modify_email_delegates(self):
        from outlook_multi_mcp.server import outlook_modify_email

        mgr = _make_mock_manager()
        mock_resp = {"id": "msg1", "isRead": True, "categories": ["Important"]}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.modify_email", return_value=mock_resp) as mock_mod,
        ):
            result = await outlook_modify_email(
                message_id="msg1", is_read=True, categories=["Important"]
            )
            data = json.loads(result)
            assert data["account"] == "work"
            assert data["result"]["id"] == "msg1"
            mock_mod.assert_called_once_with(
                mgr.get_client.return_value,
                "msg1",
                is_read=True,
                categories=["Important"],
                flag=None,
            )

    @pytest.mark.asyncio
    async def test_modify_email_with_flag(self):
        from outlook_multi_mcp.server import outlook_modify_email

        mgr = _make_mock_manager()
        mock_resp = {"id": "msg1", "flag": {"flagStatus": "flagged"}}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.modify_email", return_value=mock_resp),
        ):
            result = await outlook_modify_email(message_id="msg1", flag="flagged")
            data = json.loads(result)
            assert data["result"]["flag"]["flagStatus"] == "flagged"


class TestOutlookBatchModifyEmails:
    @pytest.mark.asyncio
    async def test_batch_modify_delegates(self):
        from outlook_multi_mcp.server import outlook_batch_modify_emails

        mgr = _make_mock_manager()
        mock_resp = {"modified": [{"id": "msg1"}], "errors": []}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.batch_modify_emails", return_value=mock_resp) as mock_batch,
        ):
            result = await outlook_batch_modify_emails(
                message_ids=["msg1"],
                is_read=True,
                categories=["Work"],
                flag="flagged",
            )
            data = json.loads(result)
            assert data["account"] == "work"
            mock_batch.assert_called_once_with(
                mgr.get_client.return_value,
                ["msg1"],
                is_read=True,
                categories=["Work"],
                flag="flagged",
                batch_size=50,
            )


# ---------------------------------------------------------------------------
# Folder Tools
# ---------------------------------------------------------------------------


class TestOutlookListFolders:
    @pytest.mark.asyncio
    async def test_list_folders_delegates(self):
        from outlook_multi_mcp.server import outlook_list_folders

        mgr = _make_mock_manager()
        mock_folders = [{"id": "folder1", "displayName": "Inbox"}]
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.list_folders", return_value=mock_folders) as mock_list,
        ):
            result = await outlook_list_folders()
            data = json.loads(result)
            assert data["account"] == "work"
            assert data["email"] == "work@example.com"
            assert data["folders"] == mock_folders
            mock_list.assert_called_once_with(mgr.get_client.return_value)


class TestOutlookCreateFolder:
    @pytest.mark.asyncio
    async def test_create_folder_delegates(self):
        from outlook_multi_mcp.server import outlook_create_folder

        mgr = _make_mock_manager()
        mock_folder = {"id": "folder2", "displayName": "Archive"}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.create_folder", return_value=mock_folder) as mock_create,
        ):
            result = await outlook_create_folder(display_name="Archive")
            data = json.loads(result)
            assert data["account"] == "work"
            assert data["result"]["displayName"] == "Archive"
            mock_create.assert_called_once_with(mgr.get_client.return_value, "Archive")


class TestOutlookUpdateFolder:
    @pytest.mark.asyncio
    async def test_update_folder_delegates(self):
        from outlook_multi_mcp.server import outlook_update_folder

        mgr = _make_mock_manager()
        mock_folder = {"id": "folder1", "displayName": "Renamed"}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.update_folder", return_value=mock_folder) as mock_update,
        ):
            result = await outlook_update_folder(folder_id="folder1", display_name="Renamed")
            data = json.loads(result)
            assert data["account"] == "work"
            assert data["result"]["displayName"] == "Renamed"
            mock_update.assert_called_once_with(
                mgr.get_client.return_value,
                "folder1",
                display_name="Renamed",
            )


class TestOutlookDeleteFolder:
    @pytest.mark.asyncio
    async def test_delete_folder_delegates(self):
        from outlook_multi_mcp.server import outlook_delete_folder

        mgr = _make_mock_manager()
        mock_resp = {"deleted": True, "folder_id": "folder1"}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.delete_folder", return_value=mock_resp) as mock_del,
        ):
            result = await outlook_delete_folder(folder_id="folder1")
            data = json.loads(result)
            assert data["account"] == "work"
            assert data["result"]["deleted"] is True
            mock_del.assert_called_once_with(mgr.get_client.return_value, "folder1")


# ---------------------------------------------------------------------------
# Rule Tools
# ---------------------------------------------------------------------------


class TestOutlookListRules:
    @pytest.mark.asyncio
    async def test_list_rules_delegates(self):
        from outlook_multi_mcp.server import outlook_list_rules

        mgr = _make_mock_manager()
        mock_rules = [{"id": "rule1", "displayName": "Auto-sort"}]
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.list_rules", return_value=mock_rules) as mock_list,
        ):
            result = await outlook_list_rules()
            data = json.loads(result)
            assert data["account"] == "work"
            assert data["email"] == "work@example.com"
            assert data["rules"] == mock_rules
            mock_list.assert_called_once_with(mgr.get_client.return_value)


class TestOutlookGetRule:
    @pytest.mark.asyncio
    async def test_get_rule_delegates(self):
        from outlook_multi_mcp.server import outlook_get_rule

        mgr = _make_mock_manager()
        mock_rule = {"id": "rule1", "displayName": "Auto-sort", "conditions": {}}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.get_rule", return_value=mock_rule) as mock_get,
        ):
            result = await outlook_get_rule(rule_id="rule1")
            data = json.loads(result)
            assert data["account"] == "work"
            assert data["result"]["id"] == "rule1"
            mock_get.assert_called_once_with(mgr.get_client.return_value, "rule1")


class TestOutlookCreateRule:
    @pytest.mark.asyncio
    async def test_create_rule_delegates(self):
        from outlook_multi_mcp.server import outlook_create_rule

        mgr = _make_mock_manager()
        conditions = {"fromAddresses": [{"emailAddress": {"address": "news@example.com"}}]}
        actions = {"moveToFolder": "folder-id"}
        mock_rule = {"id": "rule2", "displayName": "News Sort", "conditions": conditions, "actions": actions}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.create_rule", return_value=mock_rule) as mock_create,
        ):
            result = await outlook_create_rule(
                display_name="News Sort",
                conditions=conditions,
                actions=actions,
            )
            data = json.loads(result)
            assert data["account"] == "work"
            assert data["result"]["id"] == "rule2"
            mock_create.assert_called_once_with(
                mgr.get_client.return_value,
                "News Sort",
                conditions,
                actions,
                is_enabled=True,
            )

    @pytest.mark.asyncio
    async def test_create_rule_disabled(self):
        from outlook_multi_mcp.server import outlook_create_rule

        mgr = _make_mock_manager()
        mock_rule = {"id": "rule3", "isEnabled": False}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.create_rule", return_value=mock_rule) as mock_create,
        ):
            result = await outlook_create_rule(
                display_name="Disabled Rule",
                conditions={},
                actions={},
                is_enabled=False,
            )
            data = json.loads(result)
            assert data["result"]["isEnabled"] is False
            mock_create.assert_called_once_with(
                mgr.get_client.return_value,
                "Disabled Rule",
                {},
                {},
                is_enabled=False,
            )


class TestOutlookDeleteRule:
    @pytest.mark.asyncio
    async def test_delete_rule_delegates(self):
        from outlook_multi_mcp.server import outlook_delete_rule

        mgr = _make_mock_manager()
        mock_resp = {"deleted": True, "rule_id": "rule1"}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.delete_rule", return_value=mock_resp) as mock_del,
        ):
            result = await outlook_delete_rule(rule_id="rule1")
            data = json.loads(result)
            assert data["account"] == "work"
            assert data["result"]["deleted"] is True
            mock_del.assert_called_once_with(mgr.get_client.return_value, "rule1")


# ---------------------------------------------------------------------------
# Attachment Tools
# ---------------------------------------------------------------------------


class TestOutlookDownloadAttachment:
    @pytest.mark.asyncio
    async def test_download_attachment_delegates(self):
        from outlook_multi_mcp.server import outlook_download_attachment

        mgr = _make_mock_manager()
        mock_resp = {"filename": "report.pdf", "path": "/tmp/report.pdf", "size": 1024}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.download_attachment", return_value=mock_resp) as mock_dl,
        ):
            result = await outlook_download_attachment(
                message_id="msg1", attachment_id="att1", save_path="/tmp", filename="report.pdf"
            )
            data = json.loads(result)
            assert data["account"] == "work"
            assert data["email"] == "work@example.com"
            assert data["result"]["filename"] == "report.pdf"
            mock_dl.assert_called_once_with(
                mgr.get_client.return_value,
                "msg1",
                "att1",
                save_path="/tmp",
                filename="report.pdf",
            )

    @pytest.mark.asyncio
    async def test_download_attachment_default_params(self):
        from outlook_multi_mcp.server import outlook_download_attachment

        mgr = _make_mock_manager()
        mock_resp = {"filename": "auto.txt", "path": "./auto.txt", "size": 512}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.download_attachment", return_value=mock_resp) as mock_dl,
        ):
            result = await outlook_download_attachment(
                message_id="msg1", attachment_id="att1"
            )
            data = json.loads(result)
            assert data["result"]["filename"] == "auto.txt"
            mock_dl.assert_called_once_with(
                mgr.get_client.return_value,
                "msg1",
                "att1",
                save_path=".",
                filename=None,
            )


# ---------------------------------------------------------------------------
# Error Handling
# ---------------------------------------------------------------------------


class TestErrorHandling:
    @pytest.mark.asyncio
    async def test_all_tools_return_json_error_on_exception(self):
        """Every tool should catch exceptions and return JSON with 'error' key."""
        from outlook_multi_mcp import server

        mgr = _make_mock_manager()
        mgr.get_client.side_effect = RuntimeError("Client failed")

        tool_calls = [
            (server.outlook_search_emails, {"query": "test", "account": "work"}),
            (server.outlook_read_email, {"message_id": "msg1"}),
            (server.outlook_send_email, {"to": "a@b.com", "subject": "s", "body": "b"}),
            (server.outlook_draft_email, {"to": "a@b.com", "subject": "s", "body": "b"}),
            (server.outlook_delete_email, {"message_id": "msg1"}),
            (server.outlook_batch_delete_emails, {"message_ids": ["msg1"]}),
            (server.outlook_modify_email, {"message_id": "msg1"}),
            (server.outlook_batch_modify_emails, {"message_ids": ["msg1"]}),
            (server.outlook_list_folders, {}),
            (server.outlook_create_folder, {"display_name": "Test"}),
            (server.outlook_update_folder, {"folder_id": "f1"}),
            (server.outlook_delete_folder, {"folder_id": "f1"}),
            (server.outlook_list_rules, {}),
            (server.outlook_get_rule, {"rule_id": "r1"}),
            (server.outlook_create_rule, {"display_name": "R", "conditions": {}, "actions": {}}),
            (server.outlook_delete_rule, {"rule_id": "r1"}),
            (server.outlook_download_attachment, {"message_id": "msg1", "attachment_id": "att1"}),
        ]

        with patch("outlook_multi_mcp.server._manager", mgr):
            for tool_fn, kwargs in tool_calls:
                result = await tool_fn(**kwargs)
                data = json.loads(result)
                assert "error" in data, f"{tool_fn.__name__} did not return error JSON"

    @pytest.mark.asyncio
    async def test_account_tools_return_json_error_on_exception(self):
        """Account management tools should also return JSON errors."""
        from outlook_multi_mcp import server

        with patch("outlook_multi_mcp.server._manager", None):
            for tool_fn in [
                server.outlook_list_accounts,
                server.outlook_current_account,
            ]:
                result = await tool_fn()
                data = json.loads(result)
                assert "error" in data, f"{tool_fn.__name__} did not return error JSON"

            result = await server.outlook_switch_account(account="work")
            data = json.loads(result)
            assert "error" in data


# ---------------------------------------------------------------------------
# Main function
# ---------------------------------------------------------------------------


class TestMain:
    def test_main_calls_mcp_run(self):
        from outlook_multi_mcp.server import main

        with patch("outlook_multi_mcp.server.mcp") as mock_mcp:
            with patch("outlook_multi_mcp.server.sys") as mock_sys:
                mock_sys.argv = ["outlook-multi-mcp"]
                main()
                mock_mcp.run.assert_called_once()

    def test_main_routes_auth_subcommand(self):
        from outlook_multi_mcp.server import main

        with patch("outlook_multi_mcp.server.sys") as mock_sys:
            mock_sys.argv = ["outlook-multi-mcp", "auth", "--name", "work"]
            with patch("outlook_multi_mcp.server.mcp") as mock_mcp:
                with patch.dict("sys.modules", {"outlook_multi_mcp.auth": MagicMock()}) as mock_modules:
                    import sys
                    mock_auth_module = sys.modules["outlook_multi_mcp.auth"]
                    main()
                    mock_auth_module.run_auth.assert_called_once_with(["--name", "work"])
                    mock_mcp.run.assert_not_called()

    def test_main_does_not_route_non_auth_args(self):
        from outlook_multi_mcp.server import main

        with patch("outlook_multi_mcp.server.mcp") as mock_mcp:
            with patch("outlook_multi_mcp.server.sys") as mock_sys:
                mock_sys.argv = ["outlook-multi-mcp", "/some/config/path"]
                main()
                mock_mcp.run.assert_called_once()
