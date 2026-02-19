# outlook-multi-mcp Implementation Plan

> **For Claude:** REQUIRED SUB-SKILL: Use superpowers:executing-plans to implement this plan task-by-task.

**Goal:** Build a multi-account Outlook MCP server mirroring gmail-multi-mcp architecture, using MSAL + httpx for Microsoft Graph API.

**Architecture:** Four-layer stack — FastMCP server (tool handlers) → AccountManager (credential/token management via MSAL) → outlook_client (stateless Graph API wrapper via httpx) → Microsoft Graph REST API v1.0. Cross-account search fans out to all accounts when no account is specified.

**Tech Stack:** Python 3.11+, FastMCP, MSAL, httpx, Pydantic, pytest + pytest-asyncio

---

### Task 1: Project Scaffolding

**Files:**
- Create: `pyproject.toml`
- Create: `src/outlook_multi_mcp/__init__.py`
- Create: `tests/__init__.py`

**Step 1: Create pyproject.toml**

```toml
[build-system]
requires = ["hatchling"]
build-backend = "hatchling.build"

[project]
name = "outlook-multi-mcp"
version = "0.1.0"
description = "Multi-account Outlook MCP server with JIT account switching for Claude Code."
requires-python = ">=3.11"
dependencies = [
    "mcp[cli]>=1.0.0",
    "msal>=1.25.0",
    "httpx>=0.27.0",
    "pydantic>=2.0.0",
]

[project.scripts]
outlook-multi-mcp = "outlook_multi_mcp.server:main"
outlook-auth = "outlook_multi_mcp.auth:main"

[project.optional-dependencies]
dev = ["pytest>=8.0.0", "pytest-asyncio>=0.23.0"]

[tool.hatch.build.targets.wheel]
packages = ["src/outlook_multi_mcp"]

[tool.pytest.ini_options]
testpaths = ["tests"]
asyncio_mode = "auto"
```

**Step 2: Create `src/outlook_multi_mcp/__init__.py`**

```python
"""Multi-account Outlook MCP server with JIT account switching."""

__version__ = "0.1.0"
```

**Step 3: Create `tests/__init__.py`**

Empty file.

**Step 4: Initialize git and install dev dependencies**

Run:
```bash
cd /Users/home/repos/outlook-multi-mcp
git init
git checkout -b dev
uv init --no-readme 2>/dev/null || true
uv pip install -e ".[dev]"
```

**Step 5: Commit**

```bash
git add pyproject.toml src/outlook_multi_mcp/__init__.py tests/__init__.py docs/
git commit -m "feat: project scaffolding with pyproject.toml and package structure"
```

---

### Task 2: Account Manager

**Files:**
- Create: `src/outlook_multi_mcp/accounts.py`
- Create: `tests/conftest.py`
- Create: `tests/test_accounts.py`

**Step 1: Write test fixtures in `tests/conftest.py`**

```python
"""Shared fixtures for outlook-multi-mcp tests."""

import json
import pytest
from pathlib import Path


@pytest.fixture
def tmp_config_dir(tmp_path):
    """Create a temporary ~/.outlook-mcp structure."""
    accounts_dir = tmp_path / "accounts"
    accounts_dir.mkdir()

    # Fake Azure AD app config
    azure_app = {
        "client_id": "test-client-id-00000000-0000-0000-0000-000000000000",
        "tenant_id": "common",
    }
    (tmp_path / "azure-app.json").write_text(json.dumps(azure_app))

    # Fake MSAL token caches (serialized token cache JSON)
    for name, email in [("work", "work@example.com"), ("personal", "personal@outlook.com")]:
        token_cache = {
            "AccessToken": {
                f"test-{name}-access-token": {
                    "credential_type": "AccessToken",
                    "secret": f"eyJ-fake-{name}-token",
                    "home_account_id": f"{name}-home-id",
                    "environment": "login.microsoftonline.com",
                    "client_id": "test-client-id-00000000-0000-0000-0000-000000000000",
                    "target": "Mail.ReadWrite Mail.Send",
                    "realm": "common",
                }
            },
            "RefreshToken": {
                f"test-{name}-refresh-token": {
                    "credential_type": "RefreshToken",
                    "secret": f"0.fake-refresh-{name}",
                    "home_account_id": f"{name}-home-id",
                    "environment": "login.microsoftonline.com",
                    "client_id": "test-client-id-00000000-0000-0000-0000-000000000000",
                }
            },
            "Account": {
                f"{name}-home-id": {
                    "home_account_id": f"{name}-home-id",
                    "environment": "login.microsoftonline.com",
                    "username": email,
                    "local_account_id": f"{name}-local-id",
                    "realm": "common",
                }
            },
        }
        (accounts_dir / f"{name}.json").write_text(json.dumps(token_cache))

    # Config registry
    config = {
        "accounts": {
            "work": "work@example.com",
            "personal": "personal@outlook.com",
        },
        "default": "work",
    }
    (tmp_path / "config.json").write_text(json.dumps(config))

    return tmp_path
```

**Step 2: Write failing tests in `tests/test_accounts.py`**

```python
"""Tests for account manager."""

import json
import pytest
from unittest.mock import patch, MagicMock

from outlook_multi_mcp.accounts import AccountManager, AccountNotFoundError


class TestAccountManagerInit:
    def test_loads_accounts_from_config(self, tmp_config_dir):
        mgr = AccountManager(tmp_config_dir)
        assert set(mgr.account_names) == {"work", "personal"}

    def test_sets_default_account(self, tmp_config_dir):
        mgr = AccountManager(tmp_config_dir)
        assert mgr.active_account == "work"

    def test_sets_first_account_when_no_default(self, tmp_config_dir):
        config = json.loads((tmp_config_dir / "config.json").read_text())
        del config["default"]
        (tmp_config_dir / "config.json").write_text(json.dumps(config))
        mgr = AccountManager(tmp_config_dir)
        assert mgr.active_account in {"work", "personal"}

    def test_raises_on_missing_config(self, tmp_path):
        with pytest.raises(FileNotFoundError):
            AccountManager(tmp_path)

    def test_account_email_mapping(self, tmp_config_dir):
        mgr = AccountManager(tmp_config_dir)
        assert mgr.get_email("work") == "work@example.com"
        assert mgr.get_email("personal") == "personal@outlook.com"


class TestAccountManagerSwitch:
    def test_switch_account(self, tmp_config_dir):
        mgr = AccountManager(tmp_config_dir)
        mgr.switch("personal")
        assert mgr.active_account == "personal"

    def test_switch_to_unknown_account_raises(self, tmp_config_dir):
        mgr = AccountManager(tmp_config_dir)
        with pytest.raises(AccountNotFoundError):
            mgr.switch("nonexistent")


class TestAccountManagerResolve:
    def test_resolve_returns_explicit_account(self, tmp_config_dir):
        mgr = AccountManager(tmp_config_dir)
        assert mgr.resolve("personal") == "personal"

    def test_resolve_returns_active_when_none(self, tmp_config_dir):
        mgr = AccountManager(tmp_config_dir)
        assert mgr.resolve(None) == "work"

    def test_resolve_raises_on_unknown(self, tmp_config_dir):
        mgr = AccountManager(tmp_config_dir)
        with pytest.raises(AccountNotFoundError):
            mgr.resolve("nonexistent")

    def test_resolve_raises_when_no_accounts_configured(self, tmp_config_dir):
        mgr = AccountManager(tmp_config_dir)
        mgr._accounts.clear()
        mgr._active = None
        with pytest.raises(AccountNotFoundError, match="No accounts configured"):
            mgr.resolve(None)


class TestAccountManagerGetClient:
    @patch("outlook_multi_mcp.accounts.msal.PublicClientApplication")
    def test_get_client_returns_httpx_client(self, mock_pca_cls, tmp_config_dir):
        mock_app = MagicMock()
        mock_app.get_accounts.return_value = [{"home_account_id": "work-home-id", "username": "work@example.com"}]
        mock_app.acquire_token_silent.return_value = {"access_token": "eyJ-fresh-token"}
        mock_pca_cls.return_value = mock_app

        mgr = AccountManager(tmp_config_dir)
        client = mgr.get_client("work")

        assert client is not None
        assert "Authorization" in client.headers

    @patch("outlook_multi_mcp.accounts.msal.PublicClientApplication")
    def test_get_client_caches_client(self, mock_pca_cls, tmp_config_dir):
        mock_app = MagicMock()
        mock_app.get_accounts.return_value = [{"home_account_id": "work-home-id", "username": "work@example.com"}]
        mock_app.acquire_token_silent.return_value = {"access_token": "eyJ-fresh-token"}
        mock_pca_cls.return_value = mock_app

        mgr = AccountManager(tmp_config_dir)
        c1 = mgr.get_client("work")
        c2 = mgr.get_client("work")
        assert c1 is c2

    @patch("outlook_multi_mcp.accounts.msal.PublicClientApplication")
    def test_get_client_raises_when_silent_fails(self, mock_pca_cls, tmp_config_dir):
        mock_app = MagicMock()
        mock_app.get_accounts.return_value = [{"home_account_id": "work-home-id", "username": "work@example.com"}]
        mock_app.acquire_token_silent.return_value = None
        mock_pca_cls.return_value = mock_app

        mgr = AccountManager(tmp_config_dir)
        with pytest.raises(ValueError, match="re-authenticate"):
            mgr.get_client("work")


class TestAccountManagerAddAccount:
    def test_add_account_appears_in_account_names(self, tmp_config_dir):
        mgr = AccountManager(tmp_config_dir)
        mgr.add_account("new", "new@example.com", {"AccessToken": {}, "RefreshToken": {}})
        assert "new" in mgr.account_names

    def test_add_account_writes_token_cache_file(self, tmp_config_dir):
        mgr = AccountManager(tmp_config_dir)
        cache_data = {"AccessToken": {}, "RefreshToken": {}}
        mgr.add_account("new", "new@example.com", cache_data)
        creds_path = tmp_config_dir / "accounts" / "new.json"
        assert creds_path.exists()
        assert json.loads(creds_path.read_text()) == cache_data

    def test_add_account_updates_config_json(self, tmp_config_dir):
        mgr = AccountManager(tmp_config_dir)
        mgr.add_account("new", "new@example.com", {"AccessToken": {}, "RefreshToken": {}})
        config = json.loads((tmp_config_dir / "config.json").read_text())
        assert config["accounts"]["new"] == "new@example.com"
```

**Step 3: Run tests to verify they fail**

Run: `cd /Users/home/repos/outlook-multi-mcp && python -m pytest tests/test_accounts.py -v`
Expected: FAIL (module not found)

**Step 4: Write `src/outlook_multi_mcp/accounts.py`**

```python
"""Account manager for multi-Outlook credential handling via MSAL."""

import json
import logging
from dataclasses import dataclass
from pathlib import Path

import httpx
import msal

logger = logging.getLogger(__name__)

SCOPES = ["Mail.ReadWrite", "Mail.Send", "MailboxSettings.ReadWrite"]
GRAPH_BASE = "https://graph.microsoft.com/v1.0"


class AccountNotFoundError(Exception):
    """Raised when a requested account does not exist."""


@dataclass
class Account:
    name: str
    email: str
    token_cache_path: Path


class AccountManager:
    """Manages multiple Outlook accounts and their authenticated httpx clients."""

    def __init__(self, config_dir: Path):
        self._config_dir = Path(config_dir)
        self._accounts: dict[str, Account] = {}
        self._clients: dict[str, httpx.Client] = {}
        self._active: str | None = None
        self._azure_app_path = self._config_dir / "azure-app.json"
        self._load_config()

    def _load_config(self):
        config_path = self._config_dir / "config.json"
        if not config_path.exists():
            raise FileNotFoundError(f"Config not found: {config_path}")

        config = json.loads(config_path.read_text())
        accounts_dir = self._config_dir / "accounts"

        for name, email in config.get("accounts", {}).items():
            cache_path = accounts_dir / f"{name}.json"
            self._accounts[name] = Account(
                name=name, email=email, token_cache_path=cache_path
            )

        default = config.get("default")
        if default and default in self._accounts:
            self._active = default
        elif self._accounts:
            self._active = next(iter(self._accounts))

    @property
    def active_account(self) -> str | None:
        return self._active

    @property
    def account_names(self) -> list[str]:
        return list(self._accounts.keys())

    def get_email(self, name: str) -> str:
        if name not in self._accounts:
            raise AccountNotFoundError(f"Account not found: {name}")
        return self._accounts[name].email

    def switch(self, name: str):
        if name not in self._accounts:
            raise AccountNotFoundError(
                f"Account '{name}' not found. Available: {', '.join(self._accounts)}"
            )
        self._active = name
        logger.info("Switched active account to: %s", name)

    def resolve(self, account: str | None) -> str:
        if account is None and self._active is None:
            raise AccountNotFoundError("No accounts configured.")
        name = account or self._active
        if name not in self._accounts:
            raise AccountNotFoundError(
                f"Account '{name}' not found. Available: {', '.join(self._accounts)}"
            )
        return name

    def _get_azure_app_config(self) -> dict:
        return json.loads(self._azure_app_path.read_text())

    def _acquire_token(self, name: str) -> str:
        """Acquire a valid access token for the given account using MSAL."""
        acct = self._accounts[name]
        azure_config = self._get_azure_app_config()

        # Build MSAL app with serialized token cache
        cache = msal.SerializableTokenCache()
        if acct.token_cache_path.exists():
            cache.deserialize(acct.token_cache_path.read_text())

        app = msal.PublicClientApplication(
            azure_config["client_id"],
            authority=f"https://login.microsoftonline.com/{azure_config.get('tenant_id', 'common')}",
            token_cache=cache,
        )

        # Find the account in the cache
        accounts = app.get_accounts()
        if not accounts:
            raise ValueError(
                f"No cached accounts for '{name}'. Please re-authenticate with: outlook-auth --name {name}"
            )

        # Try silent token acquisition (uses refresh token if needed)
        result = app.acquire_token_silent(SCOPES, account=accounts[0])
        if not result:
            raise ValueError(
                f"Token acquisition failed for '{name}'. Please re-authenticate with: outlook-auth --name {name}"
            )

        # Persist updated cache (refresh tokens may have rotated)
        if cache.has_state_changed:
            acct.token_cache_path.write_text(cache.serialize())
            logger.info("Updated token cache for account: %s", name)

        return result["access_token"]

    def get_client(self, account: str | None = None) -> httpx.Client:
        name = self.resolve(account)
        if name in self._clients:
            return self._clients[name]

        token = self._acquire_token(name)

        client = httpx.Client(
            base_url=GRAPH_BASE,
            headers={
                "Authorization": f"Bearer {token}",
                "Content-Type": "application/json",
            },
            timeout=30.0,
        )
        self._clients[name] = client
        return client

    def list_accounts_info(self) -> list[dict]:
        return [
            {
                "name": name,
                "email": acct.email,
                "active": name == self._active,
            }
            for name, acct in self._accounts.items()
        ]

    def add_account(self, name: str, email: str, token_cache: dict):
        accounts_dir = self._config_dir / "accounts"
        accounts_dir.mkdir(exist_ok=True)
        cache_path = accounts_dir / f"{name}.json"
        cache_path.write_text(json.dumps(token_cache))

        self._accounts[name] = Account(
            name=name, email=email, token_cache_path=cache_path
        )
        self._clients.pop(name, None)

        config_path = self._config_dir / "config.json"
        config = (
            json.loads(config_path.read_text())
            if config_path.exists()
            else {"accounts": {}}
        )
        config["accounts"][name] = email
        config_path.write_text(json.dumps(config, indent=2))

        logger.info("Added account: %s (%s)", name, email)
```

**Step 5: Run tests**

Run: `cd /Users/home/repos/outlook-multi-mcp && python -m pytest tests/test_accounts.py -v`
Expected: All PASS

**Step 6: Commit**

```bash
git add src/outlook_multi_mcp/accounts.py tests/conftest.py tests/test_accounts.py
git commit -m "feat: account manager with MSAL token acquisition and multi-account support"
```

---

### Task 3: Outlook Client — Email Operations

**Files:**
- Create: `src/outlook_multi_mcp/outlook_client.py`
- Create: `tests/test_outlook_client.py`

**Step 1: Write failing tests in `tests/test_outlook_client.py`**

```python
"""Tests for the stateless Outlook Graph API client."""

import json
import pytest
from unittest.mock import MagicMock, patch
from pathlib import Path

import httpx

from outlook_multi_mcp import outlook_client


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
        assert len(result["attachments"]) == 1
        assert result["attachments"][0]["id"] == "att1"


class TestSendEmail:
    def test_send_email_posts_to_sendmail(self):
        client = _mock_client(status_code=202, json_data=None)
        # sendMail returns 202 with no body
        response = MagicMock(spec=httpx.Response)
        response.status_code = 202
        response.text = ""
        response.raise_for_status = MagicMock()
        client.post.return_value = response

        result = outlook_client.send_email(
            client, to="bob@example.com", subject="Hi", body="Hello"
        )
        assert result["status"] == "sent"
        client.post.assert_called_once()
        call_args = client.post.call_args
        assert call_args[0][0] == "/me/sendMail"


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


class TestDeleteEmail:
    def test_delete_moves_to_deleted_items(self):
        moved = {"id": "msg1", "parentFolderId": "deleteditems-id"}
        client = _mock_client(json_data=moved)
        result = outlook_client.delete_email(client, "msg1")
        assert result["id"] == "msg1"
        client.post.assert_called_once()


class TestModifyEmail:
    def test_modify_patches_message(self):
        updated = {"id": "msg1", "isRead": True, "categories": ["Important"]}
        client = _mock_client(json_data=updated)
        result = outlook_client.modify_email(
            client, "msg1", is_read=True, categories=["Important"]
        )
        assert result["id"] == "msg1"
        client.patch.assert_called_once()


class TestBatchDeleteEmails:
    def test_batch_delete(self):
        moved = {"id": "msg1", "parentFolderId": "deleteditems-id"}
        client = _mock_client(json_data=moved)
        result = outlook_client.batch_delete_emails(client, ["msg1", "msg2"])
        assert len(result["deleted"]) == 2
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


class TestListFolders:
    def test_list_folders(self):
        folders = [{"id": "inbox-id", "displayName": "Inbox", "totalItemCount": 42}]
        client = _mock_client(json_data={"value": folders})
        result = outlook_client.list_folders(client)
        assert len(result) == 1
        assert result[0]["displayName"] == "Inbox"


class TestCreateFolder:
    def test_create_folder(self):
        folder = {"id": "new-id", "displayName": "MyFolder"}
        client = _mock_client(json_data=folder)
        result = outlook_client.create_folder(client, "MyFolder")
        assert result["displayName"] == "MyFolder"


class TestUpdateFolder:
    def test_update_folder(self):
        folder = {"id": "f1", "displayName": "Renamed"}
        client = _mock_client(json_data=folder)
        result = outlook_client.update_folder(client, "f1", display_name="Renamed")
        assert result["displayName"] == "Renamed"


class TestDeleteFolder:
    def test_delete_folder(self):
        response = MagicMock(spec=httpx.Response)
        response.status_code = 204
        response.raise_for_status = MagicMock()
        client = MagicMock(spec=httpx.Client)
        client.delete.return_value = response
        result = outlook_client.delete_folder(client, "f1")
        assert result["deleted"] is True


class TestListRules:
    def test_list_rules(self):
        rules = [{"id": "r1", "displayName": "Rule 1", "isEnabled": True}]
        client = _mock_client(json_data={"value": rules})
        result = outlook_client.list_rules(client)
        assert len(result) == 1


class TestGetRule:
    def test_get_rule(self):
        rule = {"id": "r1", "displayName": "Rule 1"}
        client = _mock_client(json_data=rule)
        result = outlook_client.get_rule(client, "r1")
        assert result["id"] == "r1"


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


class TestDeleteRule:
    def test_delete_rule(self):
        response = MagicMock(spec=httpx.Response)
        response.status_code = 204
        response.raise_for_status = MagicMock()
        client = MagicMock(spec=httpx.Client)
        client.delete.return_value = response
        result = outlook_client.delete_rule(client, "r1")
        assert result["deleted"] is True


class TestDownloadAttachment:
    def test_download_attachment(self, tmp_path):
        import base64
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
```

**Step 2: Run tests to verify they fail**

Run: `cd /Users/home/repos/outlook-multi-mcp && python -m pytest tests/test_outlook_client.py -v`
Expected: FAIL (module not found)

**Step 3: Write `src/outlook_multi_mcp/outlook_client.py`**

```python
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
        Dict with status "sent".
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
```

**Step 4: Run tests**

Run: `cd /Users/home/repos/outlook-multi-mcp && python -m pytest tests/test_outlook_client.py -v`
Expected: All PASS

**Step 5: Commit**

```bash
git add src/outlook_multi_mcp/outlook_client.py tests/test_outlook_client.py
git commit -m "feat: stateless Outlook Graph API client with email, folder, rule, and attachment operations"
```

---

### Task 4: Auth CLI

**Files:**
- Create: `src/outlook_multi_mcp/auth.py`
- Create: `tests/test_auth.py`

**Step 1: Write failing tests in `tests/test_auth.py`**

```python
"""Tests for the OAuth authentication CLI."""

import json
import pytest
from unittest.mock import patch, MagicMock
from pathlib import Path

from outlook_multi_mcp.auth import run_auth


class TestRunAuth:
    def test_requires_name_argument(self):
        with pytest.raises(SystemExit):
            run_auth([])

    @patch("outlook_multi_mcp.auth.msal.PublicClientApplication")
    @patch("outlook_multi_mcp.auth.httpx.get")
    def test_successful_auth_saves_tokens(self, mock_httpx_get, mock_pca_cls, tmp_path):
        # Setup
        azure_app = {"client_id": "test-id", "tenant_id": "common"}
        (tmp_path / "azure-app.json").write_text(json.dumps(azure_app))
        (tmp_path / "accounts").mkdir()

        # Mock MSAL
        mock_app = MagicMock()
        flow = {"user_code": "ABC123", "verification_uri": "https://microsoft.com/devicelogin"}
        mock_app.initiate_device_flow.return_value = flow
        mock_app.acquire_token_by_device_flow.return_value = {"access_token": "eyJ-token"}

        cache = MagicMock()
        cache.serialize.return_value = '{"AccessToken": {}}'
        mock_app.token_cache = cache
        mock_pca_cls.return_value = mock_app

        # Mock Graph /me call
        me_response = MagicMock()
        me_response.json.return_value = {"mail": "user@example.com"}
        me_response.raise_for_status = MagicMock()
        mock_httpx_get.return_value = me_response

        # Run
        run_auth(["--name", "test", "--config-dir", str(tmp_path)])

        # Verify token cache saved
        assert (tmp_path / "accounts" / "test.json").exists()

        # Verify config updated
        config = json.loads((tmp_path / "config.json").read_text())
        assert config["accounts"]["test"] == "user@example.com"
```

**Step 2: Run tests to verify they fail**

Run: `cd /Users/home/repos/outlook-multi-mcp && python -m pytest tests/test_auth.py -v`
Expected: FAIL

**Step 3: Write `src/outlook_multi_mcp/auth.py`**

```python
"""OAuth authentication CLI for adding new Outlook accounts via MSAL device code flow."""

import argparse
import json
import sys
from pathlib import Path

import httpx
import msal

SCOPES = ["Mail.ReadWrite", "Mail.Send", "MailboxSettings.ReadWrite"]
CONFIG_DIR = Path.home() / ".outlook-mcp"


def run_auth(argv: list[str]):
    parser = argparse.ArgumentParser(description="Authenticate an Outlook account")
    parser.add_argument(
        "--name", required=True,
        help="Label for this account (e.g., 'work', 'personal')",
    )
    parser.add_argument(
        "--config-dir", type=Path, default=CONFIG_DIR,
        help="Config directory (default: ~/.outlook-mcp)",
    )
    args = parser.parse_args(argv)

    config_dir = args.config_dir
    azure_app_path = config_dir / "azure-app.json"
    if not azure_app_path.exists():
        print(f"Error: Azure app config not found at {azure_app_path}", file=sys.stderr)
        print("Create ~/.outlook-mcp/azure-app.json with {\"client_id\": \"...\", \"tenant_id\": \"...\"}", file=sys.stderr)
        sys.exit(1)

    accounts_dir = config_dir / "accounts"
    accounts_dir.mkdir(parents=True, exist_ok=True)

    azure_config = json.loads(azure_app_path.read_text())

    print(f"Authenticating account: {args.name}")

    # Build MSAL app with a fresh token cache
    cache = msal.SerializableTokenCache()
    app = msal.PublicClientApplication(
        azure_config["client_id"],
        authority=f"https://login.microsoftonline.com/{azure_config.get('tenant_id', 'common')}",
        token_cache=cache,
    )

    # Initiate device code flow
    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        print(f"Error: Could not initiate device flow: {flow}", file=sys.stderr)
        sys.exit(1)

    print(f"\nTo authenticate, visit: {flow['verification_uri']}")
    print(f"Enter code: {flow['user_code']}\n")
    print("Waiting for authentication...")

    result = app.acquire_token_by_device_flow(flow)
    if "access_token" not in result:
        print(f"Error: Authentication failed: {result.get('error_description', result)}", file=sys.stderr)
        sys.exit(1)

    # Save token cache
    cache_path = accounts_dir / f"{args.name}.json"
    cache_path.write_text(cache.serialize())
    print(f"Token cache saved to: {cache_path}")

    # Get the authenticated email address via Graph API
    me_resp = httpx.get(
        "https://graph.microsoft.com/v1.0/me",
        headers={"Authorization": f"Bearer {result['access_token']}"},
    )
    me_resp.raise_for_status()
    me_data = me_resp.json()
    email = me_data.get("mail") or me_data.get("userPrincipalName", "unknown")

    # Update config.json
    config_path = config_dir / "config.json"
    if config_path.exists():
        config = json.loads(config_path.read_text())
    else:
        config = {"accounts": {}}

    config["accounts"][args.name] = email
    if "default" not in config:
        config["default"] = args.name
    config_path.write_text(json.dumps(config, indent=2))

    print(f"Account '{args.name}' ({email}) added successfully!")


def main():
    run_auth(sys.argv[1:])
```

**Step 4: Run tests**

Run: `cd /Users/home/repos/outlook-multi-mcp && python -m pytest tests/test_auth.py -v`
Expected: All PASS

**Step 5: Commit**

```bash
git add src/outlook_multi_mcp/auth.py tests/test_auth.py
git commit -m "feat: OAuth device code auth CLI for adding Outlook accounts"
```

---

### Task 5: MCP Server — All Tools

**Files:**
- Create: `src/outlook_multi_mcp/server.py`
- Create: `tests/test_server.py`

**Step 1: Write failing tests in `tests/test_server.py`**

```python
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
            mgr.switch.assert_called_once_with("personal")

    @pytest.mark.asyncio
    async def test_switch_account_invalid(self):
        from outlook_multi_mcp.server import outlook_switch_account

        mgr = _make_mock_manager()
        mgr.switch.side_effect = AccountNotFoundError("not found")
        with patch("outlook_multi_mcp.server._manager", mgr):
            result = await outlook_switch_account(account="missing")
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


# ---------------------------------------------------------------------------
# Email Tools
# ---------------------------------------------------------------------------


class TestOutlookSearchEmails:
    @pytest.mark.asyncio
    async def test_search_cross_account(self):
        from outlook_multi_mcp.server import outlook_search_emails

        mgr = _make_mock_manager()
        work_svc = MagicMock()
        personal_svc = MagicMock()
        mgr.get_client.side_effect = lambda name: {"work": work_svc, "personal": personal_svc}[name]

        def search_by_client(client, query, max_results=10):
            if client == work_svc:
                return [{"id": "msg1", "subject": "Work email"}]
            return [{"id": "msg2", "subject": "Personal email"}]

        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.search_emails", side_effect=search_by_client),
        ):
            result = await outlook_search_emails(query="test")
            data = json.loads(result)
            assert data["accounts_searched"] == ["work", "personal"]
            assert data["total_results"] == 2
            assert data["results"][0]["_account"] == "work"
            assert data["results"][1]["_account"] == "personal"

    @pytest.mark.asyncio
    async def test_search_single_account(self):
        from outlook_multi_mcp.server import outlook_search_emails

        mgr = _make_mock_manager()
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.search_emails", return_value=[]),
        ):
            result = await outlook_search_emails(query="test", account="personal")
            data = json.loads(result)
            assert data["account"] == "personal"

    @pytest.mark.asyncio
    async def test_search_cross_account_partial_error(self):
        from outlook_multi_mcp.server import outlook_search_emails

        mgr = _make_mock_manager()
        mgr.get_client.side_effect = lambda name: (_ for _ in ()).throw(RuntimeError("Auth expired")) if name == "personal" else MagicMock()

        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.search_emails", return_value=[{"id": "msg1"}]),
        ):
            result = await outlook_search_emails(query="test")
            data = json.loads(result)
            assert data["total_results"] == 1
            assert any("error" in r for r in data["results"])


class TestOutlookReadEmail:
    @pytest.mark.asyncio
    async def test_read_email_delegates(self):
        from outlook_multi_mcp.server import outlook_read_email

        mgr = _make_mock_manager()
        mock_msg = {"id": "msg1", "subject": "Test", "body": "Hello"}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.read_email", return_value=mock_msg),
        ):
            result = await outlook_read_email(message_id="msg1")
            data = json.loads(result)
            assert data["account"] == "work"
            assert data["result"]["id"] == "msg1"


class TestOutlookSendEmail:
    @pytest.mark.asyncio
    async def test_send_email_delegates(self):
        from outlook_multi_mcp.server import outlook_send_email

        mgr = _make_mock_manager()
        mock_resp = {"status": "sent", "to": "bob@example.com", "subject": "Hi"}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.send_email", return_value=mock_resp),
        ):
            result = await outlook_send_email(
                to="bob@example.com", subject="Hi", body="Hello"
            )
            data = json.loads(result)
            assert data["account"] == "work"
            assert data["result"]["status"] == "sent"


class TestOutlookDraftEmail:
    @pytest.mark.asyncio
    async def test_draft_email_delegates(self):
        from outlook_multi_mcp.server import outlook_draft_email

        mgr = _make_mock_manager()
        mock_resp = {"id": "draft1", "subject": "Draft"}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.draft_email", return_value=mock_resp),
        ):
            result = await outlook_draft_email(
                to="bob@example.com", subject="Draft", body="Body"
            )
            data = json.loads(result)
            assert data["result"]["id"] == "draft1"


class TestOutlookDeleteEmail:
    @pytest.mark.asyncio
    async def test_delete_email_delegates(self):
        from outlook_multi_mcp.server import outlook_delete_email

        mgr = _make_mock_manager()
        mock_resp = {"id": "msg1"}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.delete_email", return_value=mock_resp),
        ):
            result = await outlook_delete_email(message_id="msg1")
            data = json.loads(result)
            assert data["result"]["id"] == "msg1"


class TestOutlookModifyEmail:
    @pytest.mark.asyncio
    async def test_modify_email_delegates(self):
        from outlook_multi_mcp.server import outlook_modify_email

        mgr = _make_mock_manager()
        mock_resp = {"id": "msg1", "isRead": True}
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.modify_email", return_value=mock_resp),
        ):
            result = await outlook_modify_email(message_id="msg1", is_read=True)
            data = json.loads(result)
            assert data["result"]["isRead"] is True


class TestOutlookListFolders:
    @pytest.mark.asyncio
    async def test_list_folders_delegates(self):
        from outlook_multi_mcp.server import outlook_list_folders

        mgr = _make_mock_manager()
        mock_folders = [{"id": "inbox-id", "displayName": "Inbox"}]
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.list_folders", return_value=mock_folders),
        ):
            result = await outlook_list_folders()
            data = json.loads(result)
            assert data["folders"] == mock_folders


class TestOutlookListRules:
    @pytest.mark.asyncio
    async def test_list_rules_delegates(self):
        from outlook_multi_mcp.server import outlook_list_rules

        mgr = _make_mock_manager()
        mock_rules = [{"id": "r1", "displayName": "Rule 1"}]
        with (
            patch("outlook_multi_mcp.server._manager", mgr),
            patch("outlook_multi_mcp.server.outlook_client.list_rules", return_value=mock_rules),
        ):
            result = await outlook_list_rules()
            data = json.loads(result)
            assert data["rules"] == mock_rules


class TestErrorHandling:
    @pytest.mark.asyncio
    async def test_all_tools_return_json_error_on_exception(self):
        from outlook_multi_mcp import server

        mgr = _make_mock_manager()
        mgr.get_client.side_effect = RuntimeError("Service failed")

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
```

**Step 2: Run tests to verify they fail**

Run: `cd /Users/home/repos/outlook-multi-mcp && python -m pytest tests/test_server.py -v`
Expected: FAIL

**Step 3: Write `src/outlook_multi_mcp/server.py`**

```python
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
        "Multi-account Outlook MCP server. Manages multiple Microsoft 365/Outlook accounts with JIT switching.\n\n"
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
        "FALLBACK:\n"
        "- If this server fails, fall back to the ms365 MCP (Claude.ai managed, single-account)\n"
    ),
)


def _get_client(account: str | None = None):
    """Get an authenticated httpx.Client, optionally for a specific account."""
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
    query: Annotated[str, Field(description="Outlook search query")],
    max_results: Annotated[int, Field(default=10, description="Maximum results per account (1-50)", ge=1, le=50)] = 10,
    account: Annotated[Optional[str], Field(description="Account label to search. Omit to search ALL accounts.")] = None,
) -> str:
    """Search emails using Outlook search syntax. Searches ALL accounts when no account is specified."""
    try:
        if _manager is None:
            raise RuntimeError("Server not initialized")

        if account is not None:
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

        # Cross-account search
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
    account: Annotated[Optional[str], Field(description="Account label (omit for active)")] = None,
) -> str:
    """Read a full email message including body, headers, and attachment metadata."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.read_email(client, message_id)
        return json.dumps(
            {"account": resolved, "email": _manager.get_email(resolved), "result": result},
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_send_email")
async def outlook_send_email(
    to: Annotated[str, Field(description="Recipient email address(es)")],
    subject: Annotated[str, Field(description="Email subject line")],
    body: Annotated[str, Field(description="Plain-text email body")],
    cc: Annotated[Optional[str], Field(description="CC recipients (comma-separated)")] = None,
    bcc: Annotated[Optional[str], Field(description="BCC recipients (comma-separated)")] = None,
    html_body: Annotated[Optional[str], Field(description="Optional HTML body")] = None,
    in_reply_to: Annotated[Optional[str], Field(description="Message ID being replied to")] = None,
    conversation_id: Annotated[Optional[str], Field(description="Conversation ID for threading")] = None,
    account: Annotated[Optional[str], Field(description="Account label (omit for active)")] = None,
) -> str:
    """Send an email. Supports plain text, HTML, and replies."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.send_email(
            client, to=to, subject=subject, body=body,
            cc=cc, bcc=bcc, html_body=html_body,
            in_reply_to=in_reply_to, conversation_id=conversation_id,
        )
        return json.dumps(
            {"account": resolved, "email": _manager.get_email(resolved), "result": result},
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_draft_email")
async def outlook_draft_email(
    to: Annotated[str, Field(description="Recipient email address(es)")],
    subject: Annotated[str, Field(description="Email subject line")],
    body: Annotated[str, Field(description="Plain-text email body")],
    cc: Annotated[Optional[str], Field(description="CC recipients (comma-separated)")] = None,
    bcc: Annotated[Optional[str], Field(description="BCC recipients (comma-separated)")] = None,
    html_body: Annotated[Optional[str], Field(description="Optional HTML body")] = None,
    account: Annotated[Optional[str], Field(description="Account label (omit for active)")] = None,
) -> str:
    """Create a draft email (not sent)."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.draft_email(
            client, to=to, subject=subject, body=body,
            cc=cc, bcc=bcc, html_body=html_body,
        )
        return json.dumps(
            {"account": resolved, "email": _manager.get_email(resolved), "result": result},
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_delete_email")
async def outlook_delete_email(
    message_id: Annotated[str, Field(description="Message ID to delete (moves to Deleted Items)")],
    account: Annotated[Optional[str], Field(description="Account label (omit for active)")] = None,
) -> str:
    """Move an email to Deleted Items."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.delete_email(client, message_id)
        return json.dumps(
            {"account": resolved, "email": _manager.get_email(resolved), "result": result},
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_batch_delete_emails")
async def outlook_batch_delete_emails(
    message_ids: Annotated[list[str], Field(description="List of message IDs to delete")],
    batch_size: Annotated[int, Field(default=50, description="Messages per batch")] = 50,
    account: Annotated[Optional[str], Field(description="Account label (omit for active)")] = None,
) -> str:
    """Delete multiple emails in batches."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.batch_delete_emails(client, message_ids, batch_size=batch_size)
        return json.dumps(
            {"account": resolved, "email": _manager.get_email(resolved), "result": result},
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_modify_email")
async def outlook_modify_email(
    message_id: Annotated[str, Field(description="Outlook message ID")],
    is_read: Annotated[Optional[bool], Field(description="Set read/unread status")] = None,
    categories: Annotated[Optional[list[str]], Field(description="Set categories")] = None,
    flag: Annotated[Optional[str], Field(description="Set flag: 'flagged', 'complete', 'notFlagged'")] = None,
    account: Annotated[Optional[str], Field(description="Account label (omit for active)")] = None,
) -> str:
    """Modify properties on a single email (read status, categories, flag)."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.modify_email(
            client, message_id,
            is_read=is_read, categories=categories, flag=flag,
        )
        return json.dumps(
            {"account": resolved, "email": _manager.get_email(resolved), "result": result},
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_batch_modify_emails")
async def outlook_batch_modify_emails(
    message_ids: Annotated[list[str], Field(description="List of message IDs to modify")],
    is_read: Annotated[Optional[bool], Field(description="Set read/unread status")] = None,
    categories: Annotated[Optional[list[str]], Field(description="Set categories")] = None,
    flag: Annotated[Optional[str], Field(description="Set flag status")] = None,
    batch_size: Annotated[int, Field(default=50, description="Messages per batch")] = 50,
    account: Annotated[Optional[str], Field(description="Account label (omit for active)")] = None,
) -> str:
    """Modify properties on multiple emails in batches."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.batch_modify_emails(
            client, message_ids,
            is_read=is_read, categories=categories, flag=flag,
            batch_size=batch_size,
        )
        return json.dumps(
            {"account": resolved, "email": _manager.get_email(resolved), "result": result},
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


# ---------------------------------------------------------------------------
# Folder Tools
# ---------------------------------------------------------------------------


@mcp.tool(name="outlook_list_folders")
async def outlook_list_folders(
    account: Annotated[Optional[str], Field(description="Account label (omit for active)")] = None,
) -> str:
    """List all mail folders for an account."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        folders = outlook_client.list_folders(client)
        return json.dumps(
            {"account": resolved, "email": _manager.get_email(resolved), "folders": folders},
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_create_folder")
async def outlook_create_folder(
    display_name: Annotated[str, Field(description="Folder name")],
    account: Annotated[Optional[str], Field(description="Account label (omit for active)")] = None,
) -> str:
    """Create a new mail folder."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.create_folder(client, display_name)
        return json.dumps(
            {"account": resolved, "email": _manager.get_email(resolved), "result": result},
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_update_folder")
async def outlook_update_folder(
    folder_id: Annotated[str, Field(description="Folder ID to update")],
    display_name: Annotated[Optional[str], Field(description="New folder name")] = None,
    account: Annotated[Optional[str], Field(description="Account label (omit for active)")] = None,
) -> str:
    """Update a mail folder."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.update_folder(client, folder_id, display_name=display_name)
        return json.dumps(
            {"account": resolved, "email": _manager.get_email(resolved), "result": result},
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_delete_folder")
async def outlook_delete_folder(
    folder_id: Annotated[str, Field(description="Folder ID to delete")],
    account: Annotated[Optional[str], Field(description="Account label (omit for active)")] = None,
) -> str:
    """Delete a mail folder."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.delete_folder(client, folder_id)
        return json.dumps(
            {"account": resolved, "email": _manager.get_email(resolved), "result": result},
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


# ---------------------------------------------------------------------------
# Rule Tools
# ---------------------------------------------------------------------------


@mcp.tool(name="outlook_list_rules")
async def outlook_list_rules(
    account: Annotated[Optional[str], Field(description="Account label (omit for active)")] = None,
) -> str:
    """List all inbox message rules for an account."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        rules = outlook_client.list_rules(client)
        return json.dumps(
            {"account": resolved, "email": _manager.get_email(resolved), "rules": rules},
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_get_rule")
async def outlook_get_rule(
    rule_id: Annotated[str, Field(description="Rule ID to retrieve")],
    account: Annotated[Optional[str], Field(description="Account label (omit for active)")] = None,
) -> str:
    """Get details of a specific inbox message rule."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.get_rule(client, rule_id)
        return json.dumps(
            {"account": resolved, "email": _manager.get_email(resolved), "result": result},
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_create_rule")
async def outlook_create_rule(
    display_name: Annotated[str, Field(description="Rule name")],
    conditions: Annotated[dict, Field(description="Rule conditions (e.g. {\"senderContains\": [\"news@example.com\"]})")],
    actions: Annotated[dict, Field(description="Rule actions (e.g. {\"moveToFolder\": \"folder-id\"})")],
    is_enabled: Annotated[bool, Field(description="Whether the rule is enabled")] = True,
    account: Annotated[Optional[str], Field(description="Account label (omit for active)")] = None,
) -> str:
    """Create a new inbox message rule."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.create_rule(
            client, display_name=display_name,
            conditions=conditions, actions=actions, is_enabled=is_enabled,
        )
        return json.dumps(
            {"account": resolved, "email": _manager.get_email(resolved), "result": result},
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


@mcp.tool(name="outlook_delete_rule")
async def outlook_delete_rule(
    rule_id: Annotated[str, Field(description="Rule ID to delete")],
    account: Annotated[Optional[str], Field(description="Account label (omit for active)")] = None,
) -> str:
    """Delete an inbox message rule."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.delete_rule(client, rule_id)
        return json.dumps(
            {"account": resolved, "email": _manager.get_email(resolved), "result": result},
            indent=2,
        )
    except Exception as e:
        return json.dumps({"error": str(e)})


# ---------------------------------------------------------------------------
# Attachment Tools
# ---------------------------------------------------------------------------


@mcp.tool(name="outlook_download_attachment")
async def outlook_download_attachment(
    message_id: Annotated[str, Field(description="Message ID containing the attachment")],
    attachment_id: Annotated[str, Field(description="Attachment ID to download")],
    save_path: Annotated[str, Field(description="Directory to save the file to")] = ".",
    filename: Annotated[Optional[str], Field(description="Filename (auto-detected if omitted)")] = None,
    account: Annotated[Optional[str], Field(description="Account label (omit for active)")] = None,
) -> str:
    """Download an email attachment and save it to disk."""
    try:
        client = _get_client(account)
        resolved = _manager.resolve(account)
        result = outlook_client.download_attachment(
            client, message_id, attachment_id,
            save_path=save_path, filename=filename,
        )
        return json.dumps(
            {"account": resolved, "email": _manager.get_email(resolved), "result": result},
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
```

**Step 4: Run all tests**

Run: `cd /Users/home/repos/outlook-multi-mcp && python -m pytest tests/ -v`
Expected: All PASS

**Step 5: Commit**

```bash
git add src/outlook_multi_mcp/server.py tests/test_server.py
git commit -m "feat: FastMCP server with 20 Outlook tools and cross-account search"
```

---

### Task 6: Gitignore, CLAUDE.md, and Final Commit

**Files:**
- Create: `.gitignore`
- Create: `CLAUDE.md`

**Step 1: Create `.gitignore`**

```gitignore
__pycache__/
*.py[cod]
*$py.class
*.egg-info/
dist/
build/
.eggs/
*.egg
.pytest_cache/
.venv/
venv/
.env
.claude/settings.local.json
```

**Step 2: Create `CLAUDE.md`**

```markdown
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
python -m pytest tests/ -v

# Add an account
outlook-auth --name <label>

# Start MCP server
outlook-multi-mcp
```

## Architecture

```
server.py → accounts.py → outlook_client.py → Microsoft Graph API v1.0
```

- `server.py`: 20 FastMCP tool handlers
- `accounts.py`: MSAL-based account manager
- `outlook_client.py`: Stateless httpx wrapper for Graph API
- `auth.py`: Device code flow CLI
```

**Step 3: Run full test suite**

Run: `cd /Users/home/repos/outlook-multi-mcp && python -m pytest tests/ -v`
Expected: All PASS

**Step 4: Commit and tag**

```bash
git add .gitignore CLAUDE.md
git commit -m "chore: add gitignore and project CLAUDE.md"
git tag v0.1.0
```

---

### Task 7: GitHub Deployment

**Step 1: Create GitHub repo and push**

```bash
cd /Users/home/repos/outlook-multi-mcp
gh repo create gwicho38/outlook-multi-mcp --public --source=. --push
```

**Step 2: Add discovery topics**

```bash
gh repo edit gwicho38/outlook-multi-mcp --add-topic mcp,outlook,microsoft-graph,multi-account,claude,oauth,python
```

---

### Task 8: Wire Up Claude Code MCP Config

**Step 1: Add to Claude Code MCP settings**

The user needs to add to their Claude Code MCP config (e.g. `~/.claude/mcp_servers.json` or project-level):

```json
{
  "outlook-multi-mcp": {
    "command": "uv",
    "args": ["run", "--directory", "/Users/home/repos/outlook-multi-mcp", "outlook-multi-mcp"]
  }
}
```

**Step 2: Create Azure AD app and authenticate accounts**

```bash
# 1. Create ~/.outlook-mcp/azure-app.json with client_id and tenant_id from Azure Portal
# 2. Authenticate each account:
outlook-auth --name work
outlook-auth --name personal
```

**Step 3: Verify with Claude Code**

Restart Claude Code, confirm `outlook_list_accounts` returns configured accounts.
