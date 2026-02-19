"""Tests for account manager."""

import json
import pytest
from pathlib import Path
from unittest.mock import patch, MagicMock

import httpx

from outlook_multi_mcp.accounts import AccountManager, AccountNotFoundError, Account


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
    def test_get_client_returns_httpx_client_with_auth(self, mock_pca_cls, tmp_config_dir):
        """get_client should return an httpx.Client with a Bearer Authorization header."""
        mock_app = MagicMock()
        mock_app.get_accounts.return_value = [{"username": "work@example.com"}]
        mock_app.acquire_token_silent.return_value = {
            "access_token": "fake-access-token-work",
        }
        mock_pca_cls.return_value = mock_app

        mgr = AccountManager(tmp_config_dir)
        client = mgr.get_client("work")

        assert isinstance(client, httpx.Client)
        assert client.headers["Authorization"] == "Bearer fake-access-token-work"

    @patch("outlook_multi_mcp.accounts.msal.PublicClientApplication")
    def test_get_client_caches_client(self, mock_pca_cls, tmp_config_dir):
        """Subsequent calls for the same account should return the cached client."""
        mock_app = MagicMock()
        mock_app.get_accounts.return_value = [{"username": "work@example.com"}]
        mock_app.acquire_token_silent.return_value = {
            "access_token": "fake-access-token-work",
        }
        mock_pca_cls.return_value = mock_app

        mgr = AccountManager(tmp_config_dir)
        c1 = mgr.get_client("work")
        c2 = mgr.get_client("work")
        assert c1 is c2
        # PCA should only have been constructed once
        assert mock_pca_cls.call_count == 1

    @patch("outlook_multi_mcp.accounts.msal.PublicClientApplication")
    def test_get_client_raises_when_silent_fails(self, mock_pca_cls, tmp_config_dir):
        """When acquire_token_silent returns an error, get_client should raise."""
        mock_app = MagicMock()
        mock_app.get_accounts.return_value = [{"username": "work@example.com"}]
        mock_app.acquire_token_silent.return_value = {
            "error": "interaction_required",
            "error_description": "User interaction is required.",
        }
        mock_pca_cls.return_value = mock_app

        mgr = AccountManager(tmp_config_dir)
        with pytest.raises(ValueError, match="Silent token acquisition failed"):
            mgr.get_client("work")

    @patch("outlook_multi_mcp.accounts.msal.PublicClientApplication")
    def test_get_client_raises_when_no_msal_accounts(self, mock_pca_cls, tmp_config_dir):
        """When there are no cached MSAL sessions, get_client should raise."""
        mock_app = MagicMock()
        mock_app.get_accounts.return_value = []
        mock_pca_cls.return_value = mock_app

        mgr = AccountManager(tmp_config_dir)
        with pytest.raises(AccountNotFoundError, match="No cached MSAL sessions"):
            mgr.get_client("work")


class TestAccountManagerAddAccount:
    def test_add_account_appears_in_account_names(self, tmp_config_dir):
        mgr = AccountManager(tmp_config_dir)
        mgr.add_account("new", "new@example.com", '{"fake": "cache"}')
        assert "new" in mgr.account_names

    def test_add_account_writes_token_cache_file(self, tmp_config_dir):
        mgr = AccountManager(tmp_config_dir)
        cache_data = '{"AccessToken": {}, "RefreshToken": {}}'
        mgr.add_account("new", "new@example.com", cache_data)
        cache_path = tmp_config_dir / "accounts" / "new.json"
        assert cache_path.exists()
        assert cache_path.read_text() == cache_data

    def test_add_account_updates_config_json(self, tmp_config_dir):
        mgr = AccountManager(tmp_config_dir)
        mgr.add_account("new", "new@example.com", '{"fake": "cache"}')
        config = json.loads((tmp_config_dir / "config.json").read_text())
        assert config["accounts"]["new"] == "new@example.com"

    @patch("outlook_multi_mcp.accounts.msal.PublicClientApplication")
    def test_add_account_invalidates_client_cache(self, mock_pca_cls, tmp_config_dir):
        """Re-adding an account should evict the cached httpx.Client."""
        mock_app = MagicMock()
        mock_app.get_accounts.return_value = [{"username": "work@example.com"}]
        mock_app.acquire_token_silent.return_value = {
            "access_token": "fake-access-token-work",
        }
        mock_pca_cls.return_value = mock_app

        mgr = AccountManager(tmp_config_dir)
        # Prime the cache
        c1 = mgr.get_client("work")
        assert mock_pca_cls.call_count == 1

        # Re-adding "work" should evict the cached client
        mgr.add_account("work", "work@example.com", '{"fake": "new-cache"}')
        assert "work" not in mgr._clients

        # Next get_client must rebuild (PCA constructed a second time)
        c2 = mgr.get_client("work")
        assert mock_pca_cls.call_count == 2
        assert c1 is not c2


class TestAccountManagerListInfo:
    def test_list_accounts_info(self, tmp_config_dir):
        mgr = AccountManager(tmp_config_dir)
        info = mgr.list_accounts_info()
        assert len(info) == 2
        names = {item["name"] for item in info}
        assert names == {"work", "personal"}
        active_items = [item for item in info if item["active"]]
        assert len(active_items) == 1
        assert active_items[0]["name"] == "work"
