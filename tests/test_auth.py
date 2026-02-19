"""Tests for the Outlook auth CLI (device code flow)."""

import json

import pytest
from unittest.mock import patch, MagicMock

from outlook_multi_mcp.auth import run_auth


class TestAuthCLI:
    """Tests for the run_auth CLI entry point."""

    def test_name_is_required(self):
        """Calling run_auth without --name should exit with an error."""
        with pytest.raises(SystemExit):
            run_auth([])

    def test_missing_azure_app_config_exits(self, tmp_path):
        """If azure-app.json does not exist, run_auth should exit 1."""
        with pytest.raises(SystemExit) as exc_info:
            run_auth(["--name", "test", "--config-dir", str(tmp_path)])
        assert exc_info.value.code == 1

    @patch("outlook_multi_mcp.auth.httpx")
    @patch("outlook_multi_mcp.auth.msal")
    def test_successful_auth_flow(self, mock_msal, mock_httpx, tmp_path):
        """Full happy-path: device flow completes, token cache saved, config updated."""
        # Set up azure-app.json
        azure_app = {"client_id": "test-client-id", "tenant_id": "test-tenant-id"}
        (tmp_path / "azure-app.json").write_text(json.dumps(azure_app))

        # Mock SerializableTokenCache
        mock_cache = MagicMock()
        mock_cache.serialize.return_value = '{"token": "cache-data"}'
        mock_msal.SerializableTokenCache.return_value = mock_cache

        # Mock PublicClientApplication
        mock_app = MagicMock()
        mock_msal.PublicClientApplication.return_value = mock_app

        # Mock device flow initiation
        mock_app.initiate_device_flow.return_value = {
            "user_code": "ABC123",
            "verification_uri": "https://microsoft.com/devicelogin",
            "message": "To sign in, visit https://microsoft.com/devicelogin and enter ABC123",
        }

        # Mock token acquisition
        mock_app.acquire_token_by_device_flow.return_value = {
            "access_token": "REDACTED",
            "token_type": "Bearer",
        }

        # Mock Graph /me call
        mock_response = MagicMock()
        mock_response.json.return_value = {
            "mail": "user@outlook.com",
            "userPrincipalName": "user@outlook.com",
        }
        mock_httpx.get.return_value = mock_response

        # Run auth
        run_auth(["--name", "mywork", "--config-dir", str(tmp_path)])

        # Verify MSAL was configured correctly
        mock_msal.PublicClientApplication.assert_called_once_with(
            "test-client-id",
            authority="https://login.microsoftonline.com/test-tenant-id",
            token_cache=mock_cache,
        )
        mock_app.initiate_device_flow.assert_called_once_with(scopes=[
            "Mail.ReadWrite", "Mail.Send", "MailboxSettings.ReadWrite",
        ])

        # Verify token cache was saved to accounts/<name>.json
        cache_path = tmp_path / "accounts" / "mywork.json"
        assert cache_path.exists()
        assert json.loads(cache_path.read_text()) == {"token": "cache-data"}

        # Verify Graph /me was called with the access token
        mock_httpx.get.assert_called_once_with(
            "https://graph.microsoft.com/v1.0/me",
            headers={"Authorization": "Bearer REDACTED"},
        )

        # Verify config.json was created with account mapping
        config = json.loads((tmp_path / "config.json").read_text())
        assert config["accounts"]["mywork"] == "user@outlook.com"
        assert config["default"] == "mywork"

    @patch("outlook_multi_mcp.auth.httpx")
    @patch("outlook_multi_mcp.auth.msal")
    def test_sets_default_only_when_first_account(self, mock_msal, mock_httpx, tmp_path):
        """When config already has a default, adding a new account should not overwrite it."""
        # Set up azure-app.json
        (tmp_path / "azure-app.json").write_text(json.dumps({
            "client_id": "cid", "tenant_id": "tid",
        }))

        # Pre-existing config with a default
        (tmp_path / "config.json").write_text(json.dumps({
            "accounts": {"existing": "existing@outlook.com"},
            "default": "existing",
        }))

        # Mock MSAL
        mock_cache = MagicMock()
        mock_cache.serialize.return_value = "{}"
        mock_msal.SerializableTokenCache.return_value = mock_cache

        mock_app = MagicMock()
        mock_msal.PublicClientApplication.return_value = mock_app
        mock_app.initiate_device_flow.return_value = {
            "user_code": "XYZ",
            "verification_uri": "https://microsoft.com/devicelogin",
            "message": "Enter XYZ",
        }
        mock_app.acquire_token_by_device_flow.return_value = {
            "access_token": "tok",
            "token_type": "Bearer",
        }

        mock_response = MagicMock()
        mock_response.json.return_value = {"mail": "second@outlook.com"}
        mock_httpx.get.return_value = mock_response

        run_auth(["--name", "second", "--config-dir", str(tmp_path)])

        config = json.loads((tmp_path / "config.json").read_text())
        # Default should still be the original account
        assert config["default"] == "existing"
        # But the new account should be present
        assert config["accounts"]["second"] == "second@outlook.com"
        assert config["accounts"]["existing"] == "existing@outlook.com"

    @patch("outlook_multi_mcp.auth.httpx")
    @patch("outlook_multi_mcp.auth.msal")
    def test_device_flow_initiation_failure_exits(self, mock_msal, mock_httpx, tmp_path):
        """If initiate_device_flow returns no user_code, exit 1."""
        (tmp_path / "azure-app.json").write_text(json.dumps({
            "client_id": "cid", "tenant_id": "tid",
        }))

        mock_cache = MagicMock()
        mock_msal.SerializableTokenCache.return_value = mock_cache

        mock_app = MagicMock()
        mock_msal.PublicClientApplication.return_value = mock_app
        mock_app.initiate_device_flow.return_value = {
            "error": "authorization_pending",
            "error_description": "Something went wrong",
        }

        with pytest.raises(SystemExit) as exc_info:
            run_auth(["--name", "fail", "--config-dir", str(tmp_path)])
        assert exc_info.value.code == 1

    @patch("outlook_multi_mcp.auth.httpx")
    @patch("outlook_multi_mcp.auth.msal")
    def test_token_acquisition_failure_exits(self, mock_msal, mock_httpx, tmp_path):
        """If acquire_token_by_device_flow returns no access_token, exit 1."""
        (tmp_path / "azure-app.json").write_text(json.dumps({
            "client_id": "cid", "tenant_id": "tid",
        }))

        mock_cache = MagicMock()
        mock_msal.SerializableTokenCache.return_value = mock_cache

        mock_app = MagicMock()
        mock_msal.PublicClientApplication.return_value = mock_app
        mock_app.initiate_device_flow.return_value = {
            "user_code": "OK123",
            "verification_uri": "https://microsoft.com/devicelogin",
            "message": "Enter OK123",
        }
        mock_app.acquire_token_by_device_flow.return_value = {
            "error": "expired_token",
            "error_description": "The device code has expired.",
        }

        with pytest.raises(SystemExit) as exc_info:
            run_auth(["--name", "fail", "--config-dir", str(tmp_path)])
        assert exc_info.value.code == 1

    @patch("outlook_multi_mcp.auth.httpx")
    @patch("outlook_multi_mcp.auth.msal")
    def test_uses_upn_when_mail_is_none(self, mock_msal, mock_httpx, tmp_path):
        """When Graph /me returns no 'mail', fall back to userPrincipalName."""
        (tmp_path / "azure-app.json").write_text(json.dumps({
            "client_id": "cid", "tenant_id": "tid",
        }))

        mock_cache = MagicMock()
        mock_cache.serialize.return_value = "{}"
        mock_msal.SerializableTokenCache.return_value = mock_cache

        mock_app = MagicMock()
        mock_msal.PublicClientApplication.return_value = mock_app
        mock_app.initiate_device_flow.return_value = {
            "user_code": "AAA",
            "verification_uri": "https://microsoft.com/devicelogin",
            "message": "Enter AAA",
        }
        mock_app.acquire_token_by_device_flow.return_value = {
            "access_token": "tok",
            "token_type": "Bearer",
        }

        mock_response = MagicMock()
        mock_response.json.return_value = {
            "mail": None,
            "userPrincipalName": "user@contoso.onmicrosoft.com",
        }
        mock_httpx.get.return_value = mock_response

        run_auth(["--name", "contoso", "--config-dir", str(tmp_path)])

        config = json.loads((tmp_path / "config.json").read_text())
        assert config["accounts"]["contoso"] == "user@contoso.onmicrosoft.com"

    @patch("outlook_multi_mcp.auth.httpx")
    @patch("outlook_multi_mcp.auth.msal")
    def test_tenant_defaults_to_common(self, mock_msal, mock_httpx, tmp_path):
        """When azure-app.json has no tenant_id, authority should use 'common'."""
        (tmp_path / "azure-app.json").write_text(json.dumps({
            "client_id": "cid-only",
        }))

        mock_cache = MagicMock()
        mock_cache.serialize.return_value = "{}"
        mock_msal.SerializableTokenCache.return_value = mock_cache

        mock_app = MagicMock()
        mock_msal.PublicClientApplication.return_value = mock_app
        mock_app.initiate_device_flow.return_value = {
            "user_code": "BBB",
            "verification_uri": "https://microsoft.com/devicelogin",
            "message": "Enter BBB",
        }
        mock_app.acquire_token_by_device_flow.return_value = {
            "access_token": "tok",
            "token_type": "Bearer",
        }

        mock_response = MagicMock()
        mock_response.json.return_value = {"mail": "test@outlook.com"}
        mock_httpx.get.return_value = mock_response

        run_auth(["--name", "default-tenant", "--config-dir", str(tmp_path)])

        mock_msal.PublicClientApplication.assert_called_once_with(
            "cid-only",
            authority="https://login.microsoftonline.com/common",
            token_cache=mock_cache,
        )
