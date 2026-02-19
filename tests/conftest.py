"""Shared fixtures for outlook-multi-mcp tests."""

import json
import pytest
from pathlib import Path

import msal


def _build_fake_msal_cache(name: str, email: str) -> str:
    """Build a serialized MSAL token cache with a fake account and tokens."""
    cache = msal.SerializableTokenCache()

    # Construct minimal cache state that MSAL expects.
    # MSAL stores data keyed by home_account_id, environment, realm, etc.
    home_account_id = f"fake-oid-{name}.fake-tid"
    environment = "login.microsoftonline.com"
    realm = "fake-tid"
    client_id = "test-client-id-000"

    cache_state = {
        "Account": {
            f"{home_account_id}-{environment}-{realm}": {
                "home_account_id": home_account_id,
                "environment": environment,
                "realm": realm,
                "local_account_id": f"fake-oid-{name}",
                "username": email,
                "authority_type": "MSSTS",
            }
        },
        "AccessToken": {
            f"{home_account_id}-{environment}-accesstoken-{client_id}-{realm}-mail.readwrite mail.send mailboxsettings.readwrite": {
                "home_account_id": home_account_id,
                "environment": environment,
                "credential_type": "AccessToken",
                "client_id": client_id,
                "realm": realm,
                "target": "Mail.ReadWrite Mail.Send MailboxSettings.ReadWrite",
                "cached_at": "0",
                "expires_on": "9999999999",
                "extended_expires_on": "9999999999",
                "secret": f"fake-access-token-{name}",
            }
        },
        "RefreshToken": {
            f"{home_account_id}-{environment}-refreshtoken-{client_id}--mail.readwrite mail.send mailboxsettings.readwrite": {
                "home_account_id": home_account_id,
                "environment": environment,
                "credential_type": "RefreshToken",
                "client_id": client_id,
                "target": "Mail.ReadWrite Mail.Send MailboxSettings.ReadWrite",
                "secret": f"fake-refresh-token-{name}",
            }
        },
        "IdToken": {},
        "AppMetadata": {},
    }

    cache.deserialize(json.dumps(cache_state))
    return cache.serialize()


@pytest.fixture
def tmp_config_dir(tmp_path):
    """Create a temporary ~/.outlook-mcp structure with fake Azure app config and MSAL caches."""
    accounts_dir = tmp_path / "accounts"
    accounts_dir.mkdir()

    # Fake Azure app registration
    azure_app = {
        "client_id": "test-client-id-000",
        "tenant_id": "fake-tid",
    }
    (tmp_path / "azure-app.json").write_text(json.dumps(azure_app))

    # Fake MSAL serialized token caches
    account_map = {
        "work": "work@example.com",
        "personal": "personal@outlook.com",
    }
    for name, email in account_map.items():
        cache_data = _build_fake_msal_cache(name, email)
        (accounts_dir / f"{name}.json").write_text(cache_data)

    # Config registry
    config = {
        "accounts": account_map,
        "default": "work",
    }
    (tmp_path / "config.json").write_text(json.dumps(config))

    return tmp_path
