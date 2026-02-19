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
    """Manages multiple Outlook accounts and their authenticated HTTP clients."""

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

    def _acquire_token(self, name: str) -> str:
        """Acquire an access token for the named account via MSAL silent flow."""
        acct = self._accounts[name]

        # Load Azure app registration details
        azure_app = json.loads(self._azure_app_path.read_text())
        client_id = azure_app["client_id"]
        tenant_id = azure_app.get("tenant_id", "common")
        authority = f"https://login.microsoftonline.com/{tenant_id}"

        # Load the serialized MSAL token cache
        cache = msal.SerializableTokenCache()
        if acct.token_cache_path.exists():
            cache.deserialize(acct.token_cache_path.read_text())

        app = msal.PublicClientApplication(
            client_id=client_id,
            authority=authority,
            token_cache=cache,
        )

        # Find the cached account and attempt silent acquisition
        msal_accounts = app.get_accounts()
        if not msal_accounts:
            raise AccountNotFoundError(
                f"No cached MSAL sessions for '{name}'. Run outlook-auth to sign in."
            )

        result = app.acquire_token_silent(
            scopes=SCOPES,
            account=msal_accounts[0],
        )

        if not result or "access_token" not in result:
            error = (result or {}).get("error_description", "unknown error")
            raise ValueError(
                f"Silent token acquisition failed for '{name}': {error}"
            )

        # Persist any updated cache state
        if cache.has_state_changed:
            acct.token_cache_path.write_text(cache.serialize())

        return result["access_token"]

    def get_client(self, account: str | None = None) -> httpx.Client:
        """Return an authenticated httpx.Client for the given or active account."""
        name = self.resolve(account)
        if name in self._clients:
            return self._clients[name]

        token = self._acquire_token(name)
        client = httpx.Client(
            base_url=GRAPH_BASE,
            headers={"Authorization": f"Bearer {token}"},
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

    def add_account(self, name: str, email: str, token_cache: str):
        """Add or replace an account with its serialized MSAL token cache."""
        accounts_dir = self._config_dir / "accounts"
        accounts_dir.mkdir(exist_ok=True)
        cache_path = accounts_dir / f"{name}.json"
        cache_path.write_text(token_cache)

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
