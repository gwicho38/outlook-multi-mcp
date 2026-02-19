"""OAuth device code flow CLI for adding new Outlook accounts."""

import argparse
import json
import sys
from pathlib import Path

import httpx
import msal

SCOPES = ["Mail.ReadWrite", "Mail.Send", "MailboxSettings.ReadWrite"]

CONFIG_DIR = Path.home() / ".outlook-mcp"


def run_auth(argv: list[str]):
    parser = argparse.ArgumentParser(
        description="Authenticate an Outlook account via device code flow",
    )
    parser.add_argument(
        "--name",
        required=True,
        help="Label for this account (e.g., 'work', 'personal')",
    )
    parser.add_argument(
        "--config-dir",
        type=Path,
        default=None,
        help="Config directory (default: ~/.outlook-mcp)",
    )
    args = parser.parse_args(argv)

    config_dir = args.config_dir if args.config_dir is not None else CONFIG_DIR

    # Check for Azure app registration config
    azure_app_path = config_dir / "azure-app.json"
    if not azure_app_path.exists():
        print(
            f"Error: Azure app config not found at {azure_app_path}",
            file=sys.stderr,
        )
        print(
            "Create ~/.outlook-mcp/azure-app.json with your client_id and tenant_id.",
            file=sys.stderr,
        )
        sys.exit(1)

    # Create accounts directory if needed
    accounts_dir = config_dir / "accounts"
    accounts_dir.mkdir(parents=True, exist_ok=True)

    # Load Azure app config
    azure_config = json.loads(azure_app_path.read_text())
    client_id = azure_config["client_id"]
    tenant_id = azure_config.get("tenant_id", "common")

    # Create MSAL public client with serializable token cache
    cache = msal.SerializableTokenCache()
    authority = f"https://login.microsoftonline.com/{tenant_id}"
    app = msal.PublicClientApplication(
        client_id,
        authority=authority,
        token_cache=cache,
    )

    # Initiate device code flow
    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        print(
            f"Error: Failed to initiate device flow: {flow.get('error_description', 'unknown error')}",
            file=sys.stderr,
        )
        sys.exit(1)

    print(f"\nAuthenticating account: {args.name}")
    print(flow.get("message", ""))
    print(f"\nVisit: {flow.get('verification_uri', '')}")
    print(f"Enter code: {flow.get('user_code', '')}\n")

    # Block until user completes auth or flow expires
    result = app.acquire_token_by_device_flow(flow)
    if "access_token" not in result:
        print(
            f"Error: Authentication failed: {result.get('error_description', result.get('error', 'unknown error'))}",
            file=sys.stderr,
        )
        sys.exit(1)

    # Save serialized token cache
    cache_path = accounts_dir / f"{args.name}.json"
    cache_path.write_text(cache.serialize())
    print(f"Token cache saved to: {cache_path}")

    # Discover the authenticated email address via Microsoft Graph
    access_token = result["access_token"]
    response = httpx.get(
        "https://graph.microsoft.com/v1.0/me",
        headers={"Authorization": f"Bearer {access_token}"},
    )
    response.raise_for_status()
    me = response.json()
    email = me.get("mail") or me.get("userPrincipalName", "unknown")

    # Update config.json with account mapping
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
