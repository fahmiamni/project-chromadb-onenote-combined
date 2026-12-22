#!/usr/bin/env python3
"""Authentication for Microsoft Graph (OneNote): MSAL device flow + token cache.

Self-contained — no external MCP server required. Needs AZURE_CLIENT_ID from
an Azure app registration (one-time setup, see README "Authentication").

Run directly to (re-)authenticate interactively:

    python src\\auth.py
"""

import json
import os
import sys
import time
from pathlib import Path

import httpx
from dotenv import load_dotenv
from msal import PublicClientApplication

REPO_ROOT = Path(__file__).resolve().parent.parent
load_dotenv(REPO_ROOT / ".env")

SCOPES = [
    "https://graph.microsoft.com/Notes.Read",
    "https://graph.microsoft.com/Notes.ReadWrite",
    "https://graph.microsoft.com/User.Read",
]
# Same cache file the OneNote MCP server used, so existing logins carry over.
TOKEN_CACHE_FILE = Path.home() / ".onenote_mcp_tokens.json"

access_token: str | None = None
refresh_token: str | None = None
token_expires_at: float | None = None
_msal_app: PublicClientApplication | None = None


class AuthError(Exception):
    """Raised when AZURE_CLIENT_ID is missing."""


def get_client_id() -> str:
    client_id = os.getenv("AZURE_CLIENT_ID")
    if not client_id:
        raise AuthError(
            "AZURE_CLIENT_ID is not set.\n"
            "Register an Azure app (see README 'Authentication'), then put its\n"
            "Application (client) ID in .env:\n"
            "  AZURE_CLIENT_ID=00000000-0000-0000-0000-000000000000"
        )
    return client_id


def save_tokens(access_tok: str, refresh_tok: str | None = None, expires_in: int = 3600) -> None:
    """Persist tokens to disk so later runs skip the interactive login."""
    global access_token, refresh_token, token_expires_at
    access_token = access_tok
    if refresh_tok:
        refresh_token = refresh_tok
    token_expires_at = time.time() + expires_in - 300  # 5 min buffer
    try:
        with open(TOKEN_CACHE_FILE, "w") as f:
            json.dump(
                {
                    "access_token": access_token,
                    "refresh_token": refresh_token,
                    "expires_at": token_expires_at,
                },
                f,
            )
        TOKEN_CACHE_FILE.chmod(0o600)
    except Exception as e:
        print(f"  ! Could not save token cache: {e}")


def load_tokens() -> bool:
    """Load cached tokens from disk. Returns True if they are still valid."""
    global access_token, refresh_token, token_expires_at
    try:
        if not TOKEN_CACHE_FILE.exists():
            return False
        with open(TOKEN_CACHE_FILE, "r") as f:
            token_data = json.load(f)
        access_token = token_data.get("access_token")
        refresh_token = token_data.get("refresh_token")
        token_expires_at = token_data.get("expires_at")
        return bool(token_expires_at and time.time() < token_expires_at)
    except Exception:
        return False


def _init_msal_app() -> PublicClientApplication:
    return PublicClientApplication(
        client_id=get_client_id(),
        authority="https://login.microsoftonline.com/common",
    )


async def _manual_refresh() -> bool:
    """Refresh the access token with the cached refresh token."""
    if not refresh_token:
        return False
    try:
        async with httpx.AsyncClient(timeout=30) as client:
            r = await client.post(
                "https://login.microsoftonline.com/common/oauth2/v2.0/token",
                data={
                    "grant_type": "refresh_token",
                    "refresh_token": refresh_token,
                    "client_id": get_client_id(),
                    "scope": " ".join(SCOPES + ["offline_access"]),
                },
            )
        if r.status_code != 200:
            return False
        data = r.json()
        save_tokens(
            data["access_token"],
            data.get("refresh_token", refresh_token),
            data.get("expires_in", 3600),
        )
        return True
    except Exception:
        return False


async def _refresh() -> bool:
    """Try MSAL silent acquisition first, then a manual refresh-token request."""
    global _msal_app
    if not _msal_app:
        _msal_app = _init_msal_app()
    try:
        accounts = _msal_app.get_accounts()
        if accounts:
            result = _msal_app.acquire_token_silent(SCOPES, account=accounts[0])
            if result and "access_token" in result:
                save_tokens(
                    result["access_token"],
                    result.get("refresh_token", refresh_token),
                    result.get("expires_in", 3600),
                )
                return True
    except Exception:
        pass
    return await _manual_refresh()


async def get_valid_token(force_refresh: bool = False) -> str | None:
    """Return a valid access token from cache/refresh, or None if unavailable.

    force_refresh=True skips the cached token (used when Graph replies 401)."""
    if not access_token:
        load_tokens()
    if (
        not force_refresh
        and access_token
        and token_expires_at
        and time.time() < token_expires_at
    ):
        return access_token
    if await _refresh():
        return access_token
    return None


def authenticate() -> None:
    """Interactive device-code login; caches tokens for future runs."""
    global _msal_app
    _msal_app = _init_msal_app()
    flow = _msal_app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        sys.exit(
            f"Could not start device login: {flow.get('error_description', 'unknown error')}"
        )
    print("Sign in to Microsoft:")
    print(f"  1. Open {flow['verification_uri']}")
    print(f"  2. Enter code: {flow['user_code']}")
    result = _msal_app.acquire_token_by_device_flow(flow)
    if "access_token" in result:
        save_tokens(
            result["access_token"],
            result.get("refresh_token"),
            result.get("expires_in", 3600),
        )
        print(f"Authenticated. Tokens cached to {TOKEN_CACHE_FILE}.")
    else:
        sys.exit(f"Authentication failed: {result.get('error_description', 'unknown error')}")


if __name__ == "__main__":
    try:
        authenticate()
    except AuthError as e:
        sys.exit(str(e))
