"""Microsoft Graph authentication via MSAL device code flow."""

import os
import sys
import json
import atexit
import asyncio
from pathlib import Path

import msal
import httpx

GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"
SCOPES = ["Calendars.ReadWrite", "Tasks.ReadWrite"]
CACHE_DIR = Path.home() / ".cache" / "mcp-outlook-calendar"
CACHE_FILE = CACHE_DIR / "token_cache.bin"


def _load_cache() -> msal.SerializableTokenCache:
    cache = msal.SerializableTokenCache()
    if CACHE_FILE.exists():
        cache.deserialize(CACHE_FILE.read_text())
    return cache


def _save_cache(cache: msal.SerializableTokenCache) -> None:
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    CACHE_FILE.write_text(cache.serialize())


def _get_app(cache: msal.SerializableTokenCache) -> msal.PublicClientApplication:
    client_id = os.environ.get("OUTLOOK_CLIENT_ID")
    if not client_id:
        print(
            "ERROR: OUTLOOK_CLIENT_ID environment variable not set.",
            file=sys.stderr,
        )
        sys.exit(1)

    tenant_id = os.environ.get("OUTLOOK_TENANT_ID", "common")
    authority = f"https://login.microsoftonline.com/{tenant_id}"

    return msal.PublicClientApplication(
        client_id=client_id,
        authority=authority,
        token_cache=cache,
        allow_broker=False,
    )


def _device_flow_auth(app: msal.PublicClientApplication) -> dict:
    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        msg = f"Failed to initiate device flow: {flow.get('error_description', flow)}"
        raise RuntimeError(msg)

    print(
        f"\nTo sign in, open {flow['verification_uri']} "
        f"and enter the code: {flow['user_code']}\n",
        file=sys.stderr,
    )

    result = app.acquire_token_by_device_flow(flow)
    if "access_token" not in result:
        msg = f"Authentication failed: {result.get('error_description', result)}"
        raise RuntimeError(msg)

    return result


def _acquire_token(app: msal.PublicClientApplication) -> dict:
    # Try silent first
    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(SCOPES, account=accounts[0])
        if result and "access_token" in result:
            return result

    # Fall back to device flow
    return _device_flow_auth(app)


def _create_client(token: str) -> httpx.AsyncClient:
    return httpx.AsyncClient(
        base_url=GRAPH_BASE_URL,
        headers={
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json",
        },
        timeout=httpx.Timeout(30.0),
    )


async def get_graph_client() -> httpx.AsyncClient | None:
    """Return an authenticated httpx.AsyncClient for Microsoft Graph API.

    On first run, prompts the user via stderr to complete device code flow.
    On subsequent runs, uses cached token. Returns None on auth failure.
    """
    cache = _load_cache()
    app = _get_app(cache)

    # Register save hook on new token acquisition
    atexit.register(_save_cache, cache)

    try:
        token_result = _acquire_token(app)
        _save_cache(cache)
    except RuntimeError as e:
        print(f"AUTH ERROR: {e}", file=sys.stderr)
        return None

    return _create_client(token_result["access_token"])
