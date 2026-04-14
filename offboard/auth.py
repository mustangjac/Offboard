"""
Authentication helpers for Microsoft Graph API.

Two flows are supported:
  - client  : Client credentials (app-only).  Requires AZURE_CLIENT_SECRET.
               Good for scheduled / unattended runs with a service principal.
  - device  : Device code flow (delegated, interactive).
               The user signs in via browser; no secret needed on the machine.
"""

import os
from typing import Optional

import msal
from dotenv import load_dotenv

load_dotenv()

# Scopes used for client-credentials (app-only) flow.
_APP_SCOPES = ["https://graph.microsoft.com/.default"]

# Delegated scopes requested in the device-code flow.
_DELEGATED_SCOPES = [
    "https://graph.microsoft.com/User.ReadWrite.All",
    "https://graph.microsoft.com/Group.ReadWrite.All",
    "https://graph.microsoft.com/Directory.ReadWrite.All",
    "https://graph.microsoft.com/MailboxSettings.ReadWrite",
    "https://graph.microsoft.com/UserAuthenticationMethod.ReadWrite.All",
]


def _authority(tenant_id: str) -> str:
    return f"https://login.microsoftonline.com/{tenant_id}"


def _require_env(*names: str) -> list[str]:
    """Return env var values; raise ValueError if any are missing."""
    values = []
    missing = []
    for name in names:
        value = os.getenv(name)
        if not value:
            missing.append(name)
        else:
            values.append(value)
    if missing:
        raise ValueError(
            f"Missing required environment variable(s): {', '.join(missing)}\n"
            "Copy .env.example to .env and fill in your Azure AD credentials."
        )
    return values


def get_token_client_credentials() -> str:
    """Acquire a token via client credentials (app-only, non-interactive)."""
    tenant_id, client_id, client_secret = _require_env(
        "AZURE_TENANT_ID", "AZURE_CLIENT_ID", "AZURE_CLIENT_SECRET"
    )

    app = msal.ConfidentialClientApplication(
        client_id,
        authority=_authority(tenant_id),
        client_credential=client_secret,
    )

    result = app.acquire_token_for_client(scopes=_APP_SCOPES)
    if "access_token" not in result:
        raise RuntimeError(
            "Failed to acquire token (client credentials): "
            + result.get("error_description", result.get("error", "unknown error"))
        )
    return result["access_token"]


def get_token_device_code(status_callback=None) -> str:
    """Acquire a token via the device code flow (interactive, delegated).

    Calls *status_callback* with the message the user must act on (e.g. to
    display it via Rich).  Falls back to printing if not provided.
    """
    tenant_id, client_id = _require_env("AZURE_TENANT_ID", "AZURE_CLIENT_ID")

    app = msal.PublicClientApplication(
        client_id,
        authority=_authority(tenant_id),
    )

    flow = app.initiate_device_flow(scopes=_DELEGATED_SCOPES)
    if "user_code" not in flow:
        raise RuntimeError(
            "Failed to initiate device flow: "
            + flow.get("error_description", flow.get("error", "unknown error"))
        )

    message: str = flow["message"]
    if status_callback:
        status_callback(message)
    else:
        print(message)

    result = app.acquire_token_by_device_flow(flow)
    if "access_token" not in result:
        raise RuntimeError(
            "Failed to acquire token (device code): "
            + result.get("error_description", result.get("error", "unknown error"))
        )
    return result["access_token"]
