"""
Individual offboarding task functions.

Each function accepts a GraphClient and a user ID (object ID or UPN) and
returns a TaskResult dict describing what happened.  Functions never raise —
all errors are caught and surfaced in the result so the caller can continue
running remaining tasks.
"""

import secrets
import string
from typing import TypedDict, Optional

from .graph_client import GraphClient, GraphError


# ---------------------------------------------------------------------------
# Result type
# ---------------------------------------------------------------------------

class TaskResult(TypedDict):
    task: str
    success: bool
    message: str
    details: Optional[dict]


def _ok(task: str, message: str, details: Optional[dict] = None) -> TaskResult:
    return {"task": task, "success": True, "message": message, "details": details}


def _fail(task: str, message: str, details: Optional[dict] = None) -> TaskResult:
    return {"task": task, "success": False, "message": message, "details": details}


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def generate_random_password(length: int = 32) -> str:
    """Generate a cryptographically random password that meets common AD policies."""
    upper = string.ascii_uppercase
    lower = string.ascii_lowercase
    digits = string.digits
    special = "!@#$%^&*()-_=+"

    # Guarantee at least one character from each required class.
    required = [
        secrets.choice(upper),
        secrets.choice(lower),
        secrets.choice(digits),
        secrets.choice(special),
    ]
    pool = upper + lower + digits + special
    rest = [secrets.choice(pool) for _ in range(length - len(required))]

    password_chars = required + rest
    secrets.SystemRandom().shuffle(password_chars)
    return "".join(password_chars)


# ---------------------------------------------------------------------------
# Task: Block sign-in
# ---------------------------------------------------------------------------

def block_signin(client: GraphClient, user_id: str) -> TaskResult:
    """Disable the user account so they cannot sign in."""
    task = "Block Sign-In"
    try:
        client.patch(f"/users/{user_id}", {"accountEnabled": False})
        return _ok(task, "Account disabled — sign-in blocked")
    except Exception as e:
        return _fail(task, str(e))


# ---------------------------------------------------------------------------
# Task: Reset password
# ---------------------------------------------------------------------------

def reset_password(client: GraphClient, user_id: str) -> TaskResult:
    """Set the account password to a strong random value."""
    task = "Reset Password"
    try:
        new_password = generate_random_password()
        client.patch(
            f"/users/{user_id}",
            {
                "passwordProfile": {
                    "password": new_password,
                    "forceChangePasswordNextSignIn": True,
                    "forceChangePasswordNextSignInWithMfa": False,
                }
            },
        )
        return _ok(task, "Password set to random value", {"password": new_password})
    except Exception as e:
        return _fail(task, str(e))


# ---------------------------------------------------------------------------
# Task: Revoke all active sessions / tokens
# ---------------------------------------------------------------------------

def revoke_sessions(client: GraphClient, user_id: str) -> TaskResult:
    """Invalidate all refresh tokens and active sessions for the user."""
    task = "Revoke Sessions"
    try:
        client.post(f"/users/{user_id}/revokeSignInSessions")
        return _ok(task, "All active sessions and tokens revoked")
    except Exception as e:
        return _fail(task, str(e))


# ---------------------------------------------------------------------------
# Task: Remove from all groups
# ---------------------------------------------------------------------------

def remove_groups(client: GraphClient, user_id: str) -> TaskResult:
    """Remove the user from all removable group memberships."""
    task = "Remove from Groups"
    try:
        memberships = client.get_all_pages(
            f"/users/{user_id}/memberOf",
            params={"$select": "id,displayName,groupTypes,membershipRule"},
        )

        removed: list[str] = []
        skipped: list[str] = []
        failed: list[dict] = []

        for obj in memberships:
            obj_type = obj.get("@odata.type", "")

            # Only process security / Microsoft 365 groups (not roles, etc.)
            if obj_type != "#microsoft.graph.group":
                skipped.append(f"{obj.get('displayName', obj.get('id', '?'))} (not a group)")
                continue

            display_name = obj.get("displayName", obj["id"])
            group_types = obj.get("groupTypes", [])

            # Dynamic groups manage membership automatically — skip them.
            if "DynamicMembership" in group_types:
                skipped.append(f"{display_name} (dynamic)")
                continue

            try:
                client.delete(f"/groups/{obj['id']}/members/{user_id}/$ref")
                removed.append(display_name)
            except GraphError as e:
                if e.status_code == 404:
                    # Already removed or not a direct member
                    skipped.append(f"{display_name} (not a direct member)")
                else:
                    failed.append({"group": display_name, "error": str(e)})
            except Exception as e:
                failed.append({"group": display_name, "error": str(e)})

        parts = [f"removed from {len(removed)}"]
        if skipped:
            parts.append(f"skipped {len(skipped)}")
        if failed:
            parts.append(f"failed {len(failed)}")

        return _ok(
            task,
            " | ".join(parts) + " group(s)",
            {"removed": removed, "skipped": skipped, "failed": failed},
        )
    except Exception as e:
        return _fail(task, str(e))


# ---------------------------------------------------------------------------
# Task: Remove all assigned licenses
# ---------------------------------------------------------------------------

def remove_licenses(client: GraphClient, user_id: str) -> TaskResult:
    """Remove all Microsoft 365 licenses from the user."""
    task = "Remove Licenses"
    try:
        details = client.get(f"/users/{user_id}/licenseDetails")
        licenses = details.get("value", [])

        if not licenses:
            return _ok(task, "No licenses assigned")

        sku_ids = [lic["skuId"] for lic in licenses]
        sku_names = [lic.get("skuPartNumber", lic["skuId"]) for lic in licenses]

        client.post(
            f"/users/{user_id}/assignLicense",
            {"removeLicenses": sku_ids, "addLicenses": []},
        )
        return _ok(
            task,
            f"Removed {len(sku_ids)} license(s): {', '.join(sku_names)}",
            {"removed_skus": sku_names},
        )
    except Exception as e:
        return _fail(task, str(e))


# ---------------------------------------------------------------------------
# Task: Set out-of-office auto-reply
# ---------------------------------------------------------------------------

DEFAULT_OOO_MESSAGE = (
    "This employee is no longer with the company. "
    "Please contact your manager or HR for assistance."
)


def set_out_of_office(
    client: GraphClient,
    user_id: str,
    message: Optional[str] = None,
) -> TaskResult:
    """Enable an automatic out-of-office reply on the user's mailbox."""
    task = "Set Out-of-Office"
    body = message or DEFAULT_OOO_MESSAGE
    html_body = f"<html><body><p>{body}</p></body></html>"

    try:
        client.patch(
            f"/users/{user_id}/mailboxSettings",
            {
                "automaticRepliesSetting": {
                    "status": "alwaysEnabled",
                    "internalReplyMessage": html_body,
                    "externalReplyMessage": html_body,
                }
            },
        )
        return _ok(task, "Auto-reply enabled on mailbox")
    except GraphError as e:
        if e.status_code in (400, 404) and "MailboxNotEnabledForRESTAPI" in str(e):
            return _fail(task, "Mailbox not found or not licensed for Exchange Online")
        return _fail(task, str(e))
    except Exception as e:
        return _fail(task, str(e))


# ---------------------------------------------------------------------------
# Task: Hide from Global Address List
# ---------------------------------------------------------------------------

def hide_from_gal(client: GraphClient, user_id: str) -> TaskResult:
    """Hide the user from the Exchange Global Address List."""
    task = "Hide from GAL"
    try:
        client.patch(f"/users/{user_id}", {"showInAddressList": False})
        return _ok(task, "User hidden from Global Address List")
    except Exception as e:
        return _fail(task, str(e))


# ---------------------------------------------------------------------------
# Task: Remove MFA / authentication methods
# ---------------------------------------------------------------------------

# Maps the odata type returned by the API to the REST sub-resource name.
_MFA_ENDPOINT_MAP = {
    "#microsoft.graph.phoneAuthenticationMethod": "phoneMethods",
    "#microsoft.graph.microsoftAuthenticatorAuthenticationMethod": "microsoftAuthenticatorMethods",
    "#microsoft.graph.fido2AuthenticationMethod": "fido2Methods",
    "#microsoft.graph.softwareOathAuthenticationMethod": "softwareOathMethods",
    "#microsoft.graph.temporaryAccessPassAuthenticationMethod": "temporaryAccessPassMethods",
    "#microsoft.graph.windowsHelloForBusinessAuthenticationMethod": "windowsHelloForBusinessMethods",
    "#microsoft.graph.emailAuthenticationMethod": "emailMethods",
}

# These cannot be deleted via the Graph API.
_NON_DELETABLE_METHODS = {
    "#microsoft.graph.passwordAuthenticationMethod",
}


def remove_mfa_methods(client: GraphClient, user_id: str) -> TaskResult:
    """Remove all removable MFA / strong authentication methods."""
    task = "Remove MFA Methods"
    try:
        response = client.get(f"/users/{user_id}/authentication/methods")
        methods = response.get("value", [])

        removed: list[str] = []
        skipped: list[str] = []
        failed: list[dict] = []

        for method in methods:
            odata_type = method.get("@odata.type", "")
            friendly = odata_type.split(".")[-1].replace("AuthenticationMethod", "")

            if odata_type in _NON_DELETABLE_METHODS:
                skipped.append(friendly)
                continue

            endpoint = _MFA_ENDPOINT_MAP.get(odata_type)
            if not endpoint:
                skipped.append(f"{friendly} (unsupported type)")
                continue

            try:
                client.delete(f"/users/{user_id}/authentication/{endpoint}/{method['id']}")
                removed.append(friendly)
            except GraphError as e:
                failed.append({"method": friendly, "error": str(e)})
            except Exception as e:
                failed.append({"method": friendly, "error": str(e)})

        parts = [f"removed {len(removed)}"]
        if skipped:
            parts.append(f"skipped {len(skipped)}")
        if failed:
            parts.append(f"failed {len(failed)}")

        return _ok(
            task,
            " | ".join(parts) + " method(s)",
            {"removed": removed, "skipped": skipped, "failed": failed},
        )
    except Exception as e:
        return _fail(task, str(e))


# ---------------------------------------------------------------------------
# Task: Remove manager relationship
# ---------------------------------------------------------------------------

def remove_manager(client: GraphClient, user_id: str) -> TaskResult:
    """Clear the user's manager field in the directory."""
    task = "Remove Manager"
    try:
        client.delete(f"/users/{user_id}/manager/$ref")
        return _ok(task, "Manager relationship removed")
    except GraphError as e:
        if e.status_code == 404:
            return _ok(task, "No manager was set")
        return _fail(task, str(e))
    except Exception as e:
        return _fail(task, str(e))


# ---------------------------------------------------------------------------
# Task: Prepend display name with "zzInactive - "
# ---------------------------------------------------------------------------

_INACTIVE_PREFIX = "zzInactive - "


def prepend_display_name(client: GraphClient, user_id: str) -> TaskResult:
    """Prefix the user's display name with 'zzInactive - ' for easy identification."""
    task = "Rename (zzInactive prefix)"
    try:
        user = client.get(f"/users/{user_id}", params={"$select": "displayName"})
        current_name: str = user.get("displayName", "")

        if current_name.startswith(_INACTIVE_PREFIX):
            return _ok(task, f"Already prefixed: {current_name}")

        new_name = f"{_INACTIVE_PREFIX}{current_name}"
        client.patch(f"/users/{user_id}", {"displayName": new_name})
        return _ok(task, f"Renamed to: {new_name}", {"display_name": new_name})
    except Exception as e:
        return _fail(task, str(e))


# ---------------------------------------------------------------------------
# Task: Convert mailbox to shared
# ---------------------------------------------------------------------------

def convert_to_shared_mailbox(client: GraphClient, user_id: str) -> TaskResult:
    """Convert the user's Exchange Online mailbox to a shared mailbox (Graph beta)."""
    task = "Convert to Shared Mailbox"
    try:
        client.post_beta(f"/users/{user_id}/convertToSharedMailbox")
        return _ok(task, "Mailbox converted to shared mailbox type")
    except GraphError as e:
        hint = ""
        if e.status_code == 400:
            hint = " — user may have no Exchange Online mailbox, or mailbox is already shared"
        elif e.status_code == 404:
            hint = " — user or mailbox not found; check Exchange Online licensing"
        return _fail(task, str(e) + hint)
    except Exception as e:
        return _fail(task, str(e))


# ---------------------------------------------------------------------------
# Task: Grant manager Full Access + Send As mailbox permissions
# ---------------------------------------------------------------------------

# Exchange mailbox permissions (Full Access / Send As) are Exchange Online ACEs.
# They are NOT present in Microsoft Graph API v1.0.  The beta endpoint paths below
# represent the best-available attempt.  If they return 4xx errors the task falls
# back to providing the exact Exchange Online PowerShell commands instead, so the
# IT worker always has a clear completion path regardless of tenant API coverage.

def grant_manager_mailbox_access(
    client: GraphClient,
    user_id: str,
    user_upn: str,
) -> TaskResult:
    """
    Look up the offboarded user's manager and grant them:
      - Full Access (read / manage the mailbox)
      - Send As   (send email appearing as the former employee)

    Falls back to providing Exchange Online PowerShell commands when the
    Graph API beta endpoints are unavailable in the tenant.
    """
    task = "Grant Manager Mailbox Access"

    # --- 1. Resolve manager ---
    try:
        manager = client.get(
            f"/users/{user_id}/manager",
            params={"$select": "id,displayName,userPrincipalName"},
        )
    except GraphError as e:
        if e.status_code == 404:
            return _fail(task, "No manager assigned to this user — skipping permission grant")
        return _fail(task, f"Could not retrieve manager: {e}")
    except Exception as e:
        return _fail(task, f"Could not retrieve manager: {e}")

    manager_id: str = manager["id"]
    manager_upn: str = manager.get("userPrincipalName", "")
    manager_name: str = manager.get("displayName", manager_upn)

    # --- 2. Build PowerShell fallback commands (always available in details) ---
    ps_commands: list[str] = [
        "# Run in Exchange Online PowerShell (requires ExchangeOnlineManagement module):",
        "# Install-Module -Name ExchangeOnlineManagement -Force",
        "# Connect-ExchangeOnline",
        f"# Add-MailboxPermission -Identity '{user_upn}' -User '{manager_upn}' "
        f"-AccessRights FullAccess -AutoMapping $true",
        f"# Add-RecipientPermission -Identity '{user_upn}' -Trustee '{manager_upn}' "
        f"-AccessRights SendAs -Confirm:$false",
    ]

    # --- 3. Attempt Graph API beta ---
    fa_ok = False
    sa_ok = False
    api_errors: list[str] = []

    try:
        client.post_beta(
            f"/users/{user_id}/mailboxPermissions",
            {
                "delegateId": manager_id,
                "accessRights": ["FullAccess"],
                "automapping": True,
            },
        )
        fa_ok = True
    except Exception as e:
        api_errors.append(f"FullAccess: {e}")

    try:
        client.post_beta(
            f"/users/{user_id}/recipientPermissions",
            {
                "trusteeId": manager_id,
                "accessRights": ["SendAs"],
            },
        )
        sa_ok = True
    except Exception as e:
        api_errors.append(f"SendAs: {e}")

    if fa_ok and sa_ok:
        return _ok(
            task,
            f"Granted FullAccess + SendAs to {manager_name} ({manager_upn})",
            {"manager": manager_name, "manager_upn": manager_upn},
        )

    # Graph API didn't support it — return helpful failure with PS commands.
    granted_parts = []
    if fa_ok:
        granted_parts.append("FullAccess")
    if sa_ok:
        granted_parts.append("SendAs")

    partial = f"Partial ({', '.join(granted_parts)} succeeded). " if granted_parts else ""
    return _fail(
        task,
        (
            f"{partial}Exchange ACL permissions for {manager_name} require "
            "Exchange Online PowerShell — see details for commands."
        ),
        {
            "manager": manager_name,
            "manager_upn": manager_upn,
            "api_errors": api_errors,
            "powershell_commands": ps_commands,
        },
    )


# ---------------------------------------------------------------------------
# Task: Update job title / department (mark as terminated)
# ---------------------------------------------------------------------------

def update_termination_attributes(
    client: GraphClient,
    user_id: str,
    department: Optional[str] = None,
    job_title: Optional[str] = None,
) -> TaskResult:
    """Optionally overwrite job title / department to mark termination."""
    task = "Update Attributes"
    payload: dict = {}
    if department is not None:
        payload["department"] = department
    if job_title is not None:
        payload["jobTitle"] = job_title

    if not payload:
        return _ok(task, "No attribute changes requested")

    try:
        client.patch(f"/users/{user_id}", payload)
        changes = ", ".join(f"{k}='{v}'" for k, v in payload.items())
        return _ok(task, f"Updated: {changes}")
    except Exception as e:
        return _fail(task, str(e))


# ---------------------------------------------------------------------------
# Orchestrator
# ---------------------------------------------------------------------------

def run_offboarding(
    client: GraphClient,
    user_id: str,
    *,
    user_upn: str = "",
    ooo_message: Optional[str] = None,
    skip_rename: bool = False,
    skip_groups: bool = False,
    skip_licenses: bool = False,
    skip_mfa: bool = False,
    skip_ooo: bool = False,
    skip_hide_gal: bool = False,
    skip_manager: bool = False,
    skip_convert_mailbox: bool = False,
    skip_manager_perms: bool = False,
    job_title: Optional[str] = None,
    department: Optional[str] = None,
    progress_callback=None,
) -> list[TaskResult]:
    """
    Run the full offboarding sequence and return a list of TaskResults.

    *progress_callback*, if provided, is called with the task name string
    before each task runs so the UI can show progress.

    Task execution order
    --------------------
    1. Block Sign-In          — immediate security
    2. Reset Password         — immediate security
    3. Revoke Sessions        — immediate security
    4. Rename (zzInactive)    — identification
    5. Hide from GAL          — directory cleanup
    6. Remove Manager         — directory cleanup
    7. Remove from Groups     — directory cleanup
    8. Convert to Shared      — mailbox (before license removal)
    9. Grant Manager Access   — mailbox
   10. Remove Licenses        — cost savings (after shared conversion)
   11. Remove MFA Methods     — cleanup
   12. Set Out-of-Office      — mailbox
   13. Update Attributes      — optional metadata update
    """

    def _run(name: str, fn) -> TaskResult:
        if progress_callback:
            progress_callback(name)
        return fn()

    results: list[TaskResult] = []

    # These three always run first — highest priority security actions.
    results.append(_run("Block Sign-In", lambda: block_signin(client, user_id)))
    results.append(_run("Reset Password", lambda: reset_password(client, user_id)))
    results.append(_run("Revoke Sessions", lambda: revoke_sessions(client, user_id)))

    if not skip_rename:
        results.append(_run("Rename (zzInactive prefix)", lambda: prepend_display_name(client, user_id)))
    if not skip_hide_gal:
        results.append(_run("Hide from GAL", lambda: hide_from_gal(client, user_id)))
    if not skip_manager:
        results.append(_run("Remove Manager", lambda: remove_manager(client, user_id)))
    if not skip_groups:
        results.append(_run("Remove from Groups", lambda: remove_groups(client, user_id)))
    if not skip_convert_mailbox:
        results.append(_run("Convert to Shared Mailbox", lambda: convert_to_shared_mailbox(client, user_id)))
    if not skip_manager_perms:
        results.append(
            _run(
                "Grant Manager Mailbox Access",
                lambda: grant_manager_mailbox_access(client, user_id, user_upn),
            )
        )
    if not skip_licenses:
        results.append(_run("Remove Licenses", lambda: remove_licenses(client, user_id)))
    if not skip_mfa:
        results.append(_run("Remove MFA Methods", lambda: remove_mfa_methods(client, user_id)))
    if not skip_ooo:
        results.append(
            _run(
                "Set Out-of-Office",
                lambda: set_out_of_office(client, user_id, ooo_message),
            )
        )
    if job_title is not None or department is not None:
        results.append(
            _run(
                "Update Attributes",
                lambda: update_termination_attributes(client, user_id, department, job_title),
            )
        )

    return results
