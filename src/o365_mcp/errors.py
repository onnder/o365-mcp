"""Structured errors and AADSTS classification (spec §3.2).

Classification follows the AADSTS table of the design research: who has to act and
whether a new attempt can help. Nothing here retries.
"""

from __future__ import annotations

from typing import Any

from .state import utcnow

# Classifications from spec §3.2 plus two technical ones.
ADMIN_GUEST = "admin_guest_tenant"
ADMIN_HOME = "admin_home_tenant"
LOGIN_REQUIRED = "login_required"
CONSENT_REQUIRED = "consent_required"
CONFIG_ERROR = "config_error"  # our configuration or code (client ID, scopes, tenant)
TRANSIENT = "transient"  # network or temporarily_unavailable; not negative-cached
SERVICE_UNAVAILABLE_FOR_GUEST = "service_unavailable_for_guest"
UNKNOWN_TENANT = "unknown_tenant"
GRAPH_ERROR = "graph_error"
# Graph 403 because the token lacks a permission (often admin-only, e.g. channel messages
# with a client that has no ChannelMessage.* consent). Not negative-cached: the token is
# fine for everything else.
SCOPE_UNAVAILABLE = "scope_unavailable"
SCOPE_UNAVAILABLE_HINT = (
    "The access token lacks a permission this API needs (usually an admin-only scope). "
    "Only an admin of this tenant can grant it; do not retry or log in again. "
    "Other data in this tenant (e.g. chats, files) stays readable."
)

# The admin of the tenant the request went to (guest or home, decided at runtime).
_ADMIN_OF_TARGET = {
    16000,
    50020,
    50034,
    50057,
    50097,
    50105,
    53000,
    53001,
    53002,
    53003,
    53004,
    90072,
    500011,
    500014,
    500213,
    530032,
    530036,
    7000112,
}
# Always the admin of the home tenant of the identity.
_ADMIN_HOME = {500212, 500021, 53011, 50053}
_CONSENT = {65001, 65004, 90094, 90095}
_LOGIN = {50058, 50074, 50076, 50078, 50079, 50126, 50133, 50173, 70043, 700082, 70044}
# After an interactive attempt these mean "user consent is not allowed here": the
# "Need admin approval" page, or the user leaving it ("Return to the application
# without granting consent" ends as access_denied without AADSTS codes).
_INTERACTIVE_ADMIN_CONSENT = {65001, 65004, 90094, 90095}
_CONFIG = {50011, 50196, 65005, 70011, 90002, 7000218}


def classify(error_codes: list[int], error: str | None, *, is_home: bool) -> str:
    codes = set(error_codes)
    if codes & _ADMIN_HOME:
        return ADMIN_HOME
    if codes & _CONSENT:
        return CONSENT_REQUIRED
    if codes & _ADMIN_OF_TARGET:
        return ADMIN_HOME if is_home else ADMIN_GUEST
    if 700016 in codes:
        # App not found in the tenant: in the home tenant it is our client ID,
        # in a guest tenant the app was never consented there.
        return CONFIG_ERROR if is_home else ADMIN_GUEST
    if codes & _CONFIG:
        return CONFIG_ERROR
    if codes & _LOGIN:
        return LOGIN_REQUIRED
    if error == "temporarily_unavailable":
        return TRANSIENT
    if error in ("interaction_required", "invalid_grant", "login_required"):
        return LOGIN_REQUIRED
    if error == "consent_required":
        return CONSENT_REQUIRED
    return LOGIN_REQUIRED


def command_for(
    classification: str, tenant_label: str, *, is_home: bool, dynamic_client: bool = False
) -> str | None:
    tenant_arg = "" if is_home else f" --tenant {tenant_label}"
    if classification == LOGIN_REQUIRED:
        return f"o365-mcp login{tenant_arg}"
    if classification == CONSENT_REQUIRED:
        # Own app in a guest tenant asks .default incl. admin-only permissions, so an
        # interactive login would most likely end in "need admin approval": the admin
        # decides first. A dynamic-consent client (Graph CLI) asks user-consentable scopes.
        return f"o365-mcp login{tenant_arg}" if is_home or dynamic_client else None
    if classification in (ADMIN_GUEST, ADMIN_HOME):
        return "o365-mcp tenants refresh"  # after the admin fixed it
    return None


_HINTS = {
    LOGIN_REQUIRED: "One interactive login is needed; the user runs the command.",
    CONSENT_REQUIRED: (
        "Consent for this app is missing in this tenant. In a guest tenant ask its admin for "
        "admin consent; `o365-mcp login --tenant <tenant>` helps only if users may consent to "
        "every requested permission. AADSTS90094/90095 always need the admin."
    ),
    ADMIN_GUEST: (
        "Only the admin of this guest tenant can fix it. Give them correlation_id and timestamp."
    ),
    ADMIN_HOME: "Only the admin of the home tenant can fix it.",
    CONFIG_ERROR: "Check client_id and tenant in config.toml.",
    TRANSIENT: "Temporary failure; a later call may succeed.",
}


ADMIN_CONSENT_HINT = (
    "Admin consent is required in this tenant (user consent is not allowed for this client). "
    "Ask the tenant admin to grant consent; do not repeat the login."
)


def first_line(text: str | None) -> str | None:
    if not text:
        return None
    return text.strip().splitlines()[0][:500]


def structured_error(
    result: dict[str, Any] | None,
    *,
    tenant_label: str,
    is_home: bool,
    classification: str | None = None,
    dynamic_client: bool = False,
    interactive: bool = False,
) -> dict[str, Any]:
    """Build the structured error from an MSAL error dict (or None).

    ``interactive``: the error ended an interactive login. Consent errors and
    ``access_denied`` there mean the admin of the target tenant has to act.
    """
    result = result or {}
    codes = [int(c) for c in result.get("error_codes", []) if str(c).isdigit()]
    err = result.get("error")
    cls = classification or classify(codes, err, is_home=is_home)
    if (
        interactive
        and classification is None
        and (err == "access_denied" or set(codes) & _INTERACTIVE_ADMIN_CONSENT)
    ):
        cls = ADMIN_HOME if is_home else ADMIN_GUEST
        return {
            "tenant": tenant_label,
            "classification": cls,
            "error": err,
            "error_codes": codes,
            "message": first_line(result.get("error_description")) or ADMIN_CONSENT_HINT,
            "correlation_id": result.get("correlation_id"),
            "trace_id": result.get("trace_id"),
            "timestamp": result.get("timestamp") or utcnow(),
            "command": None,
            "hint": ADMIN_CONSENT_HINT,
        }
    return {
        "tenant": tenant_label,
        "classification": cls,
        "error": err,
        "error_codes": codes,
        "message": first_line(result.get("error_description")) or _HINTS.get(cls),
        "correlation_id": result.get("correlation_id"),
        "trace_id": result.get("trace_id"),
        "timestamp": result.get("timestamp") or utcnow(),
        "command": command_for(cls, tenant_label, is_home=is_home, dynamic_client=dynamic_client),
        "hint": _HINTS.get(cls),
    }


class TenantError(Exception):
    """A tenant-scoped failure carrying a structured error."""

    def __init__(self, error: dict[str, Any]) -> None:
        super().__init__(error.get("message") or error.get("classification"))
        self.error = error


class AuthError(TenantError):
    """Token for a tenant is not available (silent failed, negative cache, no login)."""
