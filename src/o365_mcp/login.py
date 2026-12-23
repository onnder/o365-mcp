"""``o365-mcp login``: exactly one interactive attempt, CLI only (spec §4).

The MCP server never imports this module. No loop, no fallback to another flow or
client in the same run. On failure the AADSTS details are printed and the exit code
is non-zero.
"""

from __future__ import annotations

import sys
from collections.abc import Callable
from typing import Any, Protocol, TextIO

import msal

from .auth import (
    cache_accounts,
    client_for,
    graph_scopes,
    home_account_id,
    is_dynamic_consent_client,
)
from .config import Config, Paths
from .constants import AUTHORITY_HOST
from .errors import TenantError, structured_error
from .state import StateStore, utcnow
from .tenants import TenantRegistry
from .tokencache import build_token_cache, is_legacy_cache

EXIT_OK = 0
EXIT_FAILED = 1
EXIT_PRECONDITION = 2
EXIT_IDENTITY = 3
EXIT_INTERRUPTED = 130


class InteractiveApp(Protocol):
    def acquire_token_interactive(self, scopes: list[str], **kwargs: Any) -> dict[str, Any]: ...

    def initiate_device_flow(self, scopes: list[str], **kwargs: Any) -> dict[str, Any]: ...

    def acquire_token_by_device_flow(
        self, flow: dict[str, Any], **kwargs: Any
    ) -> dict[str, Any]: ...


InteractiveFactory = Callable[[str, str, Any], InteractiveApp]


def default_interactive_factory(client_id: str, authority: str, cache: Any) -> InteractiveApp:
    return msal.PublicClientApplication(client_id, authority=authority, token_cache=cache)


def print_error(
    result: dict[str, Any],
    *,
    tenant_label: str,
    is_home: bool,
    err: TextIO,
    dynamic_client: bool = False,
) -> None:
    info = structured_error(
        result,
        tenant_label=tenant_label,
        is_home=is_home,
        dynamic_client=dynamic_client,
        interactive=True,
    )
    print("Login failed (no retry).", file=err)
    for key in (
        "error",
        "error_codes",
        "message",
        "correlation_id",
        "trace_id",
        "timestamp",
        "classification",
        "hint",
    ):
        if info.get(key) not in (None, [], ""):
            print(f"  {key}: {info[key]}", file=err)


def run_login(
    config: Config,
    paths: Paths,
    *,
    tenant: str | None = None,
    device_code: bool = False,
    tier_b: bool = False,
    app_factory: InteractiveFactory | None = None,
    out: TextIO | None = None,
    err: TextIO | None = None,
) -> tuple[int, dict[str, Any] | None]:
    """One interactive login. Returns (exit code, identity or None)."""
    out_: TextIO = out or sys.stdout
    err_: TextIO = err or sys.stderr
    factory = app_factory or default_interactive_factory
    store = StateStore(paths)

    if is_legacy_cache(paths):
        print(
            f"Found a token cache not created by this version: {paths.token_cache}\n"
            "It is left untouched. Move or delete it yourself, then run login again.",
            file=err_,
        )
        return EXIT_PRECONDITION, None

    data = store.load()
    identity = data.get("identity")
    registry = TenantRegistry(config, store)

    target = None
    if tenant:
        if not identity:
            print("Log in to the home tenant first: o365-mcp login", file=err_)
            return EXIT_PRECONDITION, None
        try:
            target = registry.resolve(tenant, data)
        except TenantError as exc:
            print(f"{exc.error.get('message')} Known: {exc.error.get('known')}", file=err_)
            return EXIT_PRECONDITION, None
        authority_id = target.authority_id
        client_id = client_for(config, target)
        label, is_home = target.label, target.is_home
    else:
        authority_id = identity["home_tenant_id"] if identity else "organizations"
        client_id = config.effective_client_id
        label, is_home = "home", True

    for warning in config.warnings:
        print(f"warning: {warning}", file=err_)

    if not store.exists():
        store.update(lambda d: None)  # create state.json first: marks the cache as ours
    cache = build_token_cache(paths)
    app = factory(client_id, f"{AUTHORITY_HOST}/{authority_id}", cache)
    # Scopes follow the client really used for this tenant (client_override included):
    # our app asks .default, Graph CLI asks Tier A (guest: without mail/calendar/people).
    scopes = graph_scopes(client_id, is_home=is_home, tier_b=tier_b)
    dynamic = is_dynamic_consent_client(client_id)

    # ---- the single interactive attempt ----
    try:
        if device_code:
            flow = app.initiate_device_flow(scopes=scopes)
            if "user_code" not in flow:
                print_error(
                    flow, tenant_label=label, is_home=is_home, err=err_, dynamic_client=dynamic
                )
                return EXIT_FAILED, None
            print(flow["message"], file=out_, flush=True)
            try:
                result = app.acquire_token_by_device_flow(flow)
            except KeyboardInterrupt:
                flow["expires_at"] = 0
                return EXIT_INTERRUPTED, None
        else:
            print("Opening the browser for one sign-in attempt…", file=out_, flush=True)
            kwargs: dict[str, Any] = {"prompt": "select_account"}
            if identity and identity.get("upn"):
                kwargs["login_hint"] = identity["upn"]
            result = app.acquire_token_interactive(scopes, **kwargs)
    except KeyboardInterrupt:
        return EXIT_INTERRUPTED, None
    except Exception as exc:  # browser or network problem: report, never retry
        print_error(
            {"error": type(exc).__name__, "error_description": str(exc)},
            tenant_label=label,
            is_home=is_home,
            err=err_,
            dynamic_client=dynamic,
        )
        return EXIT_FAILED, None

    if not result or "access_token" not in result:
        print_error(
            result or {}, tenant_label=label, is_home=is_home, err=err_, dynamic_client=dynamic
        )
        return EXIT_FAILED, None

    # ---- identity ----
    claims = result.get("id_token_claims") or {}
    if tenant:
        # Guest login: the ID token describes the guest object; the account in the
        # cache (client_info) must still be the recorded home identity.
        assert identity is not None and target is not None
        wanted = home_account_id(identity)
        username = str(claims.get("preferred_username") or "").lower()
        recorded = str(identity.get("upn") or "").lower()
        if (username and recorded and username != recorded) or not any(
            str(a.get("home_account_id", "")).lower() == wanted for a in cache_accounts(cache)
        ):
            print("Signed in with a different account than the recorded identity.", file=err_)
            return EXIT_IDENTITY, None
        # Only this tenant's negative entry is cleared; the epoch (and with it every other
        # tenant's negative cache and the discovery state) stays as it is.
        store.clear_failure(target.key)
        print(f"Signed in as {identity.get('upn')} ({label}, client {client_id}).", file=out_)
        return EXIT_OK, identity
    else:
        new_identity = {
            "oid": claims.get("oid"),
            "home_tenant_id": claims.get("tid"),
            "upn": claims.get("preferred_username"),
            "client_id": client_id,
            "logged_in_at": utcnow(),
        }
        if not new_identity["oid"] or not new_identity["home_tenant_id"]:
            print("The ID token has no oid/tid claims; identity not recorded.", file=err_)
            return EXIT_FAILED, None
        if identity and (
            identity.get("oid") != new_identity["oid"]
            or identity.get("home_tenant_id") != new_identity["home_tenant_id"]
        ):
            print(
                "This config belongs to another identity. Use a separate --config for a "
                "second identity, or `o365-mcp logout` first.",
                file=err_,
            )
            return EXIT_IDENTITY, None

    store.record_login(new_identity)
    final = store.load().get("identity")
    print(f"Signed in as {final.get('upn') if final else '?'} ({label}).", file=out_)
    return EXIT_OK, final
