"""Silent-only auth layer used by the server and by non-interactive CLI commands.

Rules (spec §3.2, design ticket 07):

* only ``acquire_token_silent_with_error``; no interactive or device code flow here,
  no ``remove_account``, the shared refresh token is never deleted;
* one ``PublicClientApplication`` per (client, tenant) over the shared cache, because
  MSAL ignores ``authority`` in ``acquire_token_silent``;
* a failed tenant goes to the persistent negative cache and is not tried again until
  the next login or ``tenants refresh``;
* at most one silent call per tenant at a time (per-tenant lock).

Interactive login lives in ``login.py``, which this module never imports.
"""

from __future__ import annotations

import asyncio
import logging
import threading
import time
from collections.abc import Callable
from typing import Any, Protocol

import msal

from .config import Config, Paths
from .constants import (
    AUTHORITY_HOST,
    GRAPH_CLI_CLIENT_ID,
    GRAPH_DEFAULT_SCOPE,
    GUEST_TIER_A_SCOPES,
    TIER_A_SCOPES,
    TIER_B_SCOPES,
)
from .errors import LOGIN_REQUIRED, TRANSIENT, AuthError, structured_error
from .state import StateStore
from .tenants import Tenant, TenantRegistry
from .tokencache import build_token_cache

log = logging.getLogger(__name__)


class SilentApp(Protocol):
    """The part of msal.PublicClientApplication the silent layer may use."""

    def get_accounts(self, username: str | None = None) -> list[dict[str, Any]]: ...

    def acquire_token_silent_with_error(
        self, scopes: list[str], account: dict[str, Any] | None, **kwargs: Any
    ) -> dict[str, Any] | None: ...


AppFactory = Callable[[str, str, Any], SilentApp]


def default_app_factory(client_id: str, authority: str, cache: Any) -> SilentApp:
    return msal.PublicClientApplication(client_id, authority=authority, token_cache=cache)


class IdentityMismatchError(Exception):
    """The token cache does not contain the identity recorded at login."""


def home_account_id(identity: dict[str, Any]) -> str:
    return f"{identity['oid']}.{identity['home_tenant_id']}".lower()


def find_account(app: SilentApp, identity: dict[str, Any]) -> dict[str, Any] | None:
    wanted = home_account_id(identity)
    for account in app.get_accounts():
        if str(account.get("home_account_id", "")).lower() == wanted:
            return account
    return None


def client_for(config: Config, tenant: Tenant) -> str:
    names = tenant.names()
    for key, client_id in config.client_override.items():
        resolved = config.aliases.get(key, key).lower()
        if resolved in names:
            return client_id
    return config.effective_client_id


def is_dynamic_consent_client(client_id: str) -> bool:
    """Graph CLI has no preconfigured permissions: it needs explicit (dynamic) scopes.
    Every other client (our app registration) asks ``.default``."""
    return client_id.lower() == GRAPH_CLI_CLIENT_ID


def graph_scopes(client_id: str, *, is_home: bool, tier_b: bool = False) -> list[str]:
    """Graph scopes for login and silent with this client (spec §3.3).

    openid/profile/offline_access are added by MSAL itself (it rejects them in the list).
    """
    if not is_dynamic_consent_client(client_id):
        return [GRAPH_DEFAULT_SCOPE]
    if tier_b:
        return list(TIER_B_SCOPES)
    return list(TIER_A_SCOPES if is_home else GUEST_TIER_A_SCOPES)


# A cached access token keeps the scopes it was issued with (up to ~90 min, and the
# cache survives restarts). After an admin grants a new permission, Graph answers 403
# "missing scope" until the token is renewed: allow one forced silent refresh per tenant
# and interval to pick it up (see GraphClient.request).
SCOPE_REFRESH_INTERVAL_SECONDS = 600.0


class TokenProvider:
    def __init__(
        self,
        config: Config,
        paths: Paths,
        store: StateStore,
        registry: TenantRegistry,
        *,
        app_factory: AppFactory | None = None,
        cache: Any | None = None,
    ) -> None:
        self.config = config
        self.paths = paths
        self.store = store
        self.registry = registry
        self._factory = app_factory or default_app_factory
        self._cache = cache
        self._apps: dict[tuple[str, str], SilentApp] = {}
        self._apps_lock = threading.Lock()
        self._tenant_locks: dict[str, asyncio.Lock] = {}
        self._scope_refresh_at: dict[str, float] = {}
        self._clock: Callable[[], float] = time.monotonic

    # --- plumbing -----------------------------------------------------------

    @property
    def cache(self) -> Any:
        if self._cache is None:
            self._cache = build_token_cache(self.paths)
        return self._cache

    def client_id_for(self, tenant: Tenant) -> str:
        return client_for(self.config, tenant)

    def identity(self) -> dict[str, Any] | None:
        return self.store.load().get("identity")

    def app_for(self, tenant: Tenant, client_id: str | None = None) -> SilentApp:
        client_id = client_id or client_for(self.config, tenant)
        authority = f"{AUTHORITY_HOST}/{tenant.authority_id}"
        key = (client_id, authority.lower())
        with self._apps_lock:
            app = self._apps.get(key)
            if app is None:
                app = self._factory(client_id, authority, self.cache)
                self._apps[key] = app
            return app

    def _lock(self, tenant: Tenant) -> asyncio.Lock:
        lock = self._tenant_locks.get(tenant.key)
        if lock is None:
            lock = self._tenant_locks[tenant.key] = asyncio.Lock()
        return lock

    def _error(self, tenant: Tenant, result: dict | None, **kw: Any) -> dict[str, Any]:
        dynamic = is_dynamic_consent_client(client_for(self.config, tenant))
        return structured_error(
            result, tenant_label=tenant.label, is_home=tenant.is_home, dynamic_client=dynamic, **kw
        )

    # --- silent acquisition ------------------------------------------------

    def silent(
        self,
        tenant: Tenant,
        scopes: list[str] | None = None,
        *,
        ignore_negative_cache: bool = False,
        record: bool = True,
        force_refresh: bool = False,
    ) -> dict[str, Any]:
        """Exactly one silent attempt (or none, if negative-cached). Returns the MSAL result.

        Raises AuthError with a structured error on any failure.
        """
        client_id = client_for(self.config, tenant)
        scopes = scopes or graph_scopes(client_id, is_home=tenant.is_home)
        if not ignore_negative_cache:
            cached = self.store.negative_entry(tenant.key)
            if cached is not None:
                raise AuthError({**cached, "cached": True})

        identity = self.identity()
        if not identity:
            raise AuthError(
                self._error(
                    tenant,
                    {"error": "no_identity", "error_description": "Not logged in."},
                    classification=LOGIN_REQUIRED,
                )
                | {"command": "o365-mcp login"}
            )

        try:
            app = self.app_for(tenant, client_id)
            account = find_account(app, identity)
        except Exception as exc:  # authority discovery (network, unknown tenant)
            raise AuthError(
                self._error(
                    tenant,
                    {"error": "authority_error", "error_description": str(exc)},
                    classification=TRANSIENT,
                )
            ) from exc
        if account is None:
            err = self._error(
                tenant,
                {"error": "no_account", "error_description": "No account in the token cache."},
                classification=LOGIN_REQUIRED,
            )
            raise AuthError(err)

        try:
            result = app.acquire_token_silent_with_error(
                scopes, account=account, force_refresh=force_refresh
            )
        except Exception as exc:  # network errors from requests inside MSAL
            raise AuthError(
                self._error(
                    tenant,
                    {"error": "network_error", "error_description": str(exc)},
                    classification=TRANSIENT,
                )
            ) from exc

        if result and "access_token" in result:
            if record:
                self.store.clear_failure(tenant.key)
            return result

        if result is None:
            # No refresh token for this client (e.g. client_override needs its own login).
            result = {
                "error": "no_refresh_token",
                "error_description": "No refresh token for this client and tenant.",
            }
            err = self._error(tenant, result, classification=LOGIN_REQUIRED)
        else:
            err = self._error(tenant, result)
        if record and err["classification"] != TRANSIENT:
            self.store.record_failure(tenant.key, err)
        raise AuthError(err)

    async def silent_async(
        self, tenant: Tenant, scopes: list[str] | None = None, **kwargs: Any
    ) -> dict[str, Any]:
        async with self._lock(tenant):
            return await asyncio.to_thread(self.silent, tenant, scopes, **kwargs)

    async def token(self, tenant: Tenant, scopes: list[str] | None = None) -> str:
        """Access token for a tenant, silent only. Raises AuthError."""
        result = await self.silent_async(tenant, scopes)
        return result["access_token"]

    async def refresh_for_missing_scope(self, tenant: Tenant) -> str | None:
        """Graph said a scope is missing: renew the access token once (silent, from the
        refresh token) so a permission granted after the token was issued is included.

        At most once per tenant per ``SCOPE_REFRESH_INTERVAL_SECONDS``; returns the new
        access token, or None when not attempted or failed (the failure itself follows
        the normal silent rules, incl. the negative cache).
        """
        now = self._clock()
        last = self._scope_refresh_at.get(tenant.key)
        if last is not None and now - last < SCOPE_REFRESH_INTERVAL_SECONDS:
            return None
        self._scope_refresh_at[tenant.key] = now
        try:
            result = await self.silent_async(tenant, force_refresh=True)
        except AuthError:
            return None
        return result.get("access_token")

    def unauthorized(self, tenant: Tenant, www_authenticate: str | None) -> AuthError:
        """Graph returned 401. Not retried and not negative-cached (resource-specific)."""
        return AuthError(
            self._error(
                tenant,
                {
                    "error": "graph_unauthorized",
                    "error_description": (
                        "Graph rejected the access token (401)"
                        + (f": {www_authenticate}" if www_authenticate else "")
                    ),
                },
                classification=LOGIN_REQUIRED,
            )
        )


def cache_accounts(cache: Any) -> list[dict[str, Any]]:
    """Accounts in the token cache, read locally (constructing a PCA would hit the network)."""
    return list(cache.search(msal.TokenCache.CredentialType.ACCOUNT, query={}))


def check_identity(store: StateStore, cache: Any) -> str:
    """Offline identity check for server start.

    Returns ``"ok"``, ``"no_identity"`` (never logged in) or ``"logged_out"`` (empty
    cache). Raises IdentityMismatchError when the cache holds other accounts only.
    """
    identity = store.load().get("identity")
    if not identity:
        return "no_identity"
    accounts = cache_accounts(cache)
    if not accounts:
        return "logged_out"
    wanted = home_account_id(identity)
    if not any(str(a.get("home_account_id", "")).lower() == wanted for a in accounts):
        raise IdentityMismatchError(
            "The token cache does not contain the identity recorded in state.json "
            f"(oid {identity.get('oid')}). Use a separate --config for another identity "
            "or run `o365-mcp logout` and log in again."
        )
    return "ok"
