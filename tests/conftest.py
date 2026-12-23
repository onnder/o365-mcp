"""Shared fakes. No test touches the network or a real tenant: MSAL is replaced by fakes,
HTTP by respx / httpx.MockTransport. All IDs and domains are fictitious."""

from __future__ import annotations

import base64
import json
import socket
import time
from pathlib import Path
from typing import Any

import msal
import pytest

from o365_mcp.config import Config, Paths, parse_config
from o365_mcp.errors import AuthError, structured_error
from o365_mcp.state import StateStore
from o365_mcp.tenants import Tenant

HOME_TID = "11111111-1111-1111-1111-111111111111"
GUEST_TID = "22222222-2222-2222-2222-222222222222"
OTHER_TID = "33333333-3333-3333-3333-333333333333"
OID = "aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa"
CLIENT = "cccccccc-cccc-cccc-cccc-cccccccccccc"
OVERRIDE_CLIENT = "dddddddd-dddd-dddd-dddd-dddddddddddd"
UPN = "adele@contoso.com"
HOME_DOMAIN = "contoso.com"
GUEST_DOMAIN = "fabrikam.com"

IDENTITY = {
    "oid": OID,
    "home_tenant_id": HOME_TID,
    "upn": UPN,
    "client_id": CLIENT,
    "logged_in_at": "2026-01-01T00:00:00Z",
}
ARM_TENANTS = [
    {
        "tenantId": HOME_TID,
        "displayName": "Contoso",
        "defaultDomain": HOME_DOMAIN,
        "domains": [HOME_DOMAIN, "contoso.onmicrosoft.com"],
        "tenantCategory": "Home",
    },
    {
        "tenantId": GUEST_TID,
        "displayName": "Fabrikam",
        "defaultDomain": GUEST_DOMAIN,
        "domains": [GUEST_DOMAIN],
        "tenantCategory": "Home",
    },
]

HOME = Tenant(tenant_id=HOME_TID, domain=HOME_DOMAIN, name="Contoso", is_home=True)
GUEST = Tenant(tenant_id=GUEST_TID, domain=GUEST_DOMAIN, name="Fabrikam")


class ForbiddenCall(AssertionError):
    pass


class FakeApp:
    """Stands in for msal.PublicClientApplication and records every call."""

    def __init__(
        self,
        client_id: str,
        authority: str,
        cache: Any,
        *,
        world: FakeWorld,
    ) -> None:
        self.client_id = client_id
        self.authority = authority
        self.cache = cache
        self.world = world
        world.apps.append(self)

    @property
    def tenant(self) -> str:
        return self.authority.rsplit("/", 1)[-1]

    def _record(self, name: str, **kw: Any) -> None:
        self.world.calls.append((name, self.tenant, self.client_id, kw))

    # silent side
    def get_accounts(self, username: str | None = None) -> list[dict[str, Any]]:
        self._record("get_accounts")
        if not self.world.logged_in:
            return []
        return [{"home_account_id": self.world.home_account_id, "username": UPN}]

    def acquire_token_silent_with_error(
        self, scopes: list[str], account: dict[str, Any] | None, **kw: Any
    ) -> dict[str, Any] | None:
        self._record("silent", scopes=scopes, **kw)
        result: Any = self.world.silent.get(self.tenant, self.world.silent_default)
        if callable(result):
            result = result(self, scopes)
        return result

    # interactive side (only login.py may use these)
    def acquire_token_interactive(self, scopes: list[str], **kw: Any) -> dict[str, Any]:
        self._record("interactive", scopes=scopes, **kw)
        if self.world.strict:
            raise ForbiddenCall("interactive flow in server code")
        result = self.world.interactive
        if isinstance(result, BaseException):
            raise result
        return result

    def initiate_device_flow(self, scopes: list[str], **kw: Any) -> dict[str, Any]:
        self._record("initiate_device_flow", scopes=scopes)
        if self.world.strict:
            raise ForbiddenCall("device flow in server code")
        return self.world.device_flow

    def acquire_token_by_device_flow(self, flow: dict[str, Any], **kw: Any) -> dict[str, Any]:
        self._record("acquire_token_by_device_flow")
        if self.world.strict:
            raise ForbiddenCall("device flow in server code")
        return self.world.interactive  # type: ignore[return-value]

    def remove_account(self, account: dict[str, Any]) -> None:
        self._record("remove_account")
        raise ForbiddenCall("remove_account must never be called")


def ok_result(tenant: str = HOME_TID) -> dict[str, Any]:
    return {
        "access_token": f"at-{tenant}",
        "token_type": "Bearer",
        "expires_in": 3600,
        "token_source": "identity_provider",
    }


def err_result(code: int, error: str = "invalid_grant") -> dict[str, Any]:
    return {
        "error": error,
        "error_codes": [code],
        "error_description": f"AADSTS{code}: something happened.\nTrace ID: x",
        "correlation_id": "corr-1",
        "trace_id": "trace-1",
        "timestamp": "2026-01-01 00:00:00Z",
    }


class FakeWorld:
    def __init__(self) -> None:
        self.apps: list[FakeApp] = []
        self.calls: list[tuple[str, str, str, dict[str, Any]]] = []
        self.logged_in = True
        self.home_account_id = f"{OID}.{HOME_TID}"
        self.silent: dict[str, Any] = {}
        self.silent_default: Any = None
        self.interactive: Any = {}
        self.device_flow: dict[str, Any] = {}
        self.strict = True

    def factory(self, client_id: str, authority: str, cache: Any) -> FakeApp:
        return FakeApp(client_id, authority, cache, world=self)

    def names(self) -> list[str]:
        return [c[0] for c in self.calls]

    def count(self, name: str, tenant: str | None = None) -> int:
        return sum(1 for c in self.calls if c[0] == name and (tenant is None or c[1] == tenant))


@pytest.fixture
def world() -> FakeWorld:
    w = FakeWorld()
    w.silent_default = lambda app, scopes: ok_result(app.tenant)
    return w


@pytest.fixture
def paths(tmp_path: Path) -> Paths:
    return Paths(tmp_path / "cfg" / "config.toml")


@pytest.fixture
def store(paths: Paths) -> StateStore:
    return StateStore(paths)


def logged_in_state(store: StateStore, *, discovered: bool = True) -> None:
    def apply(data: dict[str, Any]) -> None:
        data["identity"] = dict(IDENTITY)
        data["login_epoch"] = 1
        if discovered:
            data["discovery"] = {"status": "ok", "epoch": 1, "tenants": ARM_TENANTS}

    store.update(apply)


def make_config(**tenants: Any) -> Config:
    data: dict[str, Any] = {"client_id": CLIENT}
    if tenants:
        data["tenants"] = tenants
    return parse_config(data)


class FakeTokens:
    """Token source for Graph client tests."""

    def __init__(self) -> None:
        self.requested: list[str] = []
        self.fail: dict[str, AuthError] = {}

    async def token(self, tenant: Tenant, scopes: list[str] | None = None) -> str:
        self.requested.append(tenant.key)
        if tenant.key in self.fail:
            raise self.fail[tenant.key]
        return f"tok-{tenant.key}"

    def unauthorized(self, tenant: Tenant, www_authenticate: str | None) -> AuthError:
        return AuthError(
            structured_error(
                {"error": "graph_unauthorized"},
                tenant_label=tenant.label,
                is_home=tenant.is_home,
                classification="login_required",
            )
        )


@pytest.fixture
def no_network(monkeypatch: pytest.MonkeyPatch) -> None:
    def refuse(*args: Any, **kwargs: Any) -> None:
        raise AssertionError("network access attempted")

    monkeypatch.setattr(socket.socket, "connect", refuse)
    monkeypatch.setattr(socket, "create_connection", refuse)
    monkeypatch.setattr(socket, "getaddrinfo", refuse)


def _b64(data: dict[str, Any]) -> str:
    return base64.urlsafe_b64encode(json.dumps(data).encode()).decode().rstrip("=")


def seed_cache(
    cache: msal.TokenCache,
    *,
    oid: str = OID,
    home_tid: str = HOME_TID,
    realm: str = HOME_TID,
    client_id: str = CLIENT,
    scope: str = "https://graph.microsoft.com/.default",
) -> None:
    """Put an account + AT + RT into a real MSAL cache without any network."""
    now = int(time.time())
    id_token = ".".join(
        [
            _b64({"alg": "none"}),
            _b64(
                {
                    "oid": oid,
                    "tid": realm,
                    "preferred_username": UPN,
                    "iss": f"https://login.microsoftonline.com/{realm}/v2.0",
                    "aud": client_id,
                    "iat": now,
                    "exp": now + 3600,
                    "sub": "s",
                }
            ),
            "",
        ]
    )
    cache.add(
        {
            "client_id": client_id,
            "scope": [scope],
            "token_endpoint": f"https://login.microsoftonline.com/{realm}/oauth2/v2.0/token",
            "response": {
                "access_token": "at",
                "refresh_token": "rt",
                "expires_in": 3600,
                "token_type": "Bearer",
                "id_token": id_token,
                "client_info": _b64({"uid": oid, "utid": home_tid}),
            },
        },
        now=now,
    )
