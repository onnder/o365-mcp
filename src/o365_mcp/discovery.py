"""Tenant discovery through ARM ``GET /tenants`` (spec §3.1, research 16 §2).

Runs at ``login``, on ``tenants refresh`` and lazily on the first tool call after the
server started (never at process start: starting the server makes no network call).
The ARM token is acquired silently in the home tenant. Without ARM consent the ``include`` list from
config.toml is used and a warning is reported. A failed discovery is remembered
with the login epoch, so a server restart does not repeat it until the next login
or ``tenants refresh``.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

import httpx

from .auth import TokenProvider
from .constants import ARM_DEFAULT_SCOPE, ARM_HOST, ARM_TENANTS_URL
from .errors import AuthError
from .state import StateStore, utcnow
from .tenants import Tenant

_KEEP = ("tenantId", "displayName", "defaultDomain", "domains", "tenantCategory")


@dataclass
class DiscoveryResult:
    status: str  # ok | error | skipped
    tenants: list[dict[str, Any]] = field(default_factory=list)
    added: list[str] = field(default_factory=list)
    removed: list[str] = field(default_factory=list)
    error: dict[str, Any] | None = None
    warnings: list[str] = field(default_factory=list)


def _label(entry: dict[str, Any]) -> str:
    return entry.get("defaultDomain") or entry.get("tenantId") or "?"


async def fetch_tenants(http: httpx.AsyncClient, token: str) -> list[dict[str, Any]]:
    url: str | None = ARM_TENANTS_URL
    out: list[dict[str, Any]] = []
    while url:
        if httpx.URL(url).host != ARM_HOST:
            raise ValueError(f"unexpected ARM nextLink host: {url}")
        resp = await http.get(url, headers={"Authorization": f"Bearer {token}"})
        resp.raise_for_status()
        body = resp.json()
        for item in body.get("value", []):
            out.append({k: item.get(k) for k in _KEEP})
        url = body.get("nextLink")
    return out


def should_auto_discover(data: dict[str, Any]) -> bool:
    """Automatic (lazy) discovery in the server: skip it after a failure in this epoch."""
    disc = data.get("discovery") or {}
    return not (disc.get("status") == "error" and disc.get("epoch") == data.get("login_epoch"))


async def discover(
    provider: TokenProvider,
    store: StateStore,
    home: Tenant,
    http: httpx.AsyncClient,
) -> DiscoveryResult:
    """One discovery run: one silent ARM token attempt and the ARM listing."""
    previous = {
        (t.get("tenantId") or "").lower(): t
        for t in (store.load().get("discovery") or {}).get("tenants", [])
    }
    try:
        result = await provider.silent_async(home, [ARM_DEFAULT_SCOPE], record=False)
        tenants = await fetch_tenants(http, result["access_token"])
    except AuthError as exc:
        return _record_error(store, exc.error)
    except (httpx.HTTPError, ValueError) as exc:
        err = {
            "tenant": home.label,
            "classification": "transient",
            "error": type(exc).__name__,
            "message": str(exc)[:500],
            "timestamp": utcnow(),
        }
        return _record_error(store, err)

    current = {(t.get("tenantId") or "").lower(): t for t in tenants}
    added = [_label(current[k]) for k in current if k not in previous] if previous else []
    removed = [_label(previous[k]) for k in previous if k not in current]

    def apply(data: dict[str, Any]) -> None:
        data["discovery"] = {
            "status": "ok",
            "at": utcnow(),
            "epoch": data.get("login_epoch"),
            "tenants": tenants,
            "added": added,
            "removed": removed,
        }

    store.update(apply)
    return DiscoveryResult(status="ok", tenants=tenants, added=added, removed=removed)


def _record_error(store: StateStore, error: dict[str, Any]) -> DiscoveryResult:
    def apply(data: dict[str, Any]) -> None:
        disc = data.get("discovery") or {}
        disc.update(
            {"status": "error", "at": utcnow(), "epoch": data.get("login_epoch"), "error": error}
        )
        disc.setdefault("tenants", [])
        data["discovery"] = disc

    store.update(apply)
    return DiscoveryResult(
        status="error",
        error=error,
        warnings=[
            "ARM tenant discovery failed; using previously discovered tenants and "
            "tenants.include from config.toml."
        ],
    )
