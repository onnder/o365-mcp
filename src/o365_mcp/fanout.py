"""Fan-out across available tenants (spec §3.5).

Output: ``{items:[{tenant,…}], skipped:[{tenant,reason}], errors:[…], next, tenants}``.
``next`` is an opaque cursor carrying the ``@odata.nextLink`` of every tenant that has
more data; continuing with it queries only those tenants.
"""

from __future__ import annotations

import asyncio
import base64
import binascii
import json
from collections.abc import Awaitable, Callable
from typing import Any

from .constants import HOME_ONLY_SERVICES
from .errors import (
    LOGIN_REQUIRED,
    SERVICE_UNAVAILABLE_FOR_GUEST,
    TenantError,
)
from .graph import graph_url
from .state import utcnow
from .tenants import Tenant, TenantRegistry

Page = tuple[list[dict[str, Any]], str | None]
Fetch = Callable[[Tenant, str | None], Awaitable[Page]]


class CursorError(ValueError):
    pass


def encode_cursor(links: dict[str, str]) -> str | None:
    if not links:
        return None
    raw = json.dumps({"v": 1, "l": links}, separators=(",", ":")).encode()
    return base64.urlsafe_b64encode(raw).decode().rstrip("=")


def decode_cursor(cursor: str) -> dict[str, str]:
    try:
        padded = cursor + "=" * (-len(cursor) % 4)
        data = json.loads(base64.urlsafe_b64decode(padded.encode()))
        links = data["l"]
        if data.get("v") != 1 or not isinstance(links, dict):
            raise CursorError("unsupported cursor")
        for link in links.values():
            graph_url(str(link))  # only Graph URLs may come back in
        return {str(k): str(v) for k, v in links.items()}
    except (binascii.Error, json.JSONDecodeError, KeyError, TypeError, ValueError) as exc:
        raise CursorError(f"invalid cursor: {exc}") from exc


def guest_unavailable(tenant: Tenant, service: str) -> bool:
    return service in HOME_ONLY_SERVICES and not tenant.is_home


def _skip(tenant: Tenant, reason: str) -> dict[str, Any]:
    return {"tenant": tenant.label, "reason": reason}


def _error_entry(tenant: Tenant, exc: BaseException) -> dict[str, Any]:
    if isinstance(exc, TenantError):
        return {"tenant": tenant.label, **{k: v for k, v in exc.error.items() if k != "tenant"}}
    return {
        "tenant": tenant.label,
        "classification": "internal_error",
        "message": f"{type(exc).__name__}: {exc}"[:500],
        "timestamp": utcnow(),
    }


async def fan_out(
    registry: TenantRegistry,
    *,
    service: str,
    fetch: Fetch,
    tenant: str | None = None,
    cursor: str | None = None,
) -> dict[str, Any]:
    """Run ``fetch`` for the selected tenants and merge the results.

    * ``tenant`` given: only that tenant (guest + home-only service -> error);
    * ``cursor`` given: only tenants with a pending nextLink;
    * neither: all available tenants; negative-cached ones go to ``errors`` without a
      network call, guests for home-only services go to ``skipped``.
    """
    data = registry.store.load()
    skipped: list[dict[str, Any]] = []
    errors: list[dict[str, Any]] = []
    targets: list[tuple[Tenant, str | None]] = []
    all_tenants = registry.all(data)

    if cursor:
        links = decode_cursor(cursor)
        by_key = {t.key: t for t in all_tenants}
        only = registry.resolve(tenant, data).key if tenant else None
        for key, link in links.items():
            t = by_key.get(key)
            if t is None:
                errors.append({"tenant": key, "classification": "unknown_tenant"})
            elif only is None or key == only:
                targets.append((t, link))
    elif tenant:
        try:
            t = registry.resolve(tenant, data)
        except TenantError as exc:
            errors.append(exc.error)
            t = None
        if t is not None:
            if registry.is_excluded(t):
                errors.append({"tenant": t.label, "classification": "excluded"})
            elif guest_unavailable(t, service):
                errors.append(
                    {
                        "tenant": t.label,
                        "classification": SERVICE_UNAVAILABLE_FOR_GUEST,
                        "message": f"'{service}' exists only in the home tenant.",
                    }
                )
            else:
                targets.append((t, None))
    else:
        available, failed = registry.partition(data)
        for t in available:
            if guest_unavailable(t, service):
                skipped.append(_skip(t, SERVICE_UNAVAILABLE_FOR_GUEST))
            else:
                targets.append((t, None))
        for t, err in failed:
            if guest_unavailable(t, service):
                skipped.append(_skip(t, SERVICE_UNAVAILABLE_FOR_GUEST))
            else:
                errors.append({**err, "tenant": t.label, "cached": True})
        if not available and not failed:
            errors.append(
                {
                    "tenant": None,
                    "classification": LOGIN_REQUIRED,
                    "message": "No tenants known. Log in first.",
                    "command": "o365-mcp login",
                }
            )

    results = await asyncio.gather(*(fetch(t, link) for t, link in targets), return_exceptions=True)

    items: list[dict[str, Any]] = []
    next_links: dict[str, str] = {}
    for (t, _), res in zip(targets, results, strict=True):
        if isinstance(res, BaseException):
            if isinstance(res, asyncio.CancelledError):
                raise res
            errors.append(_error_entry(t, res))
            continue
        page_items, next_link = res
        for item in page_items:
            items.append({"tenant": t.label, **item})
        if next_link:
            next_links[t.key] = next_link

    return {
        "items": items,
        "skipped": skipped,
        "errors": errors,
        "next": encode_cursor(next_links),
        "tenants": {t.label: t.name for t, _ in targets if t.name},
    }
