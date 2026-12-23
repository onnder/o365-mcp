"""Shared plumbing for MCP tools: envelopes, fan-out, single-tenant calls, extraction.

Every service module (``tools_*.py``) exposes ``register(mcp, ctx)`` and builds its
tools from these helpers, so output shape, tenant handling and errors stay uniform:

* reads without ``tenant`` fan out (spec §3.5) and return
  ``{items:[{tenant,…}], skipped, errors, next, tenants}``;
* ``one()`` runs a call in exactly one tenant (objects are tenant-specific); home-only
  services default to the home tenant;
* an explicit tenant whose call failed raises ``ToolError`` with the envelope.
"""

from __future__ import annotations

import datetime as dt
import json
from collections.abc import Awaitable, Callable
from dataclasses import dataclass
from typing import Any

from mcp.server.mcpserver.exceptions import ToolError
from mcp.types import ToolAnnotations

from . import limits
from .constants import TOP_DEFAULT, TOP_MAX
from .errors import TenantError
from .extract import (
    MAX_CHARS_DEFAULT,
    ExtractionError,
    UnsupportedFormat,
    check_supported,
    extract,
)
from .fanout import CursorError, Fetch, fan_out
from .runtime import Runtime
from .tenants import Tenant

READ = ToolAnnotations(read_only_hint=True, destructive_hint=False, open_world_hint=True)

# Tool argument descriptions reused by the service modules.
TENANT_DOC = "primary domain, alias or tenant ID; omit to query all available tenants"
CURSOR_DOC = "`next` from the previous result, to get the next page"


def dumps(value: Any) -> str:
    return json.dumps(value, ensure_ascii=False, separators=(",", ":"), default=str)


def clamp_top(top: int | None) -> int:
    if top is None:
        return TOP_DEFAULT
    return max(1, min(int(top), TOP_MAX))


def iso_datetime(value: str, name: str) -> str:
    """Validate an ISO 8601 date/time from a tool argument; returns UTC ``...Z``.

    A date without time means midnight UTC; a naive time is taken as UTC.
    """
    try:
        text = value.strip().replace("Z", "+00:00")
        parsed = (
            dt.datetime.combine(dt.date.fromisoformat(text), dt.time())
            if len(text) == 10
            else dt.datetime.fromisoformat(text)
        )
    except ValueError as exc:
        raise ToolError(f"{name}: expected ISO 8601 date or date-time, got '{value}'") from exc
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=dt.UTC)
    return parsed.astimezone(dt.UTC).strftime("%Y-%m-%dT%H:%M:%SZ")


def odata_quote(value: str) -> str:
    """Single-quoted OData string literal."""
    return "'" + value.replace("'", "''") + "'"


def compact(item: dict[str, Any]) -> dict[str, Any]:
    """Drop OData annotations and empty values from a Graph object (top level)."""
    return {
        k: v for k, v in item.items() if not k.startswith("@odata.") and v not in (None, "", [], {})
    }


@dataclass
class ToolContext:
    rt: Runtime
    ready: Callable[[], Awaitable[None]]

    def finish(self, envelope: dict[str, Any], *, explicit_tenant: bool) -> str:
        notices = self.rt.take_notices()
        if notices:
            envelope["notices"] = notices
        if explicit_tenant and envelope["errors"] and not envelope["items"]:
            raise ToolError(dumps(envelope))
        return dumps(envelope)

    async def fan(
        self,
        *,
        service: str,
        fetch: Fetch,
        tenant: str | None = None,
        cursor: str | None = None,
    ) -> str:
        """Fan-out read (or one tenant if given) with cursor paging."""
        await self.ready()
        try:
            env = await fan_out(
                self.rt.registry, service=service, fetch=fetch, tenant=tenant, cursor=cursor
            )
        except CursorError as exc:
            raise ToolError(str(exc)) from exc
        return self.finish(env, explicit_tenant=tenant is not None)

    async def one(
        self,
        *,
        service: str,
        tenant: str | None,
        call: Callable[[Tenant], Awaitable[dict[str, Any] | list[dict[str, Any]]]],
        home_only: bool = False,
    ) -> str:
        """Call in exactly one tenant. ``tenant`` is required unless ``home_only``."""
        await self.ready()
        if tenant is None:
            if not home_only:
                raise ToolError("`tenant` is required: object IDs are tenant-specific")
            home = self.rt.registry.home()
            if home is None:
                raise ToolError(
                    dumps({"classification": "login_required", "command": "o365-mcp login"})
                )
            tenant = home.label

        async def fetch(t: Tenant, _link: str | None) -> tuple[list[dict[str, Any]], None]:
            result = await call(t)
            return (result if isinstance(result, list) else [result]), None

        env = await fan_out(self.rt.registry, service=service, fetch=fetch, tenant=tenant)
        return self.finish(env, explicit_tenant=True)

    async def page(
        self,
        tenant: Tenant,
        path: str,
        link: str | None,
        *,
        params: dict[str, Any] | None = None,
        service: str = "default",
        headers: dict[str, str] | None = None,
        transform: Callable[[dict[str, Any]], dict[str, Any]] = compact,
    ) -> tuple[list[dict[str, Any]], str | None]:
        """One Graph page, transformed; for ``fan()`` fetchers."""
        items, next_link, _ = await self.rt.graph.get_page(
            tenant, path, params=params, next_link=link, service=service, headers=headers
        )
        return [transform(i) for i in items], next_link

    async def download_text(
        self,
        tenant: Tenant,
        path: str,
        *,
        name: str | None,
        content_type: str | None = None,
        size: int | None = None,
        max_bytes: int = limits.DOWNLOAD_MAX_BYTES,
        offset: int = 0,
        max_chars: int = MAX_CHARS_DEFAULT,
        pages: str | None = None,
        sheet: str | None = None,
        service: str = "default",
    ) -> dict[str, Any]:
        """Download ``path`` (follows redirects, size-limited) and extract its text.

        Raises UnsupportedFormat (callers may try a PDF conversion) or TenantError.
        """
        check_supported(name, content_type)  # before downloading anything
        if size is not None and size > max_bytes:
            raise extraction_error(
                tenant, "too_large", f"{name or 'file'} has {size} bytes, limit is {max_bytes}"
            )
        data, ctype = await self.rt.graph.download(
            tenant, path, max_bytes=max_bytes, service=service
        )
        try:
            result = extract(
                data, name=name, content_type=content_type or ctype, pages=pages, sheet=sheet
            )
        except ExtractionError as exc:
            raise extraction_error(tenant, "unreadable", str(exc)) from exc
        out = result.page(offset=offset, max_chars=max_chars)
        out["bytes"] = len(data)
        return out


def extraction_error(tenant: Tenant, code: str, message: str) -> TenantError:
    return TenantError(
        {
            "tenant": tenant.label,
            "classification": "extraction_error",
            "code": code,
            "message": message,
        }
    )


def unsupported_error(tenant: Tenant, exc: UnsupportedFormat) -> TenantError:
    return extraction_error(tenant, "unsupported_format", str(exc))
