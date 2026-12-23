"""MCP server ``o365`` (stdio). Silent auth only; see auth.py for the rules.

Tool names follow ``<service>_<verb>``; OpenCode exposes them as ``o365_<service>_<verb>``.
"""

from __future__ import annotations

import asyncio
import contextlib
import json
import logging
import re
from collections.abc import AsyncIterator
from typing import Any

from mcp.server import MCPServer
from mcp.server.mcpserver.exceptions import ToolError
from mcp.types import ToolAnnotations

from .discovery import should_auto_discover
from .fanout import CursorError, fan_out
from .graph import graph_url
from .runtime import Runtime
from .selects import DEFAULT_SELECT
from .tenants import Tenant

log = logging.getLogger(__name__)

READ = ToolAnnotations(read_only_hint=True, destructive_hint=False, open_world_hint=True)

_SERVICE_PATTERNS = (
    (re.compile(r"^(me|users/[^/]+)/(messages|mailfolders|mailboxsettings)\b"), "mail"),
    (re.compile(r"^(me|users/[^/]+)/(events|calendar|calendars|calendarview)\b"), "calendar"),
    (re.compile(r"^(me|users/[^/]+)/people\b"), "people"),
)


def service_for_path(path: str) -> str:
    """Graph path -> service, for guest skipping and per-service throttling."""
    url = graph_url(path)
    rel = url.split("://", 1)[1].split("/", 2)[-1].lower()  # after host and version
    rel = rel.split("?", 1)[0]
    for pattern, service in _SERVICE_PATTERNS:
        if pattern.match(rel):
            return service
    return "default"


def dumps(value: Any) -> str:
    return json.dumps(value, ensure_ascii=False, separators=(",", ":"), default=str)


def _finish(rt: Runtime, envelope: dict[str, Any], *, explicit_tenant: bool) -> str:
    notices = rt.take_notices()
    if notices:
        envelope["notices"] = notices
    if explicit_tenant and envelope["errors"] and not envelope["items"]:
        raise ToolError(dumps(envelope))
    return dumps(envelope)


def create_server(rt: Runtime, *, auto_discover: bool = True) -> MCPServer:
    """Build the MCP server. Starting it makes no network call: tenant discovery runs
    lazily on the first tool call (once per process, shared by concurrent calls)."""
    discovery_task: asyncio.Task | None = None
    discovery_started = False

    @contextlib.asynccontextmanager
    async def lifespan(_app: MCPServer) -> AsyncIterator[None]:
        try:
            yield
        finally:
            if discovery_task and not discovery_task.done():
                discovery_task.cancel()
            await rt.aclose()

    async def ready() -> None:
        # First tool call after start: one discovery, awaited by every concurrent caller.
        nonlocal discovery_task, discovery_started
        if not discovery_started:
            discovery_started = True
            data = rt.store.load()
            if auto_discover and data.get("identity") and should_auto_discover(data):
                discovery_task = asyncio.create_task(rt.discover())
        if discovery_task is not None and not discovery_task.done():
            with contextlib.suppress(Exception):
                await asyncio.wait_for(asyncio.shield(discovery_task), timeout=20)

    mcp = MCPServer(
        "o365",
        instructions=(
            "Microsoft 365 via Microsoft Graph for one identity across its home and guest "
            "tenants. Without `tenant`, reads fan out over all available tenants; every item "
            "carries `tenant`. Failed tenants are listed in `errors` with a `command` the user "
            "has to run (never retry logins yourself). Pass `next` back as `cursor` to page."
        ),
        lifespan=lifespan,
    )

    @mcp.tool(name="me_get", title="Signed-in user per tenant", annotations=READ)
    async def me_get(tenant: str | None = None) -> str:
        """Return the signed-in user (`/me`) in each available tenant, or in `tenant`
        (primary domain, alias or tenant ID)."""
        await ready()

        async def fetch(t: Tenant, link: str | None) -> tuple[list[dict], str | None]:
            items, nl, _ = await rt.graph.get_page(
                t, "/me", params={"$select": DEFAULT_SELECT["user"]}, next_link=link
            )
            return items, nl

        env = await fan_out(rt.registry, service="me", fetch=fetch, tenant=tenant)
        return _finish(rt, env, explicit_tenant=tenant is not None)

    @mcp.tool(name="graph_get", title="Generic Graph GET", annotations=READ)
    async def graph_get(
        path: str,
        tenant: str | None = None,
        params: dict[str, str] | None = None,
        cursor: str | None = None,
    ) -> str:
        """GET any Microsoft Graph path (e.g. `/me/joinedTeams`, `beta/...`).

        Without `tenant` the call fans out over all available tenants; mail, calendar
        and people paths skip guest tenants. `params` are query parameters such as
        `$select`, `$filter`, `$top`. Pass the returned `next` as `cursor` for the next
        page (only tenants with more data are queried).
        """
        await ready()
        try:
            service = service_for_path(path)
        except ValueError as exc:
            raise ToolError(str(exc)) from exc

        async def fetch(t: Tenant, link: str | None) -> tuple[list[dict], str | None]:
            items, nl, _ = await rt.graph.get_page(
                t, path, params=params, next_link=link, service=service
            )
            return items, nl

        try:
            env = await fan_out(
                rt.registry, service=service, fetch=fetch, tenant=tenant, cursor=cursor
            )
        except CursorError as exc:
            raise ToolError(str(exc)) from exc
        return _finish(rt, env, explicit_tenant=tenant is not None)

    return mcp
