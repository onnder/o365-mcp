"""toolkit helpers: argument parsing, compaction, single-tenant calls."""

from __future__ import annotations

import json

import pytest
from conftest import GUEST_DOMAIN, logged_in_state, make_config
from mcp.server.mcpserver.exceptions import ToolError

from o365_mcp.runtime import build_runtime
from o365_mcp.toolkit import ToolContext, clamp_top, compact, iso_datetime, odata_quote


def test_iso_datetime():
    assert iso_datetime("2026-01-15", "since") == "2026-01-15T00:00:00Z"
    assert iso_datetime("2026-01-15T10:00:00+01:00", "since") == "2026-01-15T09:00:00Z"
    assert iso_datetime("2026-01-15T10:00:00Z", "since") == "2026-01-15T10:00:00Z"
    assert iso_datetime("2026-01-15T10:00", "since") == "2026-01-15T10:00:00Z"
    with pytest.raises(ToolError, match="since"):
        iso_datetime("včera", "since")


def test_small_helpers():
    assert clamp_top(None) == 25 and clamp_top(0) == 1 and clamp_top(1000) == 100
    assert odata_quote("O'Neil") == "'O''Neil'"
    assert compact({"@odata.etag": "x", "a": 1, "b": None, "c": [], "d": "x"}) == {
        "a": 1,
        "d": "x",
    }


def ctx_for(world, paths) -> ToolContext:
    rt = build_runtime(paths.config, config=make_config(), app_factory=world.factory, cache=1)

    async def ready() -> None:
        return None

    return ToolContext(rt, ready)


async def test_one_requires_tenant_unless_home_only(world, paths, store):
    logged_in_state(store)
    ctx = ctx_for(world, paths)

    async def call(t):
        return {"id": "x", "where": t.label}

    with pytest.raises(ToolError, match="required"):
        await ctx.one(service="files", tenant=None, call=call)
    body = json.loads(await ctx.one(service="mail", tenant=None, call=call, home_only=True))
    assert body["items"] == [{"tenant": "contoso.com", "id": "x", "where": "contoso.com"}]
    with pytest.raises(ToolError, match="service_unavailable_for_guest"):
        await ctx.one(service="mail", tenant=GUEST_DOMAIN, call=call, home_only=True)
