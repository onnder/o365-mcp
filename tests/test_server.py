"""MCP server: tool surface, annotations, request shape, fan-out through the protocol."""

from __future__ import annotations

import json

import httpx
import pytest
import respx
from conftest import GUEST_DOMAIN, GUEST_TID, HOME_TID, err_result, logged_in_state, make_config
from mcp import Client
from mcp.types import TextContent

from o365_mcp.runtime import build_runtime
from o365_mcp.server import create_server, service_for_path

G = "https://graph.microsoft.com/v1.0"


def server(world, paths, **cfg):
    rt = build_runtime(paths.config, config=make_config(**cfg), app_factory=world.factory, cache=1)
    return create_server(rt, discover_at_start=False), rt


def text(result) -> str:
    block = result.content[0]
    assert isinstance(block, TextContent)
    return block.text


def payload(result) -> dict:
    return json.loads(text(result))


async def test_tools_and_annotations(world, paths, store):
    srv, _ = server(world, paths)
    async with Client(srv) as c:
        tools = {t.name: t for t in (await c.list_tools()).tools}
    assert set(tools) == {"me_get", "graph_get"}
    for tool in tools.values():
        assert tool.annotations is not None
        assert tool.annotations.read_only_hint is True
    assert set(tools["graph_get"].input_schema["properties"]) == {
        "path",
        "tenant",
        "params",
        "cursor",
    }


@respx.mock
async def test_graph_get_fans_out_over_home_and_guest(world, paths, store):
    logged_in_state(store)
    route = respx.get(f"{G}/me/joinedTeams").mock(
        side_effect=lambda req: httpx.Response(
            200, json={"value": [{"id": req.headers["Authorization"][-36:]}]}
        )
    )
    srv, _ = server(world, paths)
    async with Client(srv) as c:
        res = await c.call_tool("graph_get", {"path": "/me/joinedTeams"})
    body = payload(res)
    assert route.call_count == 2
    assert {(i["tenant"], i["id"]) for i in body["items"]} == {
        ("contoso.com", HOME_TID),
        (GUEST_DOMAIN, GUEST_TID),
    }
    assert body["errors"] == []


@respx.mock
async def test_graph_get_request_shape_with_params_and_explicit_tenant(world, paths, store):
    logged_in_state(store)
    route = respx.get(f"{G}/me/joinedTeams").mock(
        return_value=httpx.Response(200, json={"value": []})
    )
    srv, _ = server(world, paths)
    async with Client(srv) as c:
        await c.call_tool(
            "graph_get",
            {"path": "me/joinedTeams", "tenant": GUEST_DOMAIN, "params": {"$select": "id"}},
        )
    req = route.calls[0].request
    assert req.method == "GET"
    assert req.url.params["$select"] == "id"
    assert req.headers["Authorization"] == f"Bearer at-{GUEST_TID}"


@respx.mock
async def test_mail_path_skips_guest(world, paths, store):
    logged_in_state(store)
    route = respx.get(f"{G}/me/messages").mock(return_value=httpx.Response(200, json={"value": []}))
    srv, _ = server(world, paths)
    async with Client(srv) as c:
        body = payload(await c.call_tool("graph_get", {"path": "/me/messages"}))
    assert route.call_count == 1
    assert body["skipped"] == [{"tenant": GUEST_DOMAIN, "reason": "service_unavailable_for_guest"}]


@respx.mock
async def test_explicit_tenant_failure_is_a_tool_error(world, paths, store):
    logged_in_state(store)
    world.silent[GUEST_TID] = err_result(65001)
    srv, _ = server(world, paths)
    async with Client(srv) as c:
        res = await c.call_tool("me_get", {"tenant": GUEST_DOMAIN})
    assert res.is_error
    assert "consent_required" in text(res)


@respx.mock
async def test_me_get_uses_default_select(world, paths, store):
    logged_in_state(store)
    route = respx.get(f"{G}/me").mock(return_value=httpx.Response(200, json={"id": "u"}))
    srv, _ = server(world, paths)
    async with Client(srv) as c:
        body = payload(await c.call_tool("me_get", {"tenant": "contoso.com"}))
    assert "userPrincipalName" in route.calls[0].request.url.params["$select"]
    assert body["items"] == [{"tenant": "contoso.com", "id": "u"}]


async def test_foreign_url_is_rejected(world, paths, store):
    logged_in_state(store)
    srv, _ = server(world, paths)
    async with Client(srv) as c:
        res = await c.call_tool("graph_get", {"path": "https://evil.example/v1.0/me"})
    assert res.is_error


async def test_notices_are_delivered_once(world, paths, store):
    srv, rt = server(world, paths)
    rt.notices.append("hello")
    async with Client(srv) as c:
        first = await c.call_tool("graph_get", {"path": "/me"})
        second = await c.call_tool("graph_get", {"path": "/me"})
    assert payload(first)["notices"] == ["hello"]
    assert "notices" not in payload(second)


@pytest.mark.parametrize(
    ("path", "service"),
    [
        ("/me/messages", "mail"),
        ("me/mailFolders/inbox/messages", "mail"),
        ("/users/x/messages", "mail"),
        ("/me/events", "calendar"),
        ("/me/calendarView", "calendar"),
        ("/me/people", "people"),
        ("/me/joinedTeams", "default"),
        ("beta/me/messages", "mail"),
        ("/me", "default"),
    ],
)
def test_service_for_path(path, service):
    assert service_for_path(path) == service
