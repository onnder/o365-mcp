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
SERVICES = {
    "mail", "calendar", "people", "files", "sites", "lists", "pages", "teams", "chats",
    "meetings", "search", "graph", "me",
}  # fmt: skip
READ_VERBS = {"list", "get", "search", "read"}


def server(world, paths, **cfg):
    rt = build_runtime(paths.config, config=make_config(**cfg), app_factory=world.factory, cache=1)
    return create_server(rt, auto_discover=False), rt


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
    assert {"me_get", "graph_get"} <= set(tools)
    for name, tool in tools.items():
        # spec §5: <service>_<verb>, wave 1 is read-only
        service, _, verb = name.rpartition("_")
        assert service in SERVICES, name
        assert verb in READ_VERBS, name
        assert tool.annotations is not None
        assert tool.annotations.read_only_hint is True, name
        assert tool.annotations.destructive_hint is False, name
        assert tool.description, name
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


@respx.mock
async def test_missing_scope_403_is_scope_unavailable_only_for_that_tenant(world, paths, store):
    """Ticket 25: guest without channel-message consent -> classified error, home still works."""
    logged_in_state(store)
    msg = (
        "Missing scope permissions on the request. API requires one of "
        "'ChannelMessage.Read.All, ChannelMessage.ReadWrite, Group.Read.All'. "
        "Scopes on the request 'User.Read'"
    )

    def answer(req: httpx.Request) -> httpx.Response:
        if req.headers["Authorization"].endswith(GUEST_TID):
            return httpx.Response(403, json={"error": {"code": "Forbidden", "message": msg}})
        return httpx.Response(200, json={"value": [{"id": "m1"}]})

    respx.get(f"{G}/teams/t/channels/c/messages").mock(side_effect=answer)
    srv, rt = server(world, paths)
    async with Client(srv) as c:
        body = payload(await c.call_tool("graph_get", {"path": "/teams/t/channels/c/messages"}))
    assert [i["tenant"] for i in body["items"]] == ["contoso.com"]
    [err] = body["errors"]
    assert err["tenant"] == GUEST_DOMAIN
    assert err["classification"] == "scope_unavailable"
    assert "ChannelMessage.ReadWrite" in err["required_scopes"]
    assert err["client_id"] == rt.config.client_id
    assert "admin" in err["hint"]
    assert store.load()["negative"] == {}  # not negative-cached


@respx.mock
async def test_other_403_stays_graph_error(world, paths, store):
    logged_in_state(store)
    respx.get(f"{G}/sites/x").mock(
        return_value=httpx.Response(
            403, json={"error": {"code": "accessDenied", "message": "Access denied"}}
        )
    )
    srv, _ = server(world, paths)
    async with Client(srv) as c:
        res = await c.call_tool("graph_get", {"path": "/sites/x", "tenant": GUEST_DOMAIN})
    assert res.is_error
    assert '"classification":"graph_error"' in text(res)
    assert "scope_unavailable" not in text(res)


def _missing_scope(req: httpx.Request) -> httpx.Response:
    if req.headers["Authorization"].endswith("old"):
        return httpx.Response(
            403,
            json={
                "error": {
                    "code": "Forbidden",
                    "message": "Missing scope permissions on the request. API requires one of "
                    "'ChannelMessage.Read.All'. Scopes on the request 'User.Read'",
                }
            },
        )
    return httpx.Response(200, json={"value": [{"id": "m1"}]})


def _token_world(world):
    """Cached token 'old' until a forced refresh, then 'new' (consent granted meanwhile)."""

    def silent(app, scopes):
        forced = any(c[3].get("force_refresh") for c in world.calls if c[0] == "silent")
        return {"access_token": "at-new" if forced else "at-old", "expires_in": 3600}

    world.silent_default = silent


@respx.mock
async def test_scope_unavailable_forces_one_refresh_and_retries(world, paths, store):
    """A permission granted after the cached token was issued: one forced silent refresh."""
    logged_in_state(store)
    _token_world(world)
    route = respx.get(f"{G}/teams/t/channels/c/messages").mock(side_effect=_missing_scope)
    srv, _ = server(world, paths)
    async with Client(srv) as c:
        body = payload(
            await c.call_tool(
                "graph_get", {"path": "/teams/t/channels/c/messages", "tenant": "contoso.com"}
            )
        )
    assert body["items"] == [{"tenant": "contoso.com", "id": "m1"}]
    assert route.call_count == 2
    forced = [c for c in world.calls if c[0] == "silent" and c[3].get("force_refresh")]
    assert len(forced) == 1
    assert "interactive" not in world.names()


@respx.mock
async def test_forced_refresh_at_most_once_per_interval(world, paths, store):
    logged_in_state(store)
    world.silent_default = lambda app, scopes: {"access_token": "at-old", "expires_in": 3600}
    route = respx.get(f"{G}/teams/t/channels/c/messages").mock(side_effect=_missing_scope)
    srv, rt = server(world, paths)
    rt.aclose = _noop  # several calls on one server
    async with Client(srv) as c:
        for _ in range(3):
            res = await c.call_tool(
                "graph_get", {"path": "/teams/t/channels/c/messages", "tenant": "contoso.com"}
            )
            assert res.is_error and "scope_unavailable" in text(res)
    forced = [c for c in world.calls if c[0] == "silent" and c[3].get("force_refresh")]
    assert len(forced) == 1  # first call only; then 403 straight away
    assert route.call_count == 4  # 1st call: request + retry; 2nd and 3rd: one request each
    rt.provider._clock = lambda: 10**9  # interval passed
    assert await rt.provider.refresh_for_missing_scope(rt.registry.resolve("contoso.com"))


async def _noop() -> None:
    return None
