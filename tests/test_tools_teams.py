"""teams_* and chats_* tools through the MCP protocol (respx mocks, fictitious data)."""

from __future__ import annotations

import json

import httpx
import respx
from conftest import GUEST_DOMAIN, GUEST_TID, HOME_DOMAIN, logged_in_state, make_config
from mcp import Client
from mcp.types import TextContent

from o365_mcp.runtime import build_runtime
from o365_mcp.server import create_server

G = "https://graph.microsoft.com/v1.0"
TEAM = "11111111-aaaa-bbbb-cccc-000000000001"
CHANNEL = "19:abc123def456@thread.tacv2"
CHANNEL_Q = "19%3Aabc123def456%40thread.tacv2"
CHAT = "19:0123456789abcdef@thread.v2"
CHAT_Q = "19%3A0123456789abcdef%40thread.v2"
SCOPE_MSG = (
    "Missing scope permissions on the request. API requires one of "
    "'ChannelMessage.Read.All, ChannelMessage.ReadWrite, Group.Read.All'. "
    "Scopes on the request 'User.Read'"
)


def server(world, paths):
    rt = build_runtime(paths.config, config=make_config(), app_factory=world.factory, cache=1)
    return create_server(rt, auto_discover=False), rt


def text(result) -> str:
    block = result.content[0]
    assert isinstance(block, TextContent)
    return block.text


def payload(result) -> dict:
    return json.loads(text(result))


def user(name: str) -> dict:
    return {"user": {"id": "u1", "displayName": name, "userIdentityType": "aadUser"}}


def raw_message(**over) -> dict:
    msg = {
        "id": "1700000000001",
        "messageType": "message",
        "createdDateTime": "2026-03-01T10:00:00.000Z",
        "lastModifiedDateTime": "2026-03-01T10:00:00.000Z",
        "deletedDateTime": None,
        "replyToId": None,
        "subject": None,
        "from": user("Adele Vance"),
        "body": {"contentType": "text", "content": "hello"},
        "attachments": [],
        "mentions": [],
        "webUrl": "https://teams.microsoft.com/l/message/x",
        "reactions": [],
        "etag": "1700000000001",
    }
    msg.update(over)
    return msg


async def call(world, paths, name, args):
    # one server per call: leaving the Client closes the runtime (lifespan)
    srv, _ = server(world, paths)
    async with Client(srv) as c:
        return await c.call_tool(name, args)


@respx.mock
async def test_teams_list_fans_out_with_tenant_tag(world, paths, store):
    logged_in_state(store)

    def answer(req: httpx.Request) -> httpx.Response:
        who = "Home" if req.headers["Authorization"].endswith("1111") else "Guest"
        return httpx.Response(
            200, json={"value": [{"id": f"team-{who}", "displayName": who, "tenantId": "t"}]}
        )

    route = respx.get(f"{G}/me/joinedTeams").mock(side_effect=answer)
    body = payload(await call(world, paths, "teams_list", {}))
    assert route.call_count == 2
    assert {(i["tenant"], i["id"]) for i in body["items"]} == {
        (HOME_DOMAIN, "team-Home"),
        (GUEST_DOMAIN, "team-Guest"),
    }
    assert body["errors"] == []
    # joinedTeams accepts no query parameters
    assert all(not c.request.url.params for c in route.calls)


@respx.mock
async def test_teams_list_channels_of_team_request_shape(world, paths, store):
    logged_in_state(store)
    route = respx.get(f"{G}/teams/{TEAM}/channels").mock(
        return_value=httpx.Response(
            200,
            json={
                "value": [
                    {"id": CHANNEL, "displayName": "General", "membershipType": "standard"},
                    {"id": "19:b@thread.tacv2", "displayName": "Ops"},
                ]
            },
        )
    )
    body = payload(
        await call(world, paths, "teams_list", {"team": TEAM, "tenant": GUEST_DOMAIN, "top": 1})
    )
    req = route.calls[0].request
    assert "displayName" in req.url.params["$select"]
    assert "$top" not in req.url.params  # channels do not support $top
    assert req.headers["Authorization"] == f"Bearer at-{GUEST_TID}"
    assert [(i["tenant"], i["displayName"]) for i in body["items"]] == [(GUEST_DOMAIN, "General")]


async def test_id_based_tools_require_tenant(world, paths, store):
    logged_in_state(store)
    calls = [
        ("teams_list", {"team": TEAM}),
        ("teams_read", {"team": TEAM, "channel": CHANNEL}),
        ("chats_read", {"chat": CHAT}),
    ]
    for name, args in calls:
        res = await call(world, paths, name, args)
        assert res.is_error, name
        assert "`tenant` is required" in text(res), name


async def test_invalid_since_is_a_tool_error(world, paths, store):
    logged_in_state(store)
    for name, args in [
        ("teams_read", {"team": TEAM, "channel": CHANNEL, "tenant": HOME_DOMAIN}),
        ("chats_read", {"chat": CHAT, "tenant": HOME_DOMAIN}),
    ]:
        res = await call(world, paths, name, {**args, "since": "yesterday-ish"})
        assert res.is_error, name
        assert "since" in text(res), name


@respx.mock
async def test_teams_read_converts_bodies_and_includes_replies(world, paths, store):
    logged_in_state(store)
    root = raw_message(
        id="r1",
        subject="Release",
        body={
            "contentType": "html",
            "content": (
                '<p>Hi <at id="0">Jane Smith</at> <emoji id="smile" alt="😊"></emoji></p>'
                '<attachment id="att1"></attachment>'
            ),
        },
        mentions=[{"id": 0, "mentionText": "Jane Smith", "mentioned": user("Jane Smith")}],
        attachments=[
            {
                "id": "att1",
                "name": "plan.docx",
                "contentType": "reference",
                "contentUrl": "https://contoso.sharepoint.com/plan.docx",
                "thumbnailUrl": None,
            }
        ],
        replies=[
            raw_message(
                id="r1a",
                replyToId="r1",
                body={"contentType": "html", "content": "<div>Thanks <b>all</b></div>"},
            )
        ],
    )
    root["replies"][0]["from"] = user("Alex Wilber")
    deleted = raw_message(
        id="d1",
        deletedDateTime="2026-03-02T00:00:00Z",
        body={"contentType": "html", "content": ""},
    )
    route = respx.get(f"{G}/teams/{TEAM}/channels/{CHANNEL_Q}/messages").mock(
        return_value=httpx.Response(
            200,
            json={
                "value": [root, deleted],
                "@odata.nextLink": f"{G}/teams/{TEAM}/channels/{CHANNEL}/messages?$skiptoken=abc",
            },
        )
    )
    res = await call(
        world,
        paths,
        "teams_read",
        {"team": TEAM, "channel": CHANNEL, "tenant": HOME_DOMAIN, "replies": True, "top": 80},
    )
    body = payload(res)
    req = route.calls[0].request
    assert req.url.params["$top"] == "50"  # Graph maximum for channel messages
    assert req.url.params["$expand"] == "replies"
    assert CHANNEL_Q in req.url.raw_path.decode()
    first, gone = body["items"]
    assert first["tenant"] == HOME_DOMAIN
    assert first["from"] == "Adele Vance"
    assert first["subject"] == "Release"
    assert first["body"].startswith("Hi Jane Smith 😊")
    assert "[attachment]" in first["body"]
    assert first["mentions"] == ["Jane Smith"]
    assert first["attachments"] == [
        {
            "name": "plan.docx",
            "contentType": "reference",
            "contentUrl": "https://contoso.sharepoint.com/plan.docx",
        }
    ]
    assert "reactions" not in first
    [reply] = first["replies"]
    assert reply["body"] == "Thanks all"
    assert reply["from"] == "Alex Wilber"
    assert reply["replyToId"] == "r1"
    assert gone["deletedDateTime"] == "2026-03-02T00:00:00Z"
    assert "body" not in gone
    assert body["next"]  # nextLink survives as cursor


@respx.mock
async def test_teams_read_without_replies_sends_no_expand(world, paths, store):
    logged_in_state(store)
    route = respx.get(f"{G}/teams/{TEAM}/channels/{CHANNEL_Q}/messages").mock(
        return_value=httpx.Response(200, json={"value": [raw_message()]})
    )
    await call(
        world, paths, "teams_read", {"team": TEAM, "channel": CHANNEL, "tenant": HOME_DOMAIN}
    )
    params = route.calls[0].request.url.params
    assert params["$top"] == "25"
    assert "$expand" not in params
    assert "$filter" not in params


@respx.mock
async def test_teams_read_since_is_applied_client_side(world, paths, store):
    logged_in_state(store)
    old = raw_message(
        id="old",
        createdDateTime="2026-01-01T00:00:00.000Z",
        lastModifiedDateTime="2026-01-01T00:00:00.000Z",
    )
    new = raw_message(id="new", lastModifiedDateTime="2026-03-05T00:00:00.000Z")
    threaded = raw_message(
        id="thread",
        createdDateTime="2026-01-02T00:00:00.000Z",
        lastModifiedDateTime="2026-01-02T00:00:00.000Z",
        replies=[raw_message(id="rr", lastModifiedDateTime="2026-03-06T00:00:00.000Z")],
    )
    route = respx.get(f"{G}/teams/{TEAM}/channels/{CHANNEL_Q}/messages").mock(
        return_value=httpx.Response(200, json={"value": [new, threaded, old]})
    )
    args = {"team": TEAM, "channel": CHANNEL, "tenant": HOME_DOMAIN, "since": "2026-03-01"}
    plain = payload(await call(world, paths, "teams_read", args))
    assert "$filter" not in route.calls[0].request.url.params  # Graph cannot filter here
    assert [i["id"] for i in plain["items"]] == ["new"]
    withr = payload(await call(world, paths, "teams_read", {**args, "replies": True}))
    assert [i["id"] for i in withr["items"]] == ["new", "thread"]


@respx.mock
async def test_teams_read_guest_without_tier_b_consent_is_scope_unavailable(world, paths, store):
    logged_in_state(store)

    def answer(req: httpx.Request) -> httpx.Response:
        if req.headers["Authorization"].endswith(GUEST_TID):
            return httpx.Response(403, json={"error": {"code": "Forbidden", "message": SCOPE_MSG}})
        return httpx.Response(200, json={"value": [raw_message(id="m1")]})

    respx.get(f"{G}/teams/{TEAM}/channels/{CHANNEL_Q}/messages").mock(side_effect=answer)
    _, rt = server(world, paths)
    args = {"team": TEAM, "channel": CHANNEL}

    guest = await call(world, paths, "teams_read", {**args, "tenant": GUEST_DOMAIN})
    assert guest.is_error
    err = json.loads(text(guest).split(": ", 1)[1])["errors"][0]
    assert err["tenant"] == GUEST_DOMAIN
    assert err["classification"] == "scope_unavailable"
    assert "ChannelMessage.ReadWrite" in err["required_scopes"]
    assert err["client_id"] == rt.config.client_id
    assert "admin" in err["hint"]
    assert store.load()["negative"] == {}  # not negative-cached

    home = payload(await call(world, paths, "teams_read", {**args, "tenant": HOME_DOMAIN}))
    assert [i["id"] for i in home["items"]] == ["m1"]
    assert home["errors"] == []
    assert store.load()["negative"] == {}


@respx.mock
async def test_chats_list_request_shape_and_preview(world, paths, store):
    logged_in_state(store)
    route = respx.get(f"{G}/me/chats").mock(
        return_value=httpx.Response(
            200,
            json={
                "value": [
                    {
                        "id": CHAT,
                        "topic": "Planning",
                        "chatType": "group",
                        "lastUpdatedDateTime": "2026-03-01T10:00:00Z",
                        "viewpoint": {"isHidden": False},
                        "lastMessagePreview": {
                            "id": "9",
                            "createdDateTime": "2026-03-01T10:00:00Z",
                            "isDeleted": False,
                            "messageType": "message",
                            "from": user("Adele Vance"),
                            "body": {"contentType": "html", "content": "<p>See you</p>"},
                        },
                    }
                ]
            },
        )
    )
    body = payload(await call(world, paths, "chats_list", {"top": 500}))
    assert route.call_count == 2  # both tenants
    params = route.calls[0].request.url.params
    assert params["$top"] == "50"
    assert params["$expand"] == "lastMessagePreview"
    assert params["$orderby"] == "lastMessagePreview/createdDateTime desc"
    assert {i["tenant"] for i in body["items"]} == {HOME_DOMAIN, GUEST_DOMAIN}
    item = body["items"][0]
    assert item["topic"] == "Planning"
    assert item["lastMessagePreview"] == {
        "id": "9",
        "createdDateTime": "2026-03-01T10:00:00Z",
        "messageType": "message",
        "from": "Adele Vance",
        "body": "See you",
    }
    assert "viewpoint" not in item


@respx.mock
async def test_chats_read_since_uses_filter_with_matching_orderby(world, paths, store):
    logged_in_state(store)
    route = respx.get(f"{G}/me/chats/{CHAT_Q}/messages").mock(
        return_value=httpx.Response(
            200,
            json={
                "value": [
                    raw_message(
                        id="c1",
                        body={"contentType": "html", "content": "<div>Hello&nbsp;team</div>"},
                        lastModifiedDateTime="2026-03-03T08:00:00.123Z",
                    ),
                    raw_message(id="c0", lastModifiedDateTime="2026-02-01T08:00:00Z"),
                ]
            },
        )
    )
    body = payload(
        await call(
            world,
            paths,
            "chats_read",
            {"chat": CHAT, "tenant": GUEST_DOMAIN, "since": "2026-03-01T00:00:00+00:00", "top": 10},
        )
    )
    req = route.calls[0].request
    assert req.url.params["$top"] == "10"
    assert req.url.params["$orderby"] == "lastModifiedDateTime desc"
    assert req.url.params["$filter"] == "lastModifiedDateTime gt 2026-03-01T00:00:00Z"
    assert CHAT_Q in req.url.raw_path.decode()
    assert req.headers["Authorization"] == f"Bearer at-{GUEST_TID}"
    # a Graph that ignored the filter would still not leak older messages
    assert [(i["tenant"], i["id"], i["body"]) for i in body["items"]] == [
        (GUEST_DOMAIN, "c1", "Hello team")
    ]


@respx.mock
async def test_chats_read_without_since_has_no_filter_and_pages(world, paths, store):
    logged_in_state(store)
    next_link = f"{G}/me/chats/{CHAT}/messages?$top=25&$skiptoken=zzz"
    first = respx.get(f"{G}/me/chats/{CHAT_Q}/messages").mock(
        return_value=httpx.Response(
            200, json={"value": [raw_message(id="a")], "@odata.nextLink": next_link}
        )
    )
    page1 = payload(await call(world, paths, "chats_read", {"chat": CHAT, "tenant": HOME_DOMAIN}))
    assert "$filter" not in first.calls[0].request.url.params
    assert page1["next"]
    first.mock(
        side_effect=lambda req: httpx.Response(
            200, json={"value": [raw_message(id="b" if "$skiptoken" in req.url.params else "a")]}
        )
    )
    page2 = payload(
        await call(
            world,
            paths,
            "chats_read",
            {"chat": CHAT, "tenant": HOME_DOMAIN, "cursor": page1["next"]},
        )
    )
    assert [i["id"] for i in page2["items"]] == ["b"]
    assert page2["next"] is None
    assert first.calls[-1].request.url.params["$skiptoken"] == "zzz"


async def test_tools_are_read_only_with_documented_arguments(world, paths, store):
    srv, _ = server(world, paths)
    async with Client(srv) as c:
        tools = {t.name: t for t in (await c.list_tools()).tools}
    names = {"teams_list", "teams_read", "chats_list", "chats_read"}
    assert names <= set(tools)
    for name in names:
        tool = tools[name]
        assert tool.annotations is not None
        assert tool.annotations.read_only_hint is True
        assert tool.description
        for arg in tool.input_schema["properties"]:
            assert f"{arg}:" in tool.description, (name, arg)
