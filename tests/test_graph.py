"""Graph client: retry, 401, paging, throttling, downloads, upload sessions, monitors."""

from __future__ import annotations

import asyncio

import httpx
import pytest
import respx
from conftest import GUEST, HOME, FakeTokens

from o365_mcp.errors import AuthError
from o365_mcp.graph import GraphClient, GraphError, graph_url, parse_retry_after

G = "https://graph.microsoft.com/v1.0"


class Sleeps:
    def __init__(self) -> None:
        self.calls: list[float] = []

    async def __call__(self, seconds: float) -> None:
        self.calls.append(seconds)


def client(**kw) -> tuple[GraphClient, FakeTokens, Sleeps]:
    tokens = FakeTokens()
    sleeps = Sleeps()
    return GraphClient(tokens, sleep=sleeps, jitter=lambda: 0.5, **kw), tokens, sleeps


@respx.mock
@pytest.mark.parametrize("status", [429, 503, 504])
async def test_retry_honours_retry_after(status):
    route = respx.get(f"{G}/me").mock(
        side_effect=[
            httpx.Response(status, headers={"Retry-After": "7"}),
            httpx.Response(200, json={"id": "1"}),
        ]
    )
    g, _, sleeps = client()
    assert await g.get_json(HOME, "/me") == {"id": "1"}
    assert route.call_count == 2
    assert sleeps.calls == [7.0]


@respx.mock
async def test_at_most_three_attempts_with_exponential_backoff():
    route = respx.get(f"{G}/me").mock(return_value=httpx.Response(503))
    g, _, sleeps = client()
    with pytest.raises(GraphError) as exc:
        await g.get_json(HOME, "/me")
    assert exc.value.status == 503
    assert route.call_count == 3
    assert sleeps.calls == [1.5, 2.5]  # base*2^n + jitter(0.5)*base


@respx.mock
async def test_401_is_not_retried_and_goes_to_auth_layer():
    route = respx.get(f"{G}/me").mock(
        return_value=httpx.Response(401, headers={"WWW-Authenticate": 'Bearer error="x"'})
    )
    g, _, sleeps = client()
    with pytest.raises(AuthError) as exc:
        await g.get_json(HOME, "/me")
    assert exc.value.error["classification"] == "login_required"
    assert route.call_count == 1
    assert sleeps.calls == []


@respx.mock
async def test_other_errors_are_structured_and_not_retried():
    route = respx.get(f"{G}/me/drive").mock(
        return_value=httpx.Response(
            404,
            json={
                "error": {
                    "code": "itemNotFound",
                    "message": "nope",
                    "innerError": {"request-id": "req-1", "date": "2026-01-01T00:00:00"},
                }
            },
        )
    )
    g, _, _ = client()
    with pytest.raises(GraphError) as exc:
        await g.get_json(GUEST, "me/drive")
    assert route.call_count == 1
    assert exc.value.error["code"] == "itemNotFound"
    assert exc.value.error["request_id"] == "req-1"
    assert exc.value.error["tenant"] == GUEST.label


@respx.mock
async def test_bearer_token_per_tenant():
    route = respx.get(f"{G}/me").mock(return_value=httpx.Response(200, json={}))
    g, _, _ = client()
    await g.get_json(GUEST, "/me")
    assert route.calls[0].request.headers["Authorization"] == f"Bearer tok-{GUEST.key}"


@respx.mock
async def test_paging_and_next_link_validation():
    respx.get(f"{G}/me/joinedTeams").mock(
        return_value=httpx.Response(
            200, json={"value": [{"id": "t1"}], "@odata.nextLink": f"{G}/me/joinedTeams?$skip=1"}
        )
    )
    g, _, _ = client()
    items, nl, _ = await g.get_page(HOME, "/me/joinedTeams")
    assert items == [{"id": "t1"}]
    assert nl == f"{G}/me/joinedTeams?$skip=1"

    respx.get(f"{G}/bad").mock(
        return_value=httpx.Response(
            200, json={"value": [], "@odata.nextLink": "https://evil.example/x"}
        )
    )
    with pytest.raises(ValueError):
        await g.get_page(HOME, "/bad")


def test_graph_url():
    assert graph_url("/me") == f"{G}/me"
    assert graph_url("me/messages") == f"{G}/me/messages"
    assert graph_url("beta/me") == "https://graph.microsoft.com/beta/me"
    assert graph_url(f"{G}/me?$top=1").startswith(f"{G}/me")
    for bad in ("https://evil.example/v1.0/me", "http://graph.microsoft.com/v1.0/me", "/"):
        with pytest.raises(ValueError):
            graph_url(bad)


def test_parse_retry_after():
    assert parse_retry_after("3") == 3.0
    assert parse_retry_after("100000") == 120.0
    assert parse_retry_after(None) is None
    assert parse_retry_after("Wed, 21 Oct 2015 07:28:00 GMT") == 0.0


async def test_outlook_concurrency_is_four_per_tenant():
    active = 0
    peak = 0

    async def handler(request: httpx.Request) -> httpx.Response:
        nonlocal active, peak
        active += 1
        peak = max(peak, active)
        await asyncio.sleep(0.02)
        active -= 1
        return httpx.Response(200, json={})

    http = httpx.AsyncClient(transport=httpx.MockTransport(handler))
    g, _, _ = client(http=http)
    await asyncio.gather(*(g.get_json(HOME, "/me/messages", service="mail") for _ in range(12)))
    assert peak == 4


async def test_teams_send_interval():
    http = httpx.AsyncClient(transport=httpx.MockTransport(lambda r: httpx.Response(201)))
    g, _, sleeps = client(http=http)
    for _ in range(3):
        await g.request(HOME, "POST", "/chats/1/messages", json={}, service="teams_send")
    assert len(sleeps.calls) == 2
    assert all(0 < s <= 1.0 for s in sleeps.calls)


@respx.mock
async def test_download_follows_redirect_without_leaking_token_and_limits_size():
    respx.get(f"{G}/me/drive/items/1/content").mock(
        return_value=httpx.Response(302, headers={"Location": "https://files.example/dl/1"})
    )
    dl = respx.get("https://files.example/dl/1").mock(
        return_value=httpx.Response(200, content=b"hello", headers={"Content-Type": "text/plain"})
    )
    g, _, _ = client()
    data, ctype = await g.download(HOME, "/me/drive/items/1/content")
    assert data == b"hello"
    assert ctype == "text/plain"
    assert "Authorization" not in dl.calls[0].request.headers

    with pytest.raises(GraphError) as exc:
        await g.download(HOME, "/me/drive/items/1/content", max_bytes=3)
    assert exc.value.error["code"] == "too_large"


@respx.mock
async def test_mail_attachment_upload_session_sends_no_authorization():
    create = respx.post(f"{G}/me/messages/m1/attachments/createUploadSession").mock(
        return_value=httpx.Response(
            200, json={"uploadUrl": "https://outlook.example/upload/abc", "nextExpectedRanges": []}
        )
    )
    put = respx.put("https://outlook.example/upload/abc").mock(
        side_effect=[
            httpx.Response(200, json={"nextExpectedRanges": ["4-"]}),
            httpx.Response(201, headers={"Location": "https://outlook.example/att/1"}),
        ]
    )
    g, _, _ = client()
    data = b"12345678"
    result = await g.upload_session(
        HOME,
        "/me/messages/m1/attachments/createUploadSession",
        data,
        body={"AttachmentItem": {"attachmentType": "file", "name": "a.txt", "size": 8}},
        chunk_size=4,
    )
    assert create.calls[0].request.headers["Authorization"].startswith("Bearer ")
    assert put.call_count == 2
    for call in put.calls:
        assert "Authorization" not in call.request.headers
    ranges = [c.request.headers["Content-Range"] for c in put.calls]
    assert ranges == ["bytes 0-3/8", "bytes 4-7/8"]
    assert result["status"] == 201
    assert result["location"] == "https://outlook.example/att/1"


@respx.mock
async def test_drive_upload_session_returns_item():
    respx.post(f"{G}/me/drive/root:/a.bin:/createUploadSession").mock(
        return_value=httpx.Response(200, json={"uploadUrl": "https://sp.example/up/1"})
    )
    put = respx.put("https://sp.example/up/1").mock(
        return_value=httpx.Response(201, json={"id": "item-1", "name": "a.bin"})
    )
    g, _, _ = client()
    result = await g.upload_session(HOME, "/me/drive/root:/a.bin:/createUploadSession", b"xy")
    assert result["item"]["id"] == "item-1"
    assert "Authorization" not in put.calls[0].request.headers


@respx.mock
async def test_poll_monitor_until_completed():
    mon = respx.get("https://monitor.example/op/1").mock(
        side_effect=[
            httpx.Response(202, json={"status": "inProgress"}),
            httpx.Response(200, json={"status": "completed", "resourceId": "r1"}),
        ]
    )
    g, _, sleeps = client()
    body = await g.poll_monitor(HOME, "https://monitor.example/op/1", interval=2)
    assert body["resourceId"] == "r1"
    assert sleeps.calls == [2]
    assert "Authorization" not in mon.calls[0].request.headers


@respx.mock
async def test_poll_monitor_failure():
    respx.get("https://monitor.example/op/2").mock(
        return_value=httpx.Response(200, json={"status": "failed", "error": {"code": "x"}})
    )
    g, _, _ = client()
    with pytest.raises(GraphError):
        await g.poll_monitor(HOME, "https://monitor.example/op/2")
