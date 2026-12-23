"""Calendar tools through the MCP protocol with respx mocks. Fictitious data only."""

from __future__ import annotations

import datetime as dt
import json

import httpx
import pytest
import respx
from conftest import GUEST_DOMAIN, logged_in_state, make_config
from mcp import Client
from mcp.types import TextContent

from o365_mcp.runtime import build_runtime
from o365_mcp.server import create_server

G = "https://graph.microsoft.com/v1.0"
BRATISLAVA = "Europe/Bratislava"
TOOLS = {"calendar_list": {}, "calendar_get": {"id": "e1"}}


def server(world, paths):
    rt = build_runtime(paths.config, config=make_config(), app_factory=world.factory, cache=1)
    return create_server(rt, auto_discover=False)


def text(result) -> str:
    block = result.content[0]
    assert isinstance(block, TextContent)
    return block.text


def payload(result) -> dict:
    return json.loads(text(result))


async def call(world, paths, name, args):
    async with Client(server(world, paths)) as c:
        return await c.call_tool(name, args)


def page(items, next_link=None):
    body: dict = {"value": items}
    if next_link:
        body["@odata.nextLink"] = next_link
    return httpx.Response(200, json=body)


def event(start="2026-01-15T08:00:00.0000000", end="2026-01-15T09:00:00.0000000", **kw):
    return {
        "id": "e1",
        "subject": "Planning",
        "start": {"dateTime": start, "timeZone": "UTC"},
        "end": {"dateTime": end, "timeZone": "UTC"},
        "@odata.etag": "W/x",
        **kw,
    }


@pytest.fixture
def logged_in(store):
    logged_in_state(store)


# --- registration ---------------------------------------------------------------------------


async def test_tools_registered_read_only(world, paths, store):
    async with Client(server(world, paths)) as c:
        tools = {t.name: t for t in (await c.list_tools()).tools}
    for name in TOOLS:
        tool = tools[name]
        assert tool.annotations is not None and tool.annotations.read_only_hint is True
        assert tool.description
    assert set(tools["calendar_list"].input_schema["properties"]) == {
        "start",
        "end",
        "calendar",
        "calendars",
        "timezone",
        "top",
        "cursor",
        "tenant",
    }


@respx.mock
@pytest.mark.parametrize("name", sorted(TOOLS))
async def test_explicit_guest_tenant_is_an_error(world, paths, logged_in, name):
    res = await call(world, paths, name, {**TOOLS[name], "tenant": GUEST_DOMAIN})
    assert res.is_error
    assert "service_unavailable_for_guest" in text(res)


# --- calendar_list --------------------------------------------------------------------------


@respx.mock
async def test_list_default_range_is_now_plus_seven_days(world, paths, logged_in):
    route = respx.get(f"{G}/me/calendarView").mock(return_value=page([event()]))
    before = dt.datetime.now(dt.UTC).replace(microsecond=0)
    body = payload(await call(world, paths, "calendar_list", {}))
    after = dt.datetime.now(dt.UTC)
    req = route.calls[0].request
    start = dt.datetime.fromisoformat(req.url.params["startDateTime"])
    end = dt.datetime.fromisoformat(req.url.params["endDateTime"])
    assert before <= start <= after
    assert end - start == dt.timedelta(days=7)
    assert req.url.params["startDateTime"].endswith("Z")
    assert req.url.params["$orderby"] == "start/dateTime"
    assert req.url.params["$top"] == "25"
    assert "attendees" in req.url.params["$select"]
    assert req.headers["Prefer"] == 'outlook.timezone="UTC"'
    assert req.method == "GET"
    assert body["items"][0]["subject"] == "Planning"
    assert "@odata.etag" not in body["items"][0]
    assert body["skipped"] == [{"tenant": GUEST_DOMAIN, "reason": "service_unavailable_for_guest"}]


@respx.mock
@pytest.mark.parametrize(
    ("start", "end", "want_start", "want_end"),
    [
        # winter: CET = UTC+1
        ("2026-01-15T09:00", "2026-01-15T17:30", "2026-01-15T08:00:00Z", "2026-01-15T16:30:00Z"),
        # summer: CEST = UTC+2
        ("2026-07-15T09:00", "2026-07-15T17:30", "2026-07-15T07:00:00Z", "2026-07-15T15:30:00Z"),
        # dates mean local midnight
        ("2026-07-15", "2026-07-16", "2026-07-14T22:00:00Z", "2026-07-15T22:00:00Z"),
        # an explicit offset or Z wins over the time zone
        (
            "2026-07-15T09:00:00Z",
            "2026-07-15T18:00:00+05:00",
            "2026-07-15T09:00:00Z",
            "2026-07-15T13:00:00Z",
        ),
    ],
)  # fmt: skip
async def test_list_converts_range_from_timezone_to_utc(
    world, paths, logged_in, start, end, want_start, want_end
):
    route = respx.get(f"{G}/me/calendarView").mock(return_value=page([]))
    args = {"start": start, "end": end, "timezone": BRATISLAVA}
    await call(world, paths, "calendar_list", args)
    params = route.calls[0].request.url.params
    assert params["startDateTime"] == want_start
    assert params["endDateTime"] == want_end
    # Graph is asked for UTC regardless of the display zone (IANA names are not all accepted)
    assert route.calls[0].request.headers["Prefer"] == 'outlook.timezone="UTC"'


@respx.mock
async def test_list_shows_times_in_requested_timezone_with_dst(world, paths, logged_in):
    respx.get(f"{G}/me/calendarView").mock(
        return_value=page(
            [
                event("2026-01-15T08:00:00.0000000", "2026-01-15T09:30:00.0000000"),
                event("2026-07-15T07:00:00.0000000", "2026-07-15T08:30:00.0000000", id="e2"),
            ]
        )
    )
    items = payload(
        await call(
            world,
            paths,
            "calendar_list",
            {"start": "2026-01-01", "end": "2026-12-31", "timezone": BRATISLAVA},
        )
    )["items"]
    assert items[0]["start"] == {"dateTime": "2026-01-15T09:00:00", "timeZone": BRATISLAVA}
    assert items[0]["end"] == {"dateTime": "2026-01-15T10:30:00", "timeZone": BRATISLAVA}
    assert items[1]["start"] == {"dateTime": "2026-07-15T09:00:00", "timeZone": BRATISLAVA}


@respx.mock
async def test_list_keeps_utc_by_default_and_all_day_events_untouched(world, paths, logged_in):
    respx.get(f"{G}/me/calendarView").mock(
        return_value=page(
            [
                event(),
                event("2026-07-15T00:00:00.0000000", "2026-07-16T00:00:00.0000000", isAllDay=True),
            ]
        )
    )
    utc = payload(await call(world, paths, "calendar_list", {"start": "2026-01-01"}))["items"]
    assert utc[0]["start"] == {"dateTime": "2026-01-15T08:00:00", "timeZone": "UTC"}
    respx.get(f"{G}/me/calendarView").mock(
        return_value=page(
            [event("2026-07-15T00:00:00.0000000", "2026-07-16T00:00:00.0000000", isAllDay=True)]
        )
    )
    day = payload(
        await call(world, paths, "calendar_list", {"start": "2026-07-01", "timezone": "Asia/Tokyo"})
    )["items"][0]
    assert day["start"]["dateTime"] == "2026-07-15T00:00:00.0000000"
    assert day["start"]["timeZone"] == "UTC"


@pytest.mark.parametrize(
    "args",
    [
        {"timezone": "Mars/Olympus"},
        {"timezone": "W. Europe Standard Time"},
        {"timezone": ""},
        {"timezone": "../../etc/passwd"},
        {"start": "tomorrow"},
        {"end": "2026-13-45"},
        {"start": "2026-02-01", "end": "2026-01-01"},
    ],
)
async def test_list_invalid_arguments_are_tool_errors(world, paths, logged_in, args):
    res = await call(world, paths, "calendar_list", args)
    assert res.is_error
    assert "timezone" in text(res) or "start" in text(res) or "end" in text(res)


async def test_get_invalid_timezone_is_a_tool_error(world, paths, logged_in):
    res = await call(world, paths, "calendar_get", {"id": "e1", "timezone": "Nowhere/City"})
    assert res.is_error and "timezone" in text(res)


@respx.mock
async def test_list_other_calendar_and_top_clamp(world, paths, logged_in):
    route = respx.get(f"{G}/me/calendars/cal%2F1%3D/calendarView").mock(return_value=page([]))
    await call(world, paths, "calendar_list", {"calendar": "cal/1=", "top": 1000})
    req = route.calls[0].request
    assert req.url.params["$top"] == "100"


@respx.mock
async def test_list_calendars(world, paths, logged_in):
    route = respx.get(f"{G}/me/calendars").mock(
        return_value=page(
            [{"id": "c1", "name": "Calendar", "isDefaultCalendar": True, "canEdit": True}]
        )
    )
    view = respx.get(f"{G}/me/calendarView").mock(return_value=page([]))
    body = payload(await call(world, paths, "calendar_list", {"calendars": True}))
    params = route.calls[0].request.url.params
    assert "isDefaultCalendar" in params["$select"] and "$orderby" not in params
    assert body["items"][0]["name"] == "Calendar"
    assert view.call_count == 0


@respx.mock
async def test_list_paging_keeps_prefer_header(world, paths, logged_in):
    nxt = (
        f"{G}/me/calendarView?startDateTime=2026-01-01T00:00:00Z"
        "&endDateTime=2026-01-08T00:00:00Z&$skiptoken=t"
    )
    respx.get(f"{G}/me/calendarView", params={"$skiptoken": "t"}).mock(
        return_value=page([event(id="e2")])
    )
    first_route = respx.get(f"{G}/me/calendarView").mock(return_value=page([event()], nxt))
    async with Client(server(world, paths)) as c:
        first = payload(await c.call_tool("calendar_list", {"start": "2026-01-01", "top": 1}))
        second = payload(
            await c.call_tool("calendar_list", {"cursor": first["next"], "start": "2026-01-01"})
        )
    assert first["next"] and first_route.call_count >= 1
    assert [i["id"] for i in second["items"]] == ["e2"]
    last = respx.calls.last.request
    assert last.headers["Prefer"] == 'outlook.timezone="UTC"'


# --- calendar_get ---------------------------------------------------------------------------


@respx.mock
async def test_get_converts_html_body_and_time(world, paths, logged_in):
    html = "<div><p>Agenda</p><ul><li>Budget</li><li>Hiring</li></ul></div>"
    route = respx.get(f"{G}/me/events/e1").mock(
        return_value=httpx.Response(
            200,
            json=event(
                body={"contentType": "html", "content": html},
                attendees=[
                    {"emailAddress": {"name": "Adele Vance", "address": "adele@contoso.com"}}
                ],
                location={"displayName": "Room 1"},
            ),
        )
    )
    body = payload(await call(world, paths, "calendar_get", {"id": "e1", "timezone": BRATISLAVA}))
    item = body["items"][0]
    req = route.calls[0].request
    assert req.headers["Prefer"] == 'outlook.timezone="UTC"'
    assert "body" in req.url.params["$select"] and "recurrence" in req.url.params["$select"]
    assert "Agenda" in item["body"] and "- Budget" in item["body"] and "<p>" not in item["body"]
    assert item["truncated"] is False
    assert item["start"] == {"dateTime": "2026-01-15T09:00:00", "timeZone": BRATISLAVA}
    assert item["attendees"][0]["emailAddress"]["name"] == "Adele Vance"
    assert item["tenant"] == "contoso.com"


@respx.mock
async def test_get_truncates_with_next_offset(world, paths, logged_in):
    respx.get(f"{G}/me/events/e1").mock(
        return_value=httpx.Response(
            200, json=event(body={"contentType": "text", "content": "abcdefghij" * 3})
        )
    )
    item = payload(await call(world, paths, "calendar_get", {"id": "e1", "max_chars": 10}))[
        "items"
    ][0]
    assert item["body"] == "abcdefghij" and item["truncated"] is True
    assert item["next_offset"] == 10 and item["total_chars"] == 30


@respx.mock
async def test_get_quotes_ids_in_the_path(world, paths, logged_in):
    route = respx.get(url__regex=rf"{G}/me/events/[^/?]+(\?.*)?$").mock(
        return_value=httpx.Response(200, json=event())
    )
    await call(world, paths, "calendar_get", {"id": "AAMk/ev+1="})
    assert route.calls[0].request.url.raw_path.startswith(b"/v1.0/me/events/AAMk%2Fev%2B1%3D?")
