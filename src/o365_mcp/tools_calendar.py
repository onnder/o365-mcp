"""Calendar tools (ticket 27): list events (calendarView), list calendars, get an event.

Calendar exists only in the home tenant; guests are skipped in fan-out (service
``calendar``).

Time zones: ``Prefer: outlook.timezone`` accepts Windows names and only a short list of
IANA names (Europe/Bratislava is not among them), so Graph is always asked for UTC and
start/end are converted here with ``zoneinfo``. That makes every IANA name work and keeps
daylight saving correct. All-day events are returned unconverted (they are dates, not
instants).
"""

from __future__ import annotations

import datetime as dt
from typing import Any
from urllib.parse import quote
from zoneinfo import ZoneInfo

from mcp.server import MCPServer
from mcp.server.mcpserver.exceptions import ToolError

from .extract import MAX_CHARS_DEFAULT, Extracted
from .htmltext import body_text
from .selects import DEFAULT_SELECT
from .tenants import Tenant
from .toolkit import READ, ToolContext, clamp_top, compact

SERVICE = "calendar"
DEFAULT_RANGE = dt.timedelta(days=7)
GRAPH_TZ_HEADER = {"Prefer": 'outlook.timezone="UTC"'}
LIST_SELECT = DEFAULT_SELECT["event"]  # includes isAllDay (all-day events stay unconverted)


def seg(value: str) -> str:
    return quote(value, safe="")


def parse_zone(name: str) -> ZoneInfo:
    """IANA time zone name -> ZoneInfo, or a ToolError."""
    try:
        return ZoneInfo(name.strip())
    except (KeyError, ValueError, OSError) as exc:
        raise ToolError(
            f"timezone: unknown IANA time zone '{name}' (e.g. UTC, Europe/Bratislava)"
        ) from exc


def parse_when(value: str, name: str, zone: ZoneInfo) -> dt.datetime:
    """ISO 8601 date / date-time -> aware UTC datetime.

    A date or a time without offset is read in ``zone``; an explicit offset wins.
    """
    text = value.strip().replace("Z", "+00:00")
    try:
        parsed = (
            dt.datetime.combine(dt.date.fromisoformat(text), dt.time())
            if len(text) == 10
            else dt.datetime.fromisoformat(text)
        )
    except ValueError as exc:
        raise ToolError(f"{name}: expected ISO 8601 date or date-time, got '{value}'") from exc
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=zone)
    return parsed.astimezone(dt.UTC)


def graph_utc(value: dt.datetime) -> str:
    return value.astimezone(dt.UTC).strftime("%Y-%m-%dT%H:%M:%SZ")


def _localize(point: Any, zone: ZoneInfo, zone_name: str) -> Any:
    """Graph dateTimeTimeZone in UTC -> same shape in ``zone``."""
    if not isinstance(point, dict) or str(point.get("timeZone", "")).upper() != "UTC":
        return point
    raw = str(point.get("dateTime", ""))
    try:
        moment = dt.datetime.fromisoformat(raw[:26]).replace(tzinfo=dt.UTC)
    except ValueError:
        return point
    local = moment.astimezone(zone).replace(tzinfo=None, microsecond=0)
    return {"dateTime": local.isoformat(), "timeZone": zone_name}


def event_item(zone: ZoneInfo, zone_name: str):
    def transform(item: dict[str, Any]) -> dict[str, Any]:
        out = dict(item)
        if not out.get("isAllDay"):
            for key in ("start", "end"):
                if key in out:
                    out[key] = _localize(out[key], zone, zone_name)
        return compact(out)

    return transform


def register(mcp: MCPServer, ctx: ToolContext) -> None:
    """Register the calendar tools on ``mcp``."""

    @mcp.tool(name="calendar_list", title="List calendar events or calendars", annotations=READ)
    async def calendar_list(
        start: str | None = None,
        end: str | None = None,
        calendar: str | None = None,
        calendars: bool = False,
        timezone: str = "UTC",
        top: int | None = None,
        cursor: str | None = None,
        tenant: str | None = None,
    ) -> str:
        """List events in a time range (recurring events expanded), or list the calendars.

        Args:
            start: range start, ISO 8601 date or date-time; default now. A value without
                offset is read in `timezone`.
            end: range end, same format; default `start` + 7 days.
            calendar: calendar ID (from `calendars=true`); default: the primary calendar.
            calendars: list the calendars (id, name, owner) instead of events.
            timezone: IANA time zone name (UTC, Europe/Bratislava, America/New_York, ...)
                used to read `start`/`end` and to show event times. Windows names are not
                accepted.
            top: page size, default 25, max 100.
            cursor: `next` from the previous result, to get the next page.
            tenant: primary domain or alias of the home tenant; default: all tenants with a
                calendar (guests are skipped).

        Events are ordered by start time; `start`/`end` are `{dateTime, timeZone}` in
        `timezone` (all-day events keep the values Graph returns).
        """
        zone = parse_zone(timezone)
        size = clamp_top(top)

        if calendars:

            async def fetch_calendars(
                t: Tenant, link: str | None
            ) -> tuple[list[dict[str, Any]], str | None]:
                return await ctx.page(
                    t,
                    "/me/calendars",
                    link,
                    params={"$select": DEFAULT_SELECT["calendar"], "$top": str(size)},
                    service=SERVICE,
                )

            return await ctx.fan(
                service=SERVICE, fetch=fetch_calendars, tenant=tenant, cursor=cursor
            )

        now = dt.datetime.now(dt.UTC)
        begin = parse_when(start, "start", zone) if start else now
        finish = parse_when(end, "end", zone) if end else begin + DEFAULT_RANGE
        if finish <= begin:
            raise ToolError("end must be after start")
        transform = event_item(zone, timezone.strip())

        async def fetch(t: Tenant, link: str | None) -> tuple[list[dict[str, Any]], str | None]:
            path = f"/me/calendars/{seg(calendar)}/calendarView" if calendar else "/me/calendarView"
            return await ctx.page(
                t,
                path,
                link,
                params={
                    "startDateTime": graph_utc(begin),
                    "endDateTime": graph_utc(finish),
                    "$orderby": "start/dateTime",
                    "$select": LIST_SELECT,
                    "$top": str(size),
                },
                service=SERVICE,
                headers=GRAPH_TZ_HEADER,
                transform=transform,
            )

        return await ctx.fan(service=SERVICE, fetch=fetch, tenant=tenant, cursor=cursor)

    @mcp.tool(name="calendar_get", title="Get a calendar event", annotations=READ)
    async def calendar_get(
        id: str,
        timezone: str = "UTC",
        max_chars: int = MAX_CHARS_DEFAULT,
        offset: int = 0,
        tenant: str | None = None,
    ) -> str:
        """Get one event with attendees, location, recurrence and the body as plain text.

        Args:
            id: event ID (from calendar_list).
            timezone: IANA time zone name used to show start/end (default UTC).
            max_chars: maximum body characters returned (default 50000). When cut,
                `truncated` is true and `next_offset` gives the `offset` for the rest.
            offset: first body character to return.
            tenant: primary domain, alias or tenant ID; calendar exists only in the home
                tenant (default).
        """
        zone = parse_zone(timezone)
        transform = event_item(zone, timezone.strip())

        async def call(t: Tenant) -> dict[str, Any]:
            items, _, _ = await ctx.rt.graph.get_page(
                t,
                f"/me/events/{seg(id)}",
                params={"$select": DEFAULT_SELECT["event_full"]},
                service=SERVICE,
                headers=GRAPH_TZ_HEADER,
            )
            raw = items[0]
            out = transform({k: v for k, v in raw.items() if k != "body"})
            page = Extracted(body_text(raw.get("body")), "text").page(
                offset=offset, max_chars=max_chars
            )
            out["body"] = page["text"]
            out["total_chars"] = page["total_chars"]
            out["truncated"] = page["truncated"]
            for key in ("offset", "next_offset"):
                if key in page:
                    out[key] = page[key]
            return out

        return await ctx.one(service=SERVICE, tenant=tenant, call=call, home_only=True)
