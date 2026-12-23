"""Teams and chats read tools (ticket 25).

Graph v1.0 facts these tools rely on (verified on Microsoft Learn):

* ``/me/joinedTeams``: no OData query parameters at all (no ``$select``/``$top``); only
  id, displayName, description, isArchived and tenantId are populated.
* ``/teams/{id}/channels``: supports ``$filter`` and ``$select`` only (no ``$top``).
* ``/teams/{t}/channels/{c}/messages``: ``$top`` (max 50) and ``$expand=replies`` only;
  no ``$filter``/``$orderby``/``$select``. Needs ``ChannelMessage.Read.All`` (Tier B,
  admin consent; ``ChannelMessage.ReadWrite`` is not enough), which a guest tenant may not
  have consented.
* ``/me/chats``: ``$top`` (max 50), ``$expand`` (members, lastMessagePreview) and
  ``$orderby=lastMessagePreview/createdDateTime desc``.
* ``/me/chats/{id}/messages``: ``$top`` (max 50), ``$orderby`` (lastModifiedDateTime or
  createdDateTime, desc only) and ``$filter`` on the same property as ``$orderby``.
"""

from __future__ import annotations

from typing import Any
from urllib.parse import quote

from mcp.server import MCPServer
from mcp.server.mcpserver.exceptions import ToolError

from .htmltext import body_text
from .selects import DEFAULT_SELECT
from .tenants import Tenant
from .toolkit import (
    READ,
    ToolContext,
    clamp_top,
    compact,
    iso_datetime,
)

MESSAGES_MAX_TOP = 50  # channel messages and chats: Graph hard limit per page


def _q(value: str) -> str:
    return quote(value, safe="")


def _require_tenant(tenant: str | None) -> str:
    if not tenant:
        raise ToolError("`tenant` is required: team, channel and chat IDs are tenant-specific")
    return tenant


def _sender(identity_set: dict[str, Any] | None) -> str | None:
    """chatMessageFromIdentitySet -> display name of the user, app or device."""
    if not identity_set:
        return None
    for kind in ("user", "application", "device"):
        who = identity_set.get(kind)
        if who:
            return who.get("displayName") or who.get("id")
    return None


def shape_message(msg: dict[str, Any]) -> dict[str, Any]:
    """Compact chatMessage: body as text, sender flattened, slim attachments."""
    deleted = bool(msg.get("deletedDateTime"))
    out: dict[str, Any] = {
        "id": msg.get("id"),
        "messageType": msg.get("messageType"),
        "createdDateTime": msg.get("createdDateTime"),
        "lastModifiedDateTime": msg.get("lastModifiedDateTime"),
        "deletedDateTime": msg.get("deletedDateTime"),
        "from": _sender(msg.get("from")),
        "subject": msg.get("subject"),
        "replyToId": msg.get("replyToId"),
        "body": None if deleted else body_text(msg.get("body")),
        "attachments": [
            compact({k: a.get(k) for k in ("name", "contentType", "contentUrl")})
            for a in msg.get("attachments") or []
        ],
        "mentions": [
            m.get("mentionText") or _sender(m.get("mentioned")) for m in msg.get("mentions") or []
        ],
        "webUrl": msg.get("webUrl"),
    }
    if "replies" in msg:
        out["replies"] = [shape_message(r) for r in msg.get("replies") or []]
    return compact(out)


def _shape_preview(preview: dict[str, Any] | None) -> dict[str, Any] | None:
    if not preview:
        return None
    deleted = bool(preview.get("isDeleted"))
    return compact(
        {
            "id": preview.get("id"),
            "createdDateTime": preview.get("createdDateTime"),
            "messageType": preview.get("messageType"),
            "from": _sender(preview.get("from")),
            "isDeleted": True if deleted else None,
            "body": None if deleted else body_text(preview.get("body")),
        }
    )


def _shape_chat(chat: dict[str, Any]) -> dict[str, Any]:
    keys = DEFAULT_SELECT["chat"].split(",")
    out = {k: chat.get(k) for k in keys}
    out["lastMessagePreview"] = _shape_preview(chat.get("lastMessagePreview"))
    return compact(out)


def _since_ok(msg: dict[str, Any], since: str) -> bool:
    """ISO-8601 UTC strings compare lexicographically once normalized to ``...Z``."""
    stamps = [msg.get("lastModifiedDateTime"), msg.get("createdDateTime")]
    stamps += [r.get("lastModifiedDateTime") for r in msg.get("replies") or []]
    return any(_norm(s) >= since for s in stamps if s)


def _norm(stamp: str) -> str:
    """``2026-01-02T03:04:05.123Z`` -> ``2026-01-02T03:04:05Z`` (drop fractions)."""
    return stamp.split(".", 1)[0].rstrip("Z") + "Z"


def register(mcp: MCPServer, ctx: ToolContext) -> None:
    """Register the teams/chats tools on ``mcp``."""

    @mcp.tool(name="teams_list", title="Teams or channels", annotations=READ)
    async def teams_list(
        team: str | None = None,
        tenant: str | None = None,
        top: int | None = None,
        cursor: str | None = None,
    ) -> str:
        """List the teams the signed-in user has joined, or the channels of one team.

        Without `team`: joined teams (`/me/joinedTeams`) in every available tenant, each
        item tagged with `tenant`. With `team`: the channels of that team (private and
        shared channels only if the user is a member); `tenant` is then required.

        Args:
            team: team ID (from a previous `teams_list`); lists its channels. Needs `tenant`.
            tenant: primary domain, alias or tenant ID; omit to query all available
                tenants (not allowed together with `team`).
            top: maximum number of items returned per tenant, default 25, max 100. Graph
                does not page these two endpoints, so `top` only truncates the list.
            cursor: `next` from the previous result, to get the next page.
        """
        limit = clamp_top(top)
        team_id = team.strip() if team else None
        if team_id:
            _require_tenant(tenant)
        path = f"/teams/{_q(team_id)}/channels" if team_id else "/me/joinedTeams"
        # joinedTeams accepts no query parameters; channels accept $select/$filter only.
        params = {"$select": DEFAULT_SELECT["channel"]} if team_id else None

        async def fetch(t: Tenant, link: str | None) -> tuple[list[dict[str, Any]], str | None]:
            items, nl = await ctx.page(t, path, link, params=params, service="teams")
            return items[:limit], nl

        return await ctx.fan(service="teams", fetch=fetch, tenant=tenant, cursor=cursor)

    @mcp.tool(name="teams_read", title="Channel messages", annotations=READ)
    async def teams_read(
        team: str,
        channel: str,
        tenant: str | None = None,
        since: str | None = None,
        replies: bool = False,
        top: int | None = None,
        cursor: str | None = None,
    ) -> str:
        """Read the messages of a Teams channel, newest activity first.

        Bodies are converted from HTML to plain text. Requires the admin-only scope
        `ChannelMessage.Read.All` (Tier B); where it is not consented (typical for a
        guest tenant) the call fails with classification `scope_unavailable`.

        Args:
            team: team ID (`teams_list`).
            channel: channel ID, e.g. `19:...@thread.tacv2` (`teams_list` with `team`).
            tenant: primary domain, alias or tenant ID the team belongs to (required;
                IDs are tenant-specific).
            since: ISO 8601 date or date-time; keep only messages created or modified at or
                after it. Graph cannot filter channel messages, so this is applied to each
                fetched page here. Without `replies`, only the root message's own
                timestamps are compared, so a thread whose only news is a new reply is
                dropped; set `replies=true` to include such threads.
            replies: also fetch and return the replies of each message (`$expand=replies`,
                up to 200 per message), converted the same way.
            top: root messages per page, default 25, Graph maximum 50.
            cursor: `next` from the previous result, to get the next page.
        """
        _require_tenant(tenant)
        cutoff = iso_datetime(since, "since") if since else None
        limit = min(clamp_top(top), MESSAGES_MAX_TOP)
        path = f"/teams/{_q(team)}/channels/{_q(channel)}/messages"
        params: dict[str, Any] = {"$top": limit}
        if replies:
            params["$expand"] = "replies"

        async def fetch(t: Tenant, link: str | None) -> tuple[list[dict[str, Any]], str | None]:
            raw, nl, _ = await ctx.rt.graph.get_page(
                t, path, params=params, next_link=link, service="teams"
            )
            if not replies:
                raw = [{k: v for k, v in m.items() if k != "replies"} for m in raw]
            if cutoff is None:
                return [shape_message(m) for m in raw], nl
            kept = [m for m in raw if _since_ok(m, cutoff)]
            # Pages come newest chain activity first: with replies loaded, a page without
            # any recent activity means the rest is older too.
            if replies and not kept:
                nl = None
            return [shape_message(m) for m in kept], nl

        return await ctx.fan(service="teams", fetch=fetch, tenant=tenant, cursor=cursor)

    @mcp.tool(name="chats_list", title="Chats", annotations=READ)
    async def chats_list(
        tenant: str | None = None,
        top: int | None = None,
        cursor: str | None = None,
    ) -> str:
        """List the signed-in user's chats (1:1, group, meeting), most recent first.

        Each chat carries a `lastMessagePreview` (sender, time, text). Runs in every
        available tenant unless `tenant` is given; items are tagged with `tenant`.
        Member lists are not included (Graph returns at most 25 members and the call
        gets slow); read `chats_read` for who writes.

        Args:
            tenant: primary domain, alias or tenant ID; omit to query all available tenants.
            top: chats per tenant and page, default 25, Graph maximum 50.
            cursor: `next` from the previous result, to get the next page.
        """
        params = {
            "$top": min(clamp_top(top), MESSAGES_MAX_TOP),
            "$expand": "lastMessagePreview",
            "$orderby": "lastMessagePreview/createdDateTime desc",
        }

        async def fetch(t: Tenant, link: str | None) -> tuple[list[dict[str, Any]], str | None]:
            return await ctx.page(
                t, "/me/chats", link, params=params, service="chats", transform=_shape_chat
            )

        return await ctx.fan(service="chats", fetch=fetch, tenant=tenant, cursor=cursor)

    @mcp.tool(name="chats_read", title="Chat messages", annotations=READ)
    async def chats_read(
        chat: str,
        tenant: str | None = None,
        since: str | None = None,
        top: int | None = None,
        cursor: str | None = None,
    ) -> str:
        """Read the messages of one chat, most recently modified first.

        Bodies are converted from HTML to plain text.

        Args:
            chat: chat ID, e.g. `19:...@thread.v2` (`chats_list`).
            tenant: primary domain, alias or tenant ID the chat belongs to (required).
            since: ISO 8601 date or date-time; only messages modified after it
                (`$filter=lastModifiedDateTime gt ...` with the matching `$orderby`).
            top: messages per page, default 25, Graph maximum 50.
            cursor: `next` from the previous result, to get the next page.
        """
        _require_tenant(tenant)
        cutoff = iso_datetime(since, "since") if since else None
        params: dict[str, Any] = {
            "$top": min(clamp_top(top), MESSAGES_MAX_TOP),
            "$orderby": "lastModifiedDateTime desc",
        }
        if cutoff:
            # Graph ignores $filter unless $orderby names the same property.
            params["$filter"] = f"lastModifiedDateTime gt {cutoff}"
        path = f"/me/chats/{_q(chat)}/messages"

        async def fetch(t: Tenant, link: str | None) -> tuple[list[dict[str, Any]], str | None]:
            items, nl = await ctx.page(
                t, path, link, params=params, service="chats", transform=shape_message
            )
            if cutoff:  # belt and braces: Graph silently ignores a mismatching $filter
                items = [m for m in items if _norm(m.get("lastModifiedDateTime", "")) > cutoff]
            return items, nl

        return await ctx.fan(service="chats", fetch=fetch, tenant=tenant, cursor=cursor)
