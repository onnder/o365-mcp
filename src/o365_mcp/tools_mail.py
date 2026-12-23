"""Mail tools (ticket 24): search, list, get and read attachments. Read-only.

Mail exists only in the home tenant; guests are skipped in fan-out (service ``mail``).
"""

from __future__ import annotations

import re
from typing import Any
from urllib.parse import quote

from mcp.server import MCPServer
from mcp.server.mcpserver.exceptions import ToolError

from .errors import TenantError
from .extract import MAX_CHARS_DEFAULT, Extracted, UnsupportedFormat
from .htmltext import body_text
from .selects import DEFAULT_SELECT
from .tenants import Tenant
from .toolkit import (
    READ,
    ToolContext,
    clamp_top,
    compact,
    extraction_error,
    iso_datetime,
    odata_quote,
    unsupported_error,
)

SERVICE = "mail"

# Folder names Graph accepts in place of an ID (mailFolder resource, "well-known names").
WELL_KNOWN_FOLDERS = frozenset(
    {
        "archive",
        "clutter",
        "conflicts",
        "conversationhistory",
        "deleteditems",
        "drafts",
        "inbox",
        "junkemail",
        "localfailures",
        "msgfolderroot",
        "outbox",
        "recoverableitemsdeletions",
        "scheduled",
        "searchfolders",
        "sentitems",
        "serverfailures",
        "syncissues",
    }
)
_ID_LIKE = re.compile(r"^[A-Za-z0-9_\-=+/]{30,}$")
_KINDS = {
    "fileattachment": "file",
    "itemattachment": "item",
    "referenceattachment": "reference",
}
# $orderby properties must also lead $filter (Graph answers InefficientFilter otherwise).
_EPOCH = "1900-01-01T00:00:00Z"


def seg(value: str) -> str:
    """URL-encode one path segment (Outlook IDs may contain ``/``, ``+`` and ``=``)."""
    return quote(value, safe="")


def attachment_kind(item: dict[str, Any]) -> str:
    odata_type = str(item.get("@odata.type", "")).rsplit(".", 1)[-1].lower()
    return _KINDS.get(odata_type, odata_type or "file")


def kql_phrase(query: str) -> str:
    """Whole KQL expression in double quotes, as Learn shows (``$search="from:a OR b"``)."""
    return '"' + query.replace("\\", "\\\\").replace('"', '\\"') + '"'


def not_found(tenant: Tenant, code: str, message: str) -> TenantError:
    return TenantError(
        {
            "tenant": tenant.label,
            "classification": "not_found",
            "code": code,
            "message": message,
        }
    )


def message_item(item: dict[str, Any]) -> dict[str, Any]:
    return compact(item)


def attachment_item(item: dict[str, Any]) -> dict[str, Any]:
    kind = attachment_kind(item)  # before compact() drops @odata.type
    return {**compact(item), "kind": kind}


def text_page(text: str, offset: int, max_chars: int) -> dict[str, Any]:
    """Slice fields for a text body: ``body``, ``total_chars``, ``truncated``, ``next_offset``."""
    page = Extracted(text, "text").page(offset=offset, max_chars=max_chars)
    out: dict[str, Any] = {
        "body": page["text"],
        "total_chars": page["total_chars"],
        "truncated": page["truncated"],
    }
    for key in ("offset", "next_offset"):
        if key in page:
            out[key] = page[key]
    return out


def register(mcp: MCPServer, ctx: ToolContext) -> None:
    """Register the mail tools on ``mcp``."""

    async def folder_path(t: Tenant, folder: str) -> str:
        """``/me/mailFolders/{id or well-known name}``; a display name is resolved first."""
        name = folder.strip()
        if not name:
            raise not_found(t, "folder_not_found", "empty folder name")
        if name.lower() in WELL_KNOWN_FOLDERS:
            return f"/me/mailFolders/{name.lower()}"
        if _ID_LIKE.match(name):
            return f"/me/mailFolders/{seg(name)}"
        items, _, _ = await ctx.rt.graph.get_page(
            t,
            "/me/mailFolders",
            params={
                "$filter": f"displayName eq {odata_quote(name)}",
                "$select": "id,displayName",
                "$top": "2",
            },
            service=SERVICE,
        )
        if not items:
            raise not_found(
                t,
                "folder_not_found",
                f"no top-level mail folder named '{name}'; use mail_list with folders=true "
                "to find its id",
            )
        return f"/me/mailFolders/{seg(items[0]['id'])}"

    @mcp.tool(name="mail_search", title="Search mail", annotations=READ)
    async def mail_search(
        query: str,
        folder: str | None = None,
        top: int | None = None,
        cursor: str | None = None,
        tenant: str | None = None,
    ) -> str:
        """Search messages in the home mailbox (Microsoft Search / KQL), newest first.

        Args:
            query: free text or KQL, e.g. `invoice`, `from:adele AND subject:budget`,
                `hasAttachments:true`, `received>=2026-01-01`.
            folder: limit to a folder (inbox, sentitems, drafts, archive, deleteditems,
                junkemail, a folder ID, or a top-level folder name); default all folders.
            top: page size, default 25, max 100 (search returns at most 1000 results).
            cursor: `next` from the previous result, to get the next page.
            tenant: primary domain or alias of the home tenant; default: every tenant
                with a mailbox (guests are skipped).

        Returns message summaries with `bodyPreview`; use mail_get for the full text.
        """
        if not query.strip():
            raise ToolError("query must not be empty")
        size = clamp_top(top)

        async def fetch(t: Tenant, link: str | None) -> tuple[list[dict[str, Any]], str | None]:
            path = "/me/messages"
            if folder and not link:
                path = f"{await folder_path(t, folder)}/messages"
            # No $orderby/$filter: Graph does not allow them together with $search.
            return await ctx.page(
                t,
                path,
                link,
                params={
                    "$search": kql_phrase(query),
                    "$select": DEFAULT_SELECT["message"],
                    "$top": str(size),
                },
                service=SERVICE,
                transform=message_item,
            )

        return await ctx.fan(service=SERVICE, fetch=fetch, tenant=tenant, cursor=cursor)

    @mcp.tool(name="mail_list", title="List mail or mail folders", annotations=READ)
    async def mail_list(
        folder: str | None = None,
        since: str | None = None,
        unread_only: bool = False,
        folders: bool = False,
        top: int | None = None,
        cursor: str | None = None,
        tenant: str | None = None,
    ) -> str:
        """List messages of a folder, newest first, or the mail folders themselves.

        Args:
            folder: inbox (default), sentitems, drafts, archive, deleteditems, junkemail,
                a folder ID, or a top-level folder name. With `folders=true`: the parent
                whose child folders to list (default: top-level folders).
            since: only messages received at or after this ISO 8601 date or date-time (UTC
                if no offset is given).
            unread_only: only unread messages.
            folders: list mail folders (id, name, counts) instead of messages.
            top: page size, default 25, max 100.
            cursor: `next` from the previous result, to get the next page.
            tenant: primary domain or alias of the home tenant; default: every tenant
                with a mailbox (guests are skipped).
        """
        size = clamp_top(top)
        since_iso = iso_datetime(since, "since") if since else None

        async def fetch(t: Tenant, link: str | None) -> tuple[list[dict[str, Any]], str | None]:
            if folders:
                path = "/me/mailFolders"
                if folder and not link:
                    path = f"{await folder_path(t, folder)}/childFolders"
                return await ctx.page(
                    t,
                    path,
                    link,
                    params={"$select": DEFAULT_SELECT["mailFolder"], "$top": str(size)},
                    service=SERVICE,
                )
            path = "/me/mailFolders/inbox/messages"
            if folder and not link:
                path = f"{await folder_path(t, folder)}/messages"
            clauses = []
            if since_iso or unread_only:
                clauses.append(f"receivedDateTime ge {since_iso or _EPOCH}")
            if unread_only:
                clauses.append("isRead eq false")
            params = {
                "$select": DEFAULT_SELECT["message"],
                "$orderby": "receivedDateTime desc",
                "$top": str(size),
            }
            if clauses:
                params["$filter"] = " and ".join(clauses)
            return await ctx.page(
                t, path, link, params=params, service=SERVICE, transform=message_item
            )

        return await ctx.fan(service=SERVICE, fetch=fetch, tenant=tenant, cursor=cursor)

    @mcp.tool(name="mail_get", title="Get a message", annotations=READ)
    async def mail_get(
        id: str,
        max_chars: int = MAX_CHARS_DEFAULT,
        offset: int = 0,
        tenant: str | None = None,
    ) -> str:
        """Get one message with its body as plain text and the list of its attachments.

        Args:
            id: message ID (from mail_search / mail_list).
            max_chars: maximum body characters returned (default 50000). When cut,
                `truncated` is true and `next_offset` gives the `offset` for the rest.
            offset: first body character to return.
            tenant: primary domain, alias or tenant ID; mail exists only in the home
                tenant (the default).

        Attachments carry `kind` (file, item, reference); read them with mail_read.
        """

        async def call(t: Tenant) -> dict[str, Any]:
            items, _, _ = await ctx.rt.graph.get_page(
                t,
                f"/me/messages/{seg(id)}",
                params={"$select": DEFAULT_SELECT["message_full"]},
                service=SERVICE,
            )
            raw = items[0]
            out = compact({k: v for k, v in raw.items() if k != "body"})
            out.update(text_page(body_text(raw.get("body")), offset, max_chars))
            if raw.get("hasAttachments"):
                atts, _, _ = await ctx.rt.graph.get_page(
                    t,
                    f"/me/messages/{seg(id)}/attachments",
                    params={"$select": DEFAULT_SELECT["attachment"]},
                    service=SERVICE,
                )
                out["attachments"] = [attachment_item(a) for a in atts]
            return out

        return await ctx.one(service=SERVICE, tenant=tenant, call=call, home_only=True)

    @mcp.tool(name="mail_read", title="Read a mail attachment as text", annotations=READ)
    async def mail_read(
        message_id: str,
        attachment_id: str,
        max_chars: int = MAX_CHARS_DEFAULT,
        offset: int = 0,
        pages: str | None = None,
        sheet: str | None = None,
        tenant: str | None = None,
    ) -> str:
        """Extract the text of a message attachment (pdf, docx, xlsx, pptx, text, eml, ...).

        Args:
            message_id: message ID.
            attachment_id: attachment ID (from mail_get).
            max_chars: maximum characters returned (default 50000). When cut, `truncated`
                is true and `next_offset` gives the `offset` for the rest.
            offset: first character to return.
            pages: PDF page selection such as `1-3,5`.
            sheet: spreadsheet sheet name (default: all sheets).
            tenant: primary domain, alias or tenant ID; mail exists only in the home
                tenant (the default).

        Attachments over 50 MB are refused. Item attachments (attached messages) are read
        as .eml. Reference attachments are links: open the link with the files tools.
        """

        async def call(t: Tenant) -> dict[str, Any]:
            base = f"/me/messages/{seg(message_id)}/attachments/{seg(attachment_id)}"
            meta = await ctx.rt.graph.get_json(
                t, base, params={"$select": DEFAULT_SELECT["attachment"]}, service=SERVICE
            )
            kind = attachment_kind(meta)
            name = meta.get("name")
            if kind == "reference":
                err = extraction_error(
                    t,
                    "reference_attachment",
                    f"'{name or attachment_id}' is a link to a cloud file, not file content",
                )
                err.error["hint"] = (
                    "Open the link with the files tools (e.g. files_read with the URL), "
                    "or ask the user for access."
                )
                raise err
            content_type = meta.get("contentType")
            if kind == "item":
                name = name or "attached-item"
                if not name.lower().endswith(".eml"):
                    name += ".eml"
                content_type = "message/rfc822"
            try:
                out = await ctx.download_text(
                    t,
                    f"{base}/$value",
                    name=name,
                    content_type=content_type,
                    size=meta.get("size"),
                    offset=offset,
                    max_chars=max_chars,
                    pages=pages,
                    sheet=sheet,
                    service=SERVICE,
                )
            except UnsupportedFormat as exc:
                raise unsupported_error(t, exc) from exc
            return {"name": meta.get("name"), "kind": kind, "size": meta.get("size"), **out}

        return await ctx.one(service=SERVICE, tenant=tenant, call=call, home_only=True)
