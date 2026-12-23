"""Files and sites read tools (ticket 26): OneDrive / SharePoint drive items and sites.

Tools: ``files_search`` (Search API), ``files_list``, ``files_get``, ``files_read``,
``sites_list``, ``sites_get``. Object IDs are tenant-specific, so ID-based tools take an
explicit ``tenant`` (only OneDrive-of-the-user shortcuts default to the home tenant).
"""

from __future__ import annotations

import base64
from typing import Any
from urllib.parse import quote

import httpx
from mcp.server import MCPServer
from mcp.server.mcpserver.exceptions import ToolError

from .extract import MAX_CHARS_DEFAULT, UnsupportedFormat
from .htmltext import html_to_text
from .selects import DEFAULT_SELECT
from .tenants import Tenant
from .toolkit import (
    READ,
    ToolContext,
    clamp_top,
    compact,
    extraction_error,
    unsupported_error,
)

PDF_CONVERT_MAX_SOURCE_BYTES = 2 * 1024 * 1024  # Graph ?format=pdf limit (Learn)
SEARCH_LINK = "https://graph.microsoft.com/v1.0/search/query"


def drive_item(raw: dict[str, Any]) -> dict[str, Any]:
    """Compact driveItem: id, name, kind, size, webUrl, modified, driveId, path, mimeType."""
    parent = raw.get("parentReference") or {}
    folder = raw.get("folder")
    parent_path = parent.get("path")
    out: dict[str, Any] = {
        "id": raw.get("id"),
        "name": raw.get("name"),
        "kind": "folder" if folder is not None else "file",
        "size": raw.get("size"),
        "webUrl": raw.get("webUrl"),
        "lastModifiedDateTime": raw.get("lastModifiedDateTime"),
        "driveId": parent.get("driveId"),
        "parentPath": parent_path.split(":", 1)[-1] if parent_path else None,
        "mimeType": (raw.get("file") or {}).get("mimeType"),
    }
    if folder is not None:
        out["folder"] = folder.get("childCount", 0)
    return compact(out)


def drive_path(prefix: str, path: str | None, suffix: str = "") -> str:
    """``{prefix}/root[:/{path}:]{suffix}`` with quoted path segments."""
    clean = (path or "").strip().strip("/")
    if not clean:
        return f"{prefix}/root{suffix}"
    colon = (
        ":" if suffix else ""
    )  # `root:/path` addresses the item, `root:/path:/children` its children
    return f"{prefix}/root:/{quote(clean, safe='/')}{colon}{suffix}"


def share_id(url: str) -> str:
    """Sharing-URL encoding from Learn: ``u!`` + unpadded base64url of the URL."""
    return "u!" + base64.urlsafe_b64encode(url.strip().encode()).decode().rstrip("=")


def item_path(item: str | None, drive: str | None, url: str | None) -> tuple[str, bool]:
    """Graph path of one driveItem and whether the home tenant is a safe default.

    * ``url`` -> ``/shares/{u!...}/driveItem`` (tenant required);
    * ``drive`` + ``item`` (id) -> ``/drives/{drive}/items/{item}``;
    * ``item`` alone containing ``/`` or ``.`` -> a path in the user's OneDrive;
    * ``item`` alone otherwise -> an item id in the user's OneDrive.
    """
    if url:
        return f"/shares/{share_id(url)}/driveItem", False
    if not item:
        raise ToolError("give `item` (id or OneDrive path) or `url`")
    if drive:
        return f"/drives/{quote(drive, safe='')}/items/{quote(item, safe='')}", False
    if "/" in item or "." in item:
        return drive_path("/me/drive", item), True
    return f"/me/drive/items/{quote(item, safe='')}", True


def hit_item(hit: dict[str, Any]) -> dict[str, Any]:
    item = drive_item(hit.get("resource") or {})
    snippet = html_to_text(hit.get("summary"))
    if snippet:
        item["snippet"] = snippet
    return item


def register(mcp: MCPServer, ctx: ToolContext) -> None:
    """Register the files/sites tools on ``mcp``."""

    async def home_label(tenant: str | None) -> str | None:
        """Without tenant, OneDrive-of-the-user reads go to the home tenant only."""
        if tenant:
            return tenant
        await ctx.ready()
        home = ctx.rt.registry.home()
        if home is None:
            raise ToolError("home tenant unknown: run `o365-mcp login` first")
        return home.label

    async def metadata(t: Tenant, path: str) -> dict[str, Any]:
        _, _, body = await ctx.rt.graph.get_page(
            t, path, params={"$select": DEFAULT_SELECT["driveItem"]}
        )
        return body

    @mcp.tool(name="files_search", title="Search files", annotations=READ)
    async def files_search(
        query: str,
        tenant: str | None = None,
        top: int | None = None,
        cursor: str | None = None,
    ) -> str:
        """Search OneDrive and SharePoint files by keyword (Microsoft Search API,
        `driveItem`). Supports KQL such as `filetype:docx budget`. Also finds files
        shared with the user. Items: id, name, kind, size, webUrl,
        lastModifiedDateTime, driveId, parentPath, mimeType, snippet.

        Args:
            query: search text or KQL query.
            tenant: primary domain, alias or tenant ID; omit to query all available tenants.
            top: results per tenant, default 25, max 100.
            cursor: `next` from the previous result, to get the next page.
        """
        size = clamp_top(top)

        async def fetch(t: Tenant, link: str | None) -> tuple[list[dict[str, Any]], str | None]:
            start = 0
            if link:
                q = httpx.URL(link).params
                start = int(q.get("from", 0))
                size_ = int(q.get("size", size))
            else:
                size_ = size
            body = {
                "requests": [
                    {
                        "entityTypes": ["driveItem"],
                        "query": {"queryString": query},
                        "from": start,
                        "size": size_,
                    }
                ]
            }
            resp = await ctx.rt.graph.request(t, "POST", "/search/query", json=body)
            data = resp.json()
            items: list[dict[str, Any]] = []
            more = False
            for result in data.get("value", []):
                for container in result.get("hitsContainers", []):
                    items.extend(hit_item(h) for h in container.get("hits", []))
                    more = more or bool(container.get("moreResultsAvailable"))
            nxt = f"{SEARCH_LINK}?from={start + size_}&size={size_}" if more and items else None
            return items, nxt

        return await ctx.fan(service="files", fetch=fetch, tenant=tenant, cursor=cursor)

    @mcp.tool(name="files_list", title="List folder contents", annotations=READ)
    async def files_list(
        path: str | None = None,
        drive: str | None = None,
        site: str | None = None,
        tenant: str | None = None,
        top: int | None = None,
        cursor: str | None = None,
    ) -> str:
        """List the children of a folder. Default: the root of the user's OneDrive
        (home tenant only). Items: id, name, kind, size, webUrl, lastModifiedDateTime,
        driveId, parentPath, mimeType, folder (child count for folders).

        Args:
            path: folder path relative to the drive root, e.g. `Documents/Reports`.
            drive: drive ID (from `sites_get` or a search hit); requires `tenant`.
            site: site ID (default document library of that site); requires `tenant`.
            tenant: primary domain, alias or tenant ID; required with `drive` or `site`;
                otherwise defaults to the home tenant.
            top: items per page, default 25, max 100.
            cursor: `next` from the previous result, to get the next page.
        """
        if drive and site:
            raise ToolError("give either `drive` or `site`, not both")
        if (drive or site) and not tenant:
            raise ToolError("`tenant` is required with `drive` or `site`: IDs are tenant-specific")
        if drive:
            prefix = f"/drives/{quote(drive, safe='')}"
        elif site:
            prefix = f"/sites/{quote(site, safe=',')}/drive"
        else:
            prefix = "/me/drive"
            tenant = await home_label(tenant)
        graph_path = drive_path(prefix, path, "/children")
        params = {"$top": clamp_top(top), "$select": DEFAULT_SELECT["driveItem"]}

        async def fetch(t: Tenant, link: str | None) -> tuple[list[dict[str, Any]], str | None]:
            return await ctx.page(t, graph_path, link, params=params, transform=drive_item)

        return await ctx.fan(service="files", fetch=fetch, tenant=tenant, cursor=cursor)

    @mcp.tool(name="files_get", title="Get file metadata", annotations=READ)
    async def files_get(
        item: str | None = None,
        drive: str | None = None,
        url: str | None = None,
        tenant: str | None = None,
    ) -> str:
        """Metadata of one file or folder (driveItem).

        Address it one of three ways:
        * `drive` + `item` (item ID), with `tenant`;
        * `item` alone: a path in the user's OneDrive when it contains `/` or a dot
          (`Documents/plan.docx`), otherwise an item ID in the user's OneDrive;
        * `url`: a SharePoint/OneDrive webUrl or sharing link, with `tenant`.

        Args:
            item: item ID or OneDrive path (see above).
            drive: drive ID; requires `tenant`.
            url: webUrl or sharing link; requires `tenant`.
            tenant: primary domain, alias or tenant ID; required with `drive` or `url`;
                otherwise defaults to the home tenant.
        """
        path, home_ok = item_path(item, drive, url)
        if not tenant and home_ok:
            tenant = await home_label(tenant)

        async def call(t: Tenant) -> dict[str, Any]:
            return drive_item(await metadata(t, path))

        return await ctx.one(service="files", tenant=tenant, call=call)

    @mcp.tool(name="files_read", title="Read file text", annotations=READ)
    async def files_read(
        item: str | None = None,
        drive: str | None = None,
        url: str | None = None,
        tenant: str | None = None,
        max_chars: int = MAX_CHARS_DEFAULT,
        offset: int = 0,
        pages: str | None = None,
        sheet: str | None = None,
    ) -> str:
        """Download a file and return its text (docx, xlsx, pptx, pdf, eml, html, text).
        Legacy Office formats (doc, xls, ppt, rtf, …) up to 2 MB are converted to PDF by
        Graph (`converted: "pdf"` in the result). Files over 50 MB are refused. Folders
        are rejected. Addressing is the same as `files_get`.

        Args:
            item: item ID or OneDrive path (path if it contains `/` or a dot).
            drive: drive ID; requires `tenant`.
            url: webUrl or sharing link; requires `tenant`.
            tenant: primary domain, alias or tenant ID; required with `drive` or `url`;
                otherwise defaults to the home tenant.
            max_chars: characters to return (default 50000, max 200000).
            offset: character offset to continue from (`next_offset` of the last result).
            pages: PDF pages to read, e.g. `1-3,5`.
            sheet: spreadsheet sheet name.
        """
        path, home_ok = item_path(item, drive, url)
        if not tenant and home_ok:
            tenant = await home_label(tenant)

        async def call(t: Tenant) -> dict[str, Any]:
            meta = await metadata(t, path)
            name = meta.get("name")
            if meta.get("folder") is not None:
                raise extraction_error(
                    t, "is_folder", f"{name or 'item'} is a folder; use files_list"
                )
            info = drive_item(meta)
            drive_id = info.get("driveId") or drive
            item_id = meta.get("id")
            if not drive_id or not item_id:
                raise extraction_error(t, "no_drive", "Graph returned no drive or item id")
            drive_q, item_q = quote(str(drive_id), safe=""), quote(str(item_id), safe="")
            content = f"/drives/{drive_q}/items/{item_q}/content"
            size = meta.get("size")
            args = {
                "offset": offset,
                "max_chars": max_chars,
                "pages": pages,
                "sheet": sheet,
            }
            converted = False
            try:
                out = await ctx.download_text(
                    t,
                    content,
                    name=name,
                    content_type=(meta.get("file") or {}).get("mimeType"),
                    size=size,
                    **args,
                )
            except UnsupportedFormat as exc:
                if not exc.pdf_fallback or (size or 0) > PDF_CONVERT_MAX_SOURCE_BYTES:
                    raise unsupported_error(t, exc) from exc
                out = await ctx.download_text(
                    t,
                    f"{content}?format=pdf",
                    name=f"{name or 'file'}.pdf",
                    content_type="application/pdf",
                    **args,
                )
                converted = True
            result: dict[str, Any] = {k: v for k, v in info.items() if k != "parentPath"}
            result.update(out)
            if converted:
                result["converted"] = "pdf"
            return result

        return await ctx.one(service="files", tenant=tenant, call=call)

    @mcp.tool(name="sites_list", title="List or search SharePoint sites", annotations=READ)
    async def sites_list(
        query: str | None = None,
        tenant: str | None = None,
        top: int | None = None,
        cursor: str | None = None,
    ) -> str:
        """Search SharePoint sites by keyword, or list the sites the user follows when
        `query` is omitted. Items: id, displayName, name, webUrl, createdDateTime.

        Args:
            query: search keyword; omit for followed sites.
            tenant: primary domain, alias or tenant ID; omit to query all available tenants.
            top: results per page, default 25, max 100.
            cursor: `next` from the previous result, to get the next page.
        """
        path = "/sites" if query else "/me/followedSites"
        params: dict[str, Any] = {"$select": DEFAULT_SELECT["site"]}
        if query:
            params["search"] = query
        # $top is not documented for /sites?search; page size is left to Graph there.
        else:
            params["$top"] = clamp_top(top)

        async def fetch(t: Tenant, link: str | None) -> tuple[list[dict[str, Any]], str | None]:
            return await ctx.page(t, path, link, params=params)

        return await ctx.fan(service="sites", fetch=fetch, tenant=tenant, cursor=cursor)

    @mcp.tool(name="sites_get", title="Get a SharePoint site", annotations=READ)
    async def sites_get(site: str, tenant: str) -> str:
        """One SharePoint site with its document libraries (`drives`).

        Args:
            site: site ID (`contoso.sharepoint.com,<guid>,<guid>`) or site URL
                (`https://contoso.sharepoint.com/sites/Team`).
            tenant: primary domain, alias or tenant ID; required: site IDs are tenant-specific.
        """
        site = site.strip()
        if site.startswith(("https://", "http://")):
            u = httpx.URL(site)
            rel = u.path.rstrip("/")
            ref = f"{u.host}:{quote(rel, safe='/')}" if rel else u.host
        else:
            ref = quote(site, safe=",")

        async def call(t: Tenant) -> dict[str, Any]:
            _, _, body = await ctx.rt.graph.get_page(
                t, f"/sites/{ref}", params={"$select": DEFAULT_SELECT["site"]}
            )
            out = compact(body)
            drives, _, _ = await ctx.rt.graph.get_page(
                t,
                f"/sites/{quote(str(body['id']), safe=',')}/drives",
                params={"$select": DEFAULT_SELECT["drive"]},
            )
            out["drives"] = [compact(d) for d in drives]
            return out

        return await ctx.one(service="sites", tenant=tenant, call=call)
