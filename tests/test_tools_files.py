"""Files and sites tools: request shapes, fan-out paging, content download and PDF fallback."""

from __future__ import annotations

import base64
import io
import json
from pathlib import Path

import docx
import httpx
import pytest
import respx
from conftest import GUEST_DOMAIN, logged_in_state
from mcp import Client
from test_server import payload, text
from test_server import server as make_server

from o365_mcp.tools_files import share_id

G = "https://graph.microsoft.com/v1.0"
SAMPLE_PDF = Path(__file__).parent / "fixtures" / "sample.pdf"
DL = "https://contoso.sharepoint.com/download?x"
CONTENT = f"{G}/drives/DRV1/items/ITEM1/content"
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
FILE = {
    "id": "ITEM1",
    "name": "plan.docx",
    "size": 1000,
    "webUrl": "https://contoso.sharepoint.com/Shared/plan.docx",
    "file": {"mimeType": DOCX_MIME},
    "parentReference": {"driveId": "DRV1", "path": "/drives/DRV1/root:/Docs"},
}
READ_ARGS = {"item": "ITEM1", "drive": "DRV1", "tenant": "contoso.com"}


def server(world, paths):
    """Server whose runtime survives the per-call MCP clients (lifespan closes it)."""
    srv, rt = make_server(world, paths)

    async def keep_open() -> None:
        return None

    setattr(rt, "aclose", keep_open)  # noqa: B010
    return srv, rt


def hit(i: int) -> dict:
    return {
        "hitId": str(i),
        "summary": "found <c0>budget</c0> here",
        "resource": {**FILE, "id": f"I{i}", "name": f"f{i}.docx"},
    }


def search_reply(hits: list[dict], more: bool) -> httpx.Response:
    container = {"hits": hits, "total": 9, "moreResultsAvailable": more}
    return httpx.Response(200, json={"value": [{"hitsContainers": [container]}]})


def make_docx() -> bytes:
    d = docx.Document()
    d.add_paragraph("Quarterly budget review")
    buf = io.BytesIO()
    d.save(buf)
    return buf.getvalue()


async def call(srv, name: str, args: dict):
    async with Client(srv) as c:
        return await c.call_tool(name, args)


def meta_route(meta: dict):
    return respx.get(f"{G}/drives/DRV1/items/ITEM1").mock(
        return_value=httpx.Response(200, json=meta)
    )


@respx.mock
async def test_search_body_fanout_and_paging(world, paths, store):
    logged_in_state(store)
    bodies: list[dict] = []

    def reply(req: httpx.Request) -> httpx.Response:
        body = json.loads(req.content)
        bodies.append(body)
        start = body["requests"][0]["from"]
        return search_reply([hit(start + 1)], more=start == 0)

    route = respx.post(f"{G}/search/query").mock(side_effect=reply)
    srv, _ = server(world, paths)
    res = payload(await call(srv, "files_search", {"query": "budget", "top": 1}))
    assert route.call_count == 2
    assert bodies[0] == {
        "requests": [
            {
                "entityTypes": ["driveItem"],
                "query": {"queryString": "budget"},
                "from": 0,
                "size": 1,
            }
        ]
    }
    assert {i["tenant"] for i in res["items"]} == {"contoso.com", GUEST_DOMAIN}
    first = res["items"][0]
    assert first["snippet"] == "found budget here"
    assert first["driveId"] == "DRV1" and first["kind"] == "file"
    assert first["parentPath"] == "/Docs" and first["mimeType"] == DOCX_MIME
    assert res["next"]

    args = {"query": "budget", "top": 1, "cursor": res["next"]}
    res2 = payload(await call(srv, "files_search", args))
    assert route.call_count == 4
    assert bodies[-1]["requests"][0]["from"] == 1
    assert bodies[-1]["requests"][0]["size"] == 1
    assert res2["next"] is None  # moreResultsAvailable false


@respx.mock
async def test_search_top_clamped(world, paths, store):
    logged_in_state(store)
    sizes: list[int] = []

    def reply(req: httpx.Request) -> httpx.Response:
        sizes.append(json.loads(req.content)["requests"][0]["size"])
        return search_reply([], more=False)

    respx.post(f"{G}/search/query").mock(side_effect=reply)
    srv, _ = server(world, paths)
    await call(srv, "files_search", {"query": "x", "top": 1000})
    assert set(sizes) == {100}


@respx.mock
async def test_list_default_path_drive_site(world, paths, store):
    logged_in_state(store)
    folder = {"id": "F1", "name": "Docs", "folder": {"childCount": 3}, "size": 0}
    root = respx.get(f"{G}/me/drive/root/children").mock(
        return_value=httpx.Response(200, json={"value": [folder, FILE]})
    )
    empty = httpx.Response(200, json={"value": []})
    by_path = respx.get(f"{G}/me/drive/root:/A%20B/C:/children").mock(return_value=empty)
    by_drive = respx.get(f"{G}/drives/DRV1/root/children").mock(return_value=empty)
    by_site = respx.get(f"{G}/sites/contoso.sharepoint.com,g1,g2/drive/root/children").mock(
        return_value=empty
    )
    srv, _ = server(world, paths)
    res = payload(await call(srv, "files_list", {}))
    assert root.call_count == 1  # home tenant only
    assert [i["kind"] for i in res["items"]] == ["folder", "file"]
    assert res["items"][0]["folder"] == 3
    assert {i["tenant"] for i in res["items"]} == {"contoso.com"}
    assert root.calls[0].request.url.params["$top"] == "25"

    await call(srv, "files_list", {"path": "/A B/C/"})
    assert by_path.call_count == 1
    await call(srv, "files_list", {"drive": "DRV1", "tenant": GUEST_DOMAIN})
    assert by_drive.call_count == 1
    await call(srv, "files_list", {"site": "contoso.sharepoint.com,g1,g2", "tenant": "contoso.com"})
    assert by_site.call_count == 1


@respx.mock
async def test_list_requires_tenant_with_drive_or_site(world, paths, store):
    logged_in_state(store)
    srv, _ = server(world, paths)
    for args in ({"drive": "D"}, {"site": "S"}):
        res = await call(srv, "files_list", args)
        assert res.is_error and "tenant" in text(res)
    res = await call(srv, "files_list", {"drive": "D", "site": "S", "tenant": "contoso.com"})
    assert res.is_error


@respx.mock
async def test_get_variants(world, paths, store):
    logged_in_state(store)
    ok = httpx.Response(200, json=FILE)
    by_id = respx.get(f"{G}/drives/DRV1/items/ITEM1").mock(return_value=ok)
    by_path = respx.get(f"{G}/me/drive/root:/Docs/plan.docx").mock(return_value=ok)
    by_me_id = respx.get(f"{G}/me/drive/items/ITEM1").mock(return_value=ok)
    url = "https://contoso.sharepoint.com/:w:/s/Team/abc?e=1"
    by_url = respx.get(f"{G}/shares/{share_id(url)}/driveItem").mock(return_value=ok)
    srv, _ = server(world, paths)

    res = payload(await call(srv, "files_get", READ_ARGS))
    assert res["items"][0]["name"] == "plan.docx" and by_id.call_count == 1
    await call(srv, "files_get", {"item": "Docs/plan.docx"})
    assert by_path.call_count == 1
    await call(srv, "files_get", {"item": "ITEM1"})
    assert by_me_id.call_count == 1
    await call(srv, "files_get", {"url": url, "tenant": "contoso.com"})
    assert by_url.call_count == 1

    for args in ({"item": "ITEM1", "drive": "DRV1"}, {"url": url}, {}):
        assert (await call(srv, "files_get", args)).is_error


def test_share_id_encoding():
    url = "https://contoso.sharepoint.com/:w:/s/Team/a?b=1&c=~"
    enc = share_id(url)
    assert enc.startswith("u!") and "=" not in enc and "/" not in enc and "+" not in enc
    raw = enc[2:]
    assert base64.urlsafe_b64decode(raw + "=" * (-len(raw) % 4)).decode() == url


@respx.mock
async def test_read_docx_via_redirect_without_authorization(world, paths, store):
    logged_in_state(store)
    meta_route(FILE)
    content = respx.get(CONTENT).mock(return_value=httpx.Response(302, headers={"Location": DL}))
    dl = respx.get(DL).mock(return_value=httpx.Response(200, content=make_docx()))
    srv, _ = server(world, paths)
    res = payload(await call(srv, "files_read", READ_ARGS))
    item = res["items"][0]
    assert "Quarterly budget review" in item["text"]
    assert item["name"] == "plan.docx" and "converted" not in item
    assert content.calls[0].request.headers["authorization"].startswith("Bearer ")
    assert "authorization" not in dl.calls[0].request.headers


@respx.mock
async def test_read_pdf_fixture(world, paths, store):
    logged_in_state(store)
    meta_route({**FILE, "name": "sample.pdf", "file": {"mimeType": "application/pdf"}})
    respx.get(CONTENT).mock(return_value=httpx.Response(302, headers={"Location": DL}))
    dl = respx.get(DL).mock(return_value=httpx.Response(200, content=SAMPLE_PDF.read_bytes()))
    srv, _ = server(world, paths)
    res = payload(await call(srv, "files_read", READ_ARGS))
    assert res["items"][0]["text"].strip()
    assert "authorization" not in dl.calls[0].request.headers


@respx.mock
async def test_read_legacy_doc_pdf_fallback(world, paths, store):
    logged_in_state(store)
    meta_route(
        {**FILE, "name": "old.doc", "size": 1_000_000, "file": {"mimeType": "application/msword"}}
    )
    raw = "https://contoso.sharepoint.com/raw"
    respx.get(CONTENT, params={"format": "pdf"}).mock(
        return_value=httpx.Response(302, headers={"Location": DL})
    )
    respx.get(CONTENT).mock(return_value=httpx.Response(302, headers={"Location": raw}))
    respx.get(raw).mock(return_value=httpx.Response(200, content=b"\xd0\xcf\x11\xe0 legacy"))
    dl = respx.get(DL).mock(return_value=httpx.Response(200, content=SAMPLE_PDF.read_bytes()))
    srv, _ = server(world, paths)
    res = payload(await call(srv, "files_read", READ_ARGS))
    item = res["items"][0]
    assert item["converted"] == "pdf" and item["text"].strip()
    assert dl.call_count == 1
    assert "authorization" not in dl.calls[0].request.headers


@respx.mock
async def test_read_legacy_over_2mb_unsupported_without_conversion(world, paths, store):
    logged_in_state(store)
    meta_route({**FILE, "name": "old.doc", "size": 3 * 1024 * 1024})
    content = respx.get(CONTENT).mock(return_value=httpx.Response(302, headers={"Location": DL}))
    respx.get(DL).mock(return_value=httpx.Response(200, content=b"\xd0\xcf\x11\xe0"))
    srv, _ = server(world, paths)
    res = await call(srv, "files_read", READ_ARGS)
    assert res.is_error and "unsupported_format" in text(res)
    assert not any("format=pdf" in str(c.request.url) for c in content.calls)


@respx.mock
async def test_read_over_50mb_rejected_before_download(world, paths, store):
    logged_in_state(store)
    meta_route({**FILE, "size": 51 * 1024 * 1024})
    content = respx.get(CONTENT).mock(return_value=httpx.Response(200, content=b"x"))
    srv, _ = server(world, paths)
    res = await call(srv, "files_read", READ_ARGS)
    assert res.is_error and "too_large" in text(res)
    assert content.call_count == 0


@respx.mock
async def test_read_folder_rejected(world, paths, store):
    logged_in_state(store)
    meta_route(
        {
            "id": "ITEM1",
            "name": "Docs",
            "folder": {"childCount": 1},
            "parentReference": {"driveId": "DRV1"},
        }
    )
    content = respx.get(CONTENT).mock(return_value=httpx.Response(200, content=b"x"))
    srv, _ = server(world, paths)
    res = await call(srv, "files_read", READ_ARGS)
    assert res.is_error and "is_folder" in text(res) and content.call_count == 0


@respx.mock
async def test_read_by_url_resolves_drive_from_metadata(world, paths, store):
    logged_in_state(store)
    url = "https://contoso.sharepoint.com/Shared/plan.docx"
    shares = respx.get(f"{G}/shares/{share_id(url)}/driveItem").mock(
        return_value=httpx.Response(200, json=FILE)
    )
    respx.get(CONTENT).mock(return_value=httpx.Response(200, content=make_docx()))
    srv, _ = server(world, paths)
    res = payload(await call(srv, "files_read", {"url": url, "tenant": "contoso.com"}))
    assert shares.call_count == 1
    assert "Quarterly budget review" in res["items"][0]["text"]


SITE = {
    "id": "contoso.sharepoint.com,g1,g2",
    "displayName": "Team",
    "name": "Team",
    "webUrl": "https://contoso.sharepoint.com/sites/Team",
}


@respx.mock
async def test_sites_get_by_url_and_id(world, paths, store):
    logged_in_state(store)
    ok = httpx.Response(200, json=SITE)
    by_url = respx.get(f"{G}/sites/contoso.sharepoint.com:/sites/Team").mock(return_value=ok)
    by_id = respx.get(f"{G}/sites/contoso.sharepoint.com,g1,g2").mock(return_value=ok)
    libs = {"value": [{"id": "DRV9", "name": "Documents", "driveType": "documentLibrary"}]}
    drives = respx.get(f"{G}/sites/contoso.sharepoint.com,g1,g2/drives").mock(
        return_value=httpx.Response(200, json=libs)
    )
    srv, _ = server(world, paths)
    for site in ("https://contoso.sharepoint.com/sites/Team/", SITE["id"]):
        res = payload(await call(srv, "sites_get", {"site": site, "tenant": "contoso.com"}))
        assert res["items"][0]["drives"][0]["id"] == "DRV9"
        assert res["items"][0]["displayName"] == "Team"
    assert by_url.call_count == 1 and by_id.call_count == 1 and drives.call_count == 2
    assert (await call(srv, "sites_get", {"site": SITE["id"]})).is_error


@respx.mock
async def test_sites_list_search_vs_followed(world, paths, store):
    logged_in_state(store)
    search = respx.get(f"{G}/sites").mock(return_value=httpx.Response(200, json={"value": [SITE]}))
    followed = respx.get(f"{G}/me/followedSites").mock(
        return_value=httpx.Response(200, json={"value": [SITE]})
    )
    srv, _ = server(world, paths)
    res = payload(await call(srv, "sites_list", {"query": "team"}))
    assert search.call_count == 2 and followed.call_count == 0  # fan-out
    assert search.calls[0].request.url.params["search"] == "team"
    assert {i["tenant"] for i in res["items"]} == {"contoso.com", GUEST_DOMAIN}
    res = payload(await call(srv, "sites_list", {"tenant": "contoso.com"}))
    assert followed.call_count == 1 and len(res["items"]) == 1


@pytest.mark.parametrize(
    "name", ["files_search", "files_list", "files_get", "files_read", "sites_list", "sites_get"]
)
async def test_tools_registered_read_only(world, paths, name):
    srv, _ = server(world, paths)
    async with Client(srv) as c:
        tools = {t.name: t for t in (await c.list_tools()).tools}
    tool = tools[name]
    assert tool.annotations is not None and tool.annotations.read_only_hint is True
    assert tool.description and "Args:" in tool.description
