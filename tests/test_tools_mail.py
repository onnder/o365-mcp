"""Mail tools through the MCP protocol with respx mocks. Fictitious data only."""

from __future__ import annotations

import io
import json
from email.message import EmailMessage
from pathlib import Path

import docx
import httpx
import pytest
import respx
from conftest import GUEST_DOMAIN, logged_in_state, make_config
from mcp import Client
from mcp.types import TextContent

from o365_mcp.runtime import build_runtime
from o365_mcp.server import create_server

G = "https://graph.microsoft.com/v1.0"
FIX = Path(__file__).parent / "fixtures"
MAIL_TOOLS = {
    "mail_search": {"query": "invoice"},
    "mail_list": {},
    "mail_get": {"id": "m1"},
    "mail_read": {"message_id": "m1", "attachment_id": "a1"},
}


def server(world, paths):
    rt = build_runtime(paths.config, config=make_config(), app_factory=world.factory, cache=1)
    return create_server(rt, auto_discover=False)


def text(result) -> str:
    block = result.content[0]
    assert isinstance(block, TextContent)
    return block.text


def payload(result) -> dict:
    return json.loads(text(result))


def error_body(result) -> dict:
    """A ToolError arrives as ``Error executing tool X: {envelope json}``."""
    assert result.is_error
    raw = text(result)
    return json.loads(raw[raw.index("{") :])


async def call(world, paths, name, args):
    async with Client(server(world, paths)) as c:
        return await c.call_tool(name, args)


def page(items, next_link=None):
    body: dict = {"value": items}
    if next_link:
        body["@odata.nextLink"] = next_link
    return httpx.Response(200, json=body)


def docx_bytes(*paragraphs: str) -> bytes:
    doc = docx.Document()
    for p in paragraphs:
        doc.add_paragraph(p)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def eml_bytes() -> bytes:
    m = EmailMessage()
    m["From"] = "adele@contoso.com"
    m["To"] = "megan@fabrikam.com"
    m["Subject"] = "Forwarded offer"
    m.set_content("Offer valid until Friday.")
    return m.as_bytes()


# --- registration -----------------------------------------------------------------------


async def test_tools_registered_read_only(world, paths, store):
    async with Client(server(world, paths)) as c:
        tools = {t.name: t for t in (await c.list_tools()).tools}
    for name in MAIL_TOOLS:
        tool = tools[name]
        assert tool.annotations is not None and tool.annotations.read_only_hint is True
        assert tool.description
    assert set(tools["mail_read"].input_schema["properties"]) == {
        "message_id",
        "attachment_id",
        "max_chars",
        "offset",
        "pages",
        "sheet",
        "tenant",
    }


@respx.mock
@pytest.mark.parametrize("name", sorted(MAIL_TOOLS))
async def test_explicit_guest_tenant_is_an_error(world, paths, store, name):
    logged_in_state(store)
    res = await call(world, paths, name, {**MAIL_TOOLS[name], "tenant": GUEST_DOMAIN})
    assert res.is_error
    assert "service_unavailable_for_guest" in text(res)


# --- mail_search ------------------------------------------------------------------------


@respx.mock
async def test_search_request_shape_and_guest_skipped(world, paths, store):
    logged_in_state(store)
    route = respx.get(f"{G}/me/messages").mock(
        return_value=page([{"id": "m1", "subject": "Invoice", "@odata.etag": "x", "x": None}])
    )
    res = await call(world, paths, "mail_search", {"query": "invoice"})
    req = route.calls[0].request
    assert route.call_count == 1
    assert req.method == "GET"
    assert req.url.params["$search"] == '"invoice"'
    assert req.url.params["$top"] == "25"
    assert "bodyPreview" in req.url.params["$select"]
    assert "$orderby" not in req.url.params and "$filter" not in req.url.params
    body = payload(res)
    assert body["items"] == [{"tenant": "contoso.com", "id": "m1", "subject": "Invoice"}]
    assert body["skipped"] == [{"tenant": GUEST_DOMAIN, "reason": "service_unavailable_for_guest"}]


@respx.mock
async def test_search_escapes_quotes_and_uses_folder_and_top(world, paths, store):
    logged_in_state(store)
    route = respx.get(f"{G}/me/mailFolders/sentitems/messages").mock(return_value=page([]))
    await call(
        world,
        paths,
        "mail_search",
        {"query": 'subject:"Q1 budget" AND from:adele', "folder": "SentItems", "top": 500},
    )
    params = route.calls[0].request.url.params
    assert params["$search"] == '"subject:\\"Q1 budget\\" AND from:adele"'
    assert params["$top"] == "100"


async def test_search_empty_query_is_an_error(world, paths, store):
    logged_in_state(store)
    res = await call(world, paths, "mail_search", {"query": "  "})
    assert res.is_error


@respx.mock
async def test_search_cursor_pages(world, paths, store):
    logged_in_state(store)
    nxt = f"{G}/me/messages?$search=%22x%22&$top=1&$skiptoken=abc"
    respx.get(f"{G}/me/messages", params={"$skiptoken": "abc"}).mock(
        return_value=page([{"id": "m2"}])
    )
    respx.get(f"{G}/me/messages").mock(return_value=page([{"id": "m1"}], nxt))
    async with Client(server(world, paths)) as c:
        first = payload(await c.call_tool("mail_search", {"query": "x", "top": 1}))
        assert first["next"]
        second = payload(
            await c.call_tool("mail_search", {"query": "x", "top": 1, "cursor": first["next"]})
        )
    assert [i["id"] for i in second["items"]] == ["m2"]
    assert second["next"] is None


# --- mail_list --------------------------------------------------------------------------


@respx.mock
async def test_list_defaults_to_inbox_newest_first(world, paths, store):
    logged_in_state(store)
    route = respx.get(f"{G}/me/mailFolders/inbox/messages").mock(
        return_value=page([{"id": "m1", "bodyPreview": "hello"}])
    )
    body = payload(await call(world, paths, "mail_list", {}))
    params = route.calls[0].request.url.params
    assert params["$orderby"] == "receivedDateTime desc"
    assert params["$top"] == "25"
    assert "$filter" not in params
    assert body["items"][0]["bodyPreview"] == "hello"
    assert body["skipped"][0]["tenant"] == GUEST_DOMAIN


@respx.mock
async def test_list_since_and_unread_filter(world, paths, store):
    logged_in_state(store)
    route = respx.get(f"{G}/me/mailFolders/inbox/messages").mock(return_value=page([]))
    await call(
        world,
        paths,
        "mail_list",
        {"since": "2026-01-15T10:00:00+01:00", "unread_only": True},
    )
    assert route.calls[0].request.url.params["$filter"] == (
        "receivedDateTime ge 2026-01-15T09:00:00Z and isRead eq false"
    )


@respx.mock
async def test_list_unread_only_still_leads_filter_with_orderby_property(world, paths, store):
    logged_in_state(store)
    route = respx.get(f"{G}/me/mailFolders/inbox/messages").mock(return_value=page([]))
    await call(world, paths, "mail_list", {"unread_only": True})
    flt = route.calls[0].request.url.params["$filter"]
    assert flt.startswith("receivedDateTime ge ") and flt.endswith("and isRead eq false")


async def test_list_invalid_since_is_an_error(world, paths, store):
    logged_in_state(store)
    res = await call(world, paths, "mail_list", {"since": "yesterday"})
    assert res.is_error and "since" in text(res)


@respx.mock
async def test_list_folder_by_well_known_name_and_by_id(world, paths, store):
    logged_in_state(store)
    drafts = respx.get(f"{G}/me/mailFolders/drafts/messages").mock(return_value=page([]))
    fid = "AAMkAGI2" + "x" * 40 + "="
    by_id = respx.get(url__regex=rf"{G}/me/mailFolders/AAMkAGI2x+%3D/messages").mock(
        return_value=page([])
    )
    await call(world, paths, "mail_list", {"folder": "Drafts"})
    await call(world, paths, "mail_list", {"folder": fid})
    assert drafts.call_count == 1 and by_id.call_count == 1


@respx.mock
async def test_list_folder_by_display_name_is_resolved(world, paths, store):
    logged_in_state(store)
    lookup = respx.get(f"{G}/me/mailFolders", params={"$filter": "displayName eq 'Project X'"})
    lookup.mock(return_value=page([{"id": "fold1", "displayName": "Project X"}]))
    msgs = respx.get(f"{G}/me/mailFolders/fold1/messages").mock(return_value=page([{"id": "m1"}]))
    body = payload(await call(world, paths, "mail_list", {"folder": "Project X"}))
    assert msgs.call_count == 1
    assert body["items"][0]["id"] == "m1"


@respx.mock
async def test_list_unknown_folder_name_is_an_error(world, paths, store):
    logged_in_state(store)
    respx.get(f"{G}/me/mailFolders").mock(return_value=page([]))
    res = await call(world, paths, "mail_list", {"folder": "Nope", "tenant": "contoso.com"})
    assert res.is_error and "folder_not_found" in text(res)


@respx.mock
async def test_list_folders_top_level_and_children(world, paths, store):
    logged_in_state(store)
    top = respx.get(f"{G}/me/mailFolders").mock(
        return_value=page([{"id": "f1", "displayName": "Inbox", "unreadItemCount": 3}])
    )
    kids = respx.get(f"{G}/me/mailFolders/inbox/childFolders").mock(return_value=page([]))
    body = payload(await call(world, paths, "mail_list", {"folders": True}))
    await call(world, paths, "mail_list", {"folders": True, "folder": "inbox"})
    params = top.calls[0].request.url.params
    assert "unreadItemCount" in params["$select"] and "$orderby" not in params
    assert body["items"][0]["displayName"] == "Inbox"
    assert kids.call_count == 1


# --- mail_get ---------------------------------------------------------------------------

HTML = "<html><body><p>Hello <b>Adele</b></p><p>See <a href='https://contoso.com/x'>doc</a></p></body></html>"


def full_message(**extra):
    return {
        "id": "m1",
        "subject": "Report",
        "hasAttachments": False,
        "body": {"contentType": "html", "content": HTML},
        "@odata.context": "ctx",
        **extra,
    }


@respx.mock
async def test_get_converts_html_body_and_lists_attachment_kinds(world, paths, store):
    logged_in_state(store)
    msg = respx.get(f"{G}/me/messages/m1").mock(
        return_value=httpx.Response(200, json=full_message(hasAttachments=True))
    )
    atts = respx.get(f"{G}/me/messages/m1/attachments").mock(
        return_value=page(
            [
                {"@odata.type": "#microsoft.graph.fileAttachment", "id": "a1", "name": "r.docx"},
                {"@odata.type": "#microsoft.graph.itemAttachment", "id": "a2", "name": "fw"},
                {"@odata.type": "#microsoft.graph.referenceAttachment", "id": "a3", "name": "l"},
            ]
        )
    )
    body = payload(await call(world, paths, "mail_get", {"id": "m1"}))
    item = body["items"][0]
    assert item["tenant"] == "contoso.com"
    assert item["body"].startswith("Hello Adele")
    assert "<p>" not in item["body"] and "https://contoso.com/x" in item["body"]
    assert item["truncated"] is False
    assert [(a["id"], a["kind"]) for a in item["attachments"]] == [
        ("a1", "file"),
        ("a2", "item"),
        ("a3", "reference"),
    ]
    assert all("@odata.type" not in a for a in item["attachments"])
    assert "body" in msg.calls[0].request.url.params["$select"]
    select = atts.calls[0].request.url.params["$select"]
    assert "contentBytes" not in select and "size" in select
    assert body["skipped"] == []


@respx.mock
async def test_get_without_attachments_makes_one_request(world, paths, store):
    logged_in_state(store)
    respx.get(f"{G}/me/messages/m1").mock(return_value=httpx.Response(200, json=full_message()))
    atts = respx.get(f"{G}/me/messages/m1/attachments").mock(return_value=page([]))
    item = payload(await call(world, paths, "mail_get", {"id": "m1"}))["items"][0]
    assert atts.call_count == 0
    assert "attachments" not in item


@respx.mock
async def test_get_truncates_and_continues_with_offset(world, paths, store):
    logged_in_state(store)
    long = {"contentType": "text", "content": "0123456789" * 3}
    respx.get(f"{G}/me/messages/m1").mock(
        return_value=httpx.Response(200, json=full_message(body=long))
    )
    async with Client(server(world, paths)) as c:
        first = payload(await c.call_tool("mail_get", {"id": "m1", "max_chars": 12}))["items"][0]
        rest = payload(
            await c.call_tool(
                "mail_get", {"id": "m1", "max_chars": 100, "offset": first["next_offset"]}
            )
        )["items"][0]
    assert first["body"] == "012345678901" and first["truncated"] is True
    assert first["next_offset"] == 12 and first["total_chars"] == 30
    assert rest["body"] == long["content"][12:] and rest["truncated"] is False
    assert rest["offset"] == 12


@respx.mock
async def test_get_quotes_ids_in_the_path(world, paths, store):
    logged_in_state(store)
    route = respx.get(url__regex=rf"{G}/me/messages/[^/?]+(\?.*)?$").mock(
        return_value=httpx.Response(200, json=full_message())
    )
    await call(world, paths, "mail_get", {"id": "AAMk/ab+c="})
    assert route.calls[0].request.url.raw_path.startswith(b"/v1.0/me/messages/AAMk%2Fab%2Bc%3D?")


# --- mail_read --------------------------------------------------------------------------

ATT = f"{G}/me/messages/m1/attachments/a1"


def meta(kind="file", **kw):
    return httpx.Response(
        200,
        json={
            "@odata.type": f"#microsoft.graph.{kind}Attachment",
            "id": "a1",
            "name": "report.docx",
            "contentType": "application/octet-stream",
            "size": 1000,
            **kw,
        },
    )


async def read(world, paths, **args):
    return await call(
        world, paths, "mail_read", {"message_id": "m1", "attachment_id": "a1", **args}
    )


@respx.mock
async def test_read_docx_attachment(world, paths, store):
    logged_in_state(store)
    m = respx.get(ATT).mock(return_value=meta())
    v = respx.get(f"{ATT}/$value").mock(
        return_value=httpx.Response(200, content=docx_bytes("Quarterly numbers", "Second line"))
    )
    item = payload(await read(world, paths))["items"][0]
    assert item["format"] == "docx" and item["kind"] == "file" and item["name"] == "report.docx"
    assert "Quarterly numbers" in item["text"]
    assert item["truncated"] is False and item["tenant"] == "contoso.com"
    assert "$select" in m.calls[0].request.url.params
    assert v.call_count == 1


@respx.mock
async def test_read_pdf_with_page_selection_and_truncation(world, paths, store):
    logged_in_state(store)
    respx.get(ATT).mock(return_value=meta(name="s.pdf", contentType="application/pdf"))
    respx.get(f"{ATT}/$value").mock(
        return_value=httpx.Response(200, content=(FIX / "sample.pdf").read_bytes())
    )
    only2 = payload(await read(world, paths, pages="2"))["items"][0]
    assert only2["format"] == "pdf" and only2["pages"] == [2]
    cut = payload(await read(world, paths, max_chars=20))["items"][0]
    assert cut["truncated"] is True and cut["next_offset"] == 20 and len(cut["text"]) == 20


@respx.mock
async def test_read_item_attachment_as_eml(world, paths, store):
    logged_in_state(store)
    respx.get(ATT).mock(return_value=meta("item", name="Forwarded offer", contentType="x/y"))
    respx.get(f"{ATT}/$value").mock(return_value=httpx.Response(200, content=eml_bytes()))
    item = payload(await read(world, paths))["items"][0]
    assert item["kind"] == "item" and item["format"] == "eml"
    assert "Subject: Forwarded offer" in item["text"] and "Offer valid until Friday" in item["text"]


@respx.mock
async def test_read_reference_attachment_is_a_classified_error(world, paths, store):
    logged_in_state(store)
    respx.get(ATT).mock(return_value=meta("reference", name="Budget.xlsx"))
    value = respx.get(f"{ATT}/$value").mock(return_value=httpx.Response(405))
    res = await read(world, paths)
    assert res.is_error
    err = error_body(res)["errors"][0]
    assert err["classification"] == "extraction_error" and err["code"] == "reference_attachment"
    assert "files" in err["hint"]
    assert value.call_count == 0


@respx.mock
async def test_read_unsupported_format_is_a_classified_error(world, paths, store):
    logged_in_state(store)
    respx.get(ATT).mock(return_value=meta(name="old.doc"))
    respx.get(f"{ATT}/$value").mock(return_value=httpx.Response(200, content=b"\xd0\xcf\x11"))
    res = await read(world, paths)
    assert res.is_error
    err = error_body(res)["errors"][0]
    assert err["classification"] == "extraction_error" and err["code"] == "unsupported_format"


@respx.mock
async def test_read_oversize_attachment_is_refused_before_download(world, paths, store):
    logged_in_state(store)
    respx.get(ATT).mock(return_value=meta(size=60 * 1024 * 1024))
    value = respx.get(f"{ATT}/$value").mock(return_value=httpx.Response(200, content=b"x"))
    res = await read(world, paths)
    assert res.is_error
    assert error_body(res)["errors"][0]["code"] == "too_large"
    assert value.call_count == 0


@respx.mock
async def test_read_follows_redirect_and_quotes_ids(world, paths, store):
    logged_in_state(store)
    meta_route = respx.get(
        url__regex=rf"{G}/me/messages/AAMk%2F1%3D/attachments/AAMk%2B2%3D(\?.*)?$"
    )
    meta_route.mock(return_value=meta(name="n.txt", contentType="text/plain"))
    respx.get(url__regex=rf"{G}/me/messages/AAMk%2F1%3D/attachments/AAMk%2B2%3D/\$value$").mock(
        return_value=httpx.Response(302, headers={"Location": "https://cdn.contoso.com/blob"})
    )
    respx.get("https://cdn.contoso.com/blob").mock(
        return_value=httpx.Response(200, content=b"plain text body")
    )
    res = await call(
        world, paths, "mail_read", {"message_id": "AAMk/1=", "attachment_id": "AAMk+2="}
    )
    assert payload(res)["items"][0]["text"] == "plain text body"
