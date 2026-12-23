#!/usr/bin/env python3
"""Smoke test against the real tenants. Run by the user, never by an agent.

Waves 0 and 1 are read-only: they call the MCP tools in-process through the MCP protocol
with silent auth only (no login is ever started; a failing tenant lands in the negative
cache and is not retried). Output is counts and types only, never content.

    .venv/bin/python scripts/smoke.py --wave 0|1 [--config PATH] [--guest DOMAIN]
        [--expect-error TENANT]

Wave 1 chains the read tools: the first mail, event, team, channel, chat, file and site
found is opened with the matching get/read tool. Empty mailboxes or calendars are a
NOTE, not a failure.
"""

from __future__ import annotations

import argparse
import asyncio
import json
import sys
from pathlib import Path
from typing import Any

from mcp import Client
from mcp.types import TextContent

from o365_mcp.cli import collect_status
from o365_mcp.config import default_config_path
from o365_mcp.runtime import build_runtime
from o365_mcp.server import create_server


def _body(result: Any) -> tuple[bool, dict[str, Any]]:
    block = result.content[0] if result.content else None
    text = block.text if isinstance(block, TextContent) else "{}"
    try:
        return bool(result.is_error), json.loads(text)
    except json.JSONDecodeError:
        return bool(result.is_error), {"raw": text}


def _summary(
    name: str,
    is_error: bool,
    body: dict[str, Any],
    expected: set[str],
    *,
    require_items: bool = True,
) -> bool:
    items = body.get("items", [])
    per_tenant: dict[str, int] = {}
    for item in items:
        per_tenant[item.get("tenant", "?")] = per_tenant.get(item.get("tenant", "?"), 0) + 1
    unexpected = [e for e in body.get("errors", []) if e.get("tenant") not in expected]
    ok = not is_error and not unexpected and (bool(items) or not require_items)
    label = "PASS" if ok else "FAIL"
    if ok and not items:
        label = "PASS (empty)"
    print(f"[{label}] {name}")
    if is_error and not body.get("errors"):
        print(f"       tool error: {str(body.get('raw', body))[:300]}")
    for tenant, count in sorted(per_tenant.items()):
        print(f"       {tenant}: {count} item(s)")
    for skipped in body.get("skipped", []):
        print(f"       skipped {skipped['tenant']}: {skipped['reason']}")
    for err in body.get("errors", []):
        tag = "expected error" if err.get("tenant") in expected else "error"
        print(
            f"       {tag} {err.get('tenant')}: {err.get('classification')} "
            f"{err.get('error_codes') or err.get('code') or ''} "
            f"corr={err.get('correlation_id')} -> {err.get('command')}"
        )
    for notice in body.get("notices", []):
        print(f"       notice: {notice}")
    return ok


async def wave0(config: Path, guest: str | None, expected_errors: list[str]) -> bool:
    status = collect_status(config)
    ident = status["identity"] or {}
    print(f"identity: {ident.get('upn')}  client fallback: {status['client']['fallback']}")
    print("tenants: " + ", ".join(f"{t['tenant']}={t['state']}" for t in status["tenants"]))
    if not ident:
        print("Not logged in: run `o365-mcp login` first.")
        return False

    rt = build_runtime(config)
    expected = {rt.registry.resolve(t).label for t in expected_errors}
    results: list[bool] = []
    async with Client(create_server(rt)) as client:
        checks: list[tuple[str, str, dict[str, Any]]] = [
            ("me_get (fan-out)", "me_get", {}),
            (
                "graph_get /me/joinedTeams (fan-out)",
                "graph_get",
                {"path": "/me/joinedTeams", "params": {"$select": "id,displayName"}},
            ),
            (
                "graph_get /me/messages top 1 (home only, guests skipped)",
                "graph_get",
                {"path": "/me/messages", "params": {"$top": "1", "$select": "id,subject"}},
            ),
        ]
        if guest:
            checks.append(
                (
                    f"graph_get /me/joinedTeams in {guest}",
                    "graph_get",
                    {"path": "/me/joinedTeams", "tenant": guest, "params": {"$select": "id"}},
                )
            )
        for name, tool, args in checks:
            is_error, body = _body(await client.call_tool(tool, args))
            results.append(_summary(name, is_error, body, expected))
    return all(results)


# --- wave 1 ------------------------------------------------------------------------


def _shape(item: dict[str, Any]) -> str:
    """Counts and types of an extracted text result, never the text."""
    parts = [f"format={item.get('format')}", f"chars={item.get('chars')}"]
    for key in ("total_chars", "truncated", "converted", "total_pages", "warnings"):
        if key in item:
            parts.append(f"{key}={item[key]}")
    return " ".join(parts)


class Wave1:
    def __init__(self, client: Client, expected: set[str], guest: str | None) -> None:
        self.client = client
        self.expected = expected
        self.guest = guest
        self.results: list[bool] = []

    async def call(
        self, name: str, tool: str, args: dict[str, Any], *, require_items: bool = True
    ) -> list[dict[str, Any]]:
        try:
            is_error, body = _body(await self.client.call_tool(tool, args))
        except Exception as exc:  # protocol or validation error: report, go on
            print(f"[FAIL] {name}\n       {type(exc).__name__}: {str(exc)[:300]}")
            self.results.append(False)
            return []
        ok = _summary(name, is_error, body, self.expected, require_items=require_items)
        self.results.append(ok)
        return body.get("items", []) if not is_error else []

    async def read(self, name: str, tool: str, args: dict[str, Any]) -> None:
        items = await self.call(name, tool, args)
        for item in items[:1]:
            print(f"       {_shape(item)}")

    async def mail(self) -> None:
        msgs = await self.call("mail_list inbox top 5", "mail_list", {"top": 5})
        await self.call("mail_list folders", "mail_list", {"folders": True})
        await self.call(
            "mail_list unread_only top 5",
            "mail_list",
            {"top": 5, "unread_only": True},
            require_items=False,
        )
        if msgs:
            await self.call("mail_get first message", "mail_get", {"id": msgs[0]["id"]})
        found = await self.call(
            "mail_search hasattachments:true top 10",
            "mail_search",
            {"query": "hasattachments:true", "top": 10},
            require_items=False,
        )
        for msg in found:
            got = await self._first_attachment(msg["id"])
            if got:
                await self.read(
                    f"mail_read attachment ({got[1]})",
                    "mail_read",
                    {"message_id": msg["id"], "attachment_id": got[0], "max_chars": 2000},
                )
                return
        print("[NOTE] no readable mail attachment found in the last 10 mails with attachments")

    async def _first_attachment(self, message_id: str) -> tuple[str, str] | None:
        is_error, body = _body(await self.client.call_tool("mail_get", {"id": message_id}))
        if is_error:
            return None
        for item in body.get("items", []):
            for att in item.get("attachments", []):
                name = str(att.get("name", ""))
                ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
                if att.get("kind") == "file" and ext in READABLE:
                    return att["id"], ext
        return None

    async def calendar(self) -> None:
        await self.call("calendar_list calendars", "calendar_list", {"calendars": True})
        events = await self.call(
            "calendar_list next 14 days (Europe/Bratislava)",
            "calendar_list",
            {"timezone": "Europe/Bratislava", "end": _days(14), "top": 10},
            require_items=False,
        )
        if events:
            await self.call("calendar_get first event", "calendar_get", {"id": events[0]["id"]})

    async def teams(self) -> None:
        teams = await self.call("teams_list (fan-out)", "teams_list", {})
        if self.guest:
            await self.call(f"teams_list in {self.guest}", "teams_list", {"tenant": self.guest})
        if teams:
            t = teams[0]
            channels = await self.call(
                "teams_list channels of the first team",
                "teams_list",
                {"team": t["id"], "tenant": t["tenant"]},
            )
            if channels:
                await self.call(
                    "teams_read first channel top 5",
                    "teams_read",
                    {
                        "team": t["id"],
                        "channel": channels[0]["id"],
                        "tenant": t["tenant"],
                        "top": 5,
                    },
                    require_items=False,
                )
        chats = await self.call("chats_list top 5 (fan-out)", "chats_list", {"top": 5})
        if chats:
            c = chats[0]
            await self.call(
                "chats_read first chat top 5",
                "chats_read",
                {"chat": c["id"], "tenant": c["tenant"], "top": 5},
                require_items=False,
            )

    async def files(self) -> None:
        await self.call("files_list OneDrive root", "files_list", {"top": 10})
        hits = await self.call(
            "files_search docx (fan-out)",
            "files_search",
            {"query": "docx", "top": 10},
            require_items=False,
        )
        for ext in ("docx", "pdf", "xlsx", "pptx"):
            hit = next(
                (h for h in hits if str(h.get("name", "")).lower().endswith("." + ext)), None
            )
            if hit is None:
                found = await self.call(
                    f"files_search {ext}",
                    "files_search",
                    {"query": ext, "top": 10},
                    require_items=False,
                )
                hit = next(
                    (h for h in found if str(h.get("name", "")).lower().endswith("." + ext)),
                    None,
                )
            if hit and hit.get("driveId"):
                await self.call(
                    f"files_get ({ext})",
                    "files_get",
                    {"item": hit["id"], "drive": hit["driveId"], "tenant": hit["tenant"]},
                )
                await self.read(
                    f"files_read ({ext})",
                    "files_read",
                    {
                        "item": hit["id"],
                        "drive": hit["driveId"],
                        "tenant": hit["tenant"],
                        "max_chars": 2000,
                    },
                )
        sites = await self.call(
            "sites_list followed (fan-out)", "sites_list", {}, require_items=False
        )
        if not sites:
            sites = await self.call(
                "sites_list search '*'",
                "sites_list",
                {"query": "*", "top": 5},
                require_items=False,
            )
        if sites:
            s = sites[0]
            await self.call(
                "sites_get first site", "sites_get", {"site": s["id"], "tenant": s["tenant"]}
            )


READABLE = {"docx", "xlsx", "xlsm", "pptx", "pdf", "txt", "csv", "eml", "html"}


def _days(n: int) -> str:
    import datetime as dt

    return (dt.datetime.now(dt.UTC) + dt.timedelta(days=n)).strftime("%Y-%m-%dT%H:%M:%SZ")


async def wave1(config: Path, guest: str | None, expected_errors: list[str]) -> bool:
    status = collect_status(config)
    ident = status["identity"] or {}
    print(f"identity: {ident.get('upn')}  client fallback: {status['client']['fallback']}")
    print("tenants: " + ", ".join(f"{t['tenant']}={t['state']}" for t in status["tenants"]))
    if not ident:
        print("Not logged in: run `o365-mcp login` first.")
        return False
    rt = build_runtime(config)
    expected = {rt.registry.resolve(t).label for t in expected_errors}
    async with Client(create_server(rt)) as client:
        tools = {t.name for t in (await client.list_tools()).tools}
        print(f"tools: {len(tools)}")
        w = Wave1(client, expected, guest)
        for section in (w.mail, w.calendar, w.teams, w.files):
            print(f"--- {section.__name__}")
            await section()
    return all(w.results)


def main() -> int:
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawTextHelpFormatter)
    p.add_argument("--wave", type=int, required=True, choices=[0, 1])
    p.add_argument("--config", type=Path, default=None)
    p.add_argument("--guest", help="also query this guest tenant explicitly")
    p.add_argument(
        "--expect-error",
        action="append",
        default=[],
        metavar="TENANT",
        help="errors from this tenant are expected (e.g. missing consent); repeatable",
    )
    p.add_argument("--write", action="store_true", help="write checks (none in waves 0 and 1)")
    args = p.parse_args()
    if args.write:
        print("Waves 0 and 1 have no write checks.")
    config = (args.config or default_config_path()).expanduser()
    run = wave1 if args.wave == 1 else wave0
    ok = asyncio.run(run(config, args.guest, args.expect_error))
    print("RESULT:", "PASS" if ok else "FAIL")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
