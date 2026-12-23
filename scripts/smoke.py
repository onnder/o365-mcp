#!/usr/bin/env python3
"""Smoke test against the real tenants. Run by the user, never by an agent.

Wave 0 is read-only: it calls the MCP tools in-process through the MCP protocol with
silent auth only (no login is ever started; a failing tenant lands in the negative cache
and is not retried).

    .venv/bin/python scripts/smoke.py --wave 0 [--config PATH] [--guest DOMAIN]
        [--expect-error TENANT]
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


def _summary(name: str, is_error: bool, body: dict[str, Any], expected: set[str]) -> bool:
    items = body.get("items", [])
    per_tenant: dict[str, int] = {}
    for item in items:
        per_tenant[item.get("tenant", "?")] = per_tenant.get(item.get("tenant", "?"), 0) + 1
    unexpected = [e for e in body.get("errors", []) if e.get("tenant") not in expected]
    ok = not is_error and not unexpected and bool(items)
    print(f"[{'PASS' if ok else 'FAIL'}] {name}")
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


def main() -> int:
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawTextHelpFormatter)
    p.add_argument("--wave", type=int, required=True, choices=[0])
    p.add_argument("--config", type=Path, default=None)
    p.add_argument("--guest", help="also query this guest tenant explicitly")
    p.add_argument(
        "--expect-error",
        action="append",
        default=[],
        metavar="TENANT",
        help="errors from this tenant are expected (e.g. missing consent); repeatable",
    )
    p.add_argument("--write", action="store_true", help="write checks (none in wave 0)")
    args = p.parse_args()
    if args.write:
        print("Wave 0 has no write checks.")
    config = (args.config or default_config_path()).expanduser()
    ok = asyncio.run(wave0(config, args.guest, args.expect_error))
    print("RESULT:", "PASS" if ok else "FAIL")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
