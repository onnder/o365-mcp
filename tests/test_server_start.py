"""Starting the server makes no network call; discovery is lazy and shared."""

from __future__ import annotations

import asyncio
from typing import Any

import anyio
import pytest
from conftest import logged_in_state, seed_cache
from mcp import Client
from mcp.server import MCPServer

from o365_mcp import cli
from o365_mcp.runtime import Runtime, build_runtime
from o365_mcp.server import create_server
from o365_mcp.tokencache import build_token_cache


def write_config(paths) -> None:
    paths.ensure_dir()
    paths.config.write_text('client_id = "cccccccc-cccc-cccc-cccc-cccccccccccc"\n')


def spy_discover(monkeypatch: pytest.MonkeyPatch, delay: float = 0.0) -> list[int]:
    calls: list[int] = []

    async def fake(self: Runtime) -> None:
        calls.append(1)
        await asyncio.sleep(delay)

    monkeypatch.setattr(Runtime, "discover", fake)
    return calls


async def test_start_and_list_tools_without_network(paths, store, no_network, monkeypatch):
    """Real MSAL, real token cache, logged-in state: start + tools/list touch no socket."""
    write_config(paths)
    logged_in_state(store)
    seed_cache(build_token_cache(paths))
    calls = spy_discover(monkeypatch)
    rt = build_runtime(paths.config)  # default MSAL factory and PersistedTokenCache
    before = paths.state.read_text()
    async with Client(create_server(rt)) as client:
        names = {t.name for t in (await client.list_tools()).tools}
    assert {"me_get", "graph_get"} <= names
    assert calls == []
    assert paths.state.read_text() == before


def test_cli_serve_starts_without_network(paths, store, no_network, monkeypatch, capsys):
    """`o365-mcp serve` (identity check + server start + tools/list) with sockets blocked."""
    write_config(paths)
    logged_in_state(store)
    seed_cache(build_token_cache(paths))
    calls = spy_discover(monkeypatch)
    listed: list[set[str]] = []

    def fake_run(self: MCPServer, *args: Any, **kwargs: Any) -> None:
        async def session() -> None:
            async with Client(self) as client:
                listed.append({t.name for t in (await client.list_tools()).tools})

        anyio.run(session)

    monkeypatch.setattr(MCPServer, "run", fake_run)
    assert cli.main(["--config", str(paths.config), "serve"]) == 0
    assert len(listed) == 1 and {"me_get", "graph_get"} <= listed[0]
    assert calls == []


async def test_first_tool_call_runs_one_shared_discovery(paths, store, world, monkeypatch):
    logged_in_state(store)
    calls = spy_discover(monkeypatch, delay=0.05)
    rt = build_runtime(paths.config, app_factory=world.factory, cache=1)

    async def fake_page(*args: Any, **kwargs: Any):
        return [{"id": "x"}], None, {}

    monkeypatch.setattr(rt.graph, "get_page", fake_page)
    async with Client(create_server(rt)) as client:
        await asyncio.gather(*(client.call_tool("me_get", {}) for _ in range(3)))
        await client.call_tool("graph_get", {"path": "/me"})
    assert calls == [1]


async def test_no_auto_discovery_after_failure_in_same_epoch(paths, store, world, monkeypatch):
    logged_in_state(store)
    store.update(lambda d: d["discovery"].update(status="error", epoch=d["login_epoch"]))
    calls = spy_discover(monkeypatch)
    rt = build_runtime(paths.config, app_factory=world.factory, cache=1)

    async def fake_page(*args: Any, **kwargs: Any):
        return [], None, {}

    monkeypatch.setattr(rt.graph, "get_page", fake_page)
    async with Client(create_server(rt)) as client:
        await client.call_tool("me_get", {})
    assert calls == []
