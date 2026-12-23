"""Wiring shared by ``serve``, ``status --probe``, ``tenants refresh`` and the smoke test."""

from __future__ import annotations

import logging
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import httpx

from .auth import AppFactory, TokenProvider
from .config import Config, Paths, load_config
from .discovery import DiscoveryResult, discover
from .graph import GraphClient
from .state import StateStore
from .tenants import TenantRegistry

log = logging.getLogger(__name__)


@dataclass
class Runtime:
    config: Config
    paths: Paths
    store: StateStore
    registry: TenantRegistry
    provider: TokenProvider
    graph: GraphClient
    notices: list[str] = field(default_factory=list)

    def take_notices(self) -> list[str]:
        out, self.notices = self.notices, []
        return out

    async def discover(self) -> DiscoveryResult | None:
        home = self.registry.home()
        if home is None:
            return None
        result = await discover(self.provider, self.store, home, self.graph.http)
        if result.added:
            self.notices.append(f"New tenants discovered: {', '.join(result.added)}")
        if result.removed:
            self.notices.append(f"Tenants no longer listed: {', '.join(result.removed)}")
        self.notices.extend(result.warnings)
        return result

    async def aclose(self) -> None:
        await self.graph.aclose()


def build_runtime(
    config_path: Path,
    *,
    config: Config | None = None,
    app_factory: AppFactory | None = None,
    cache: Any | None = None,
    http: httpx.AsyncClient | None = None,
    transfer_http: httpx.AsyncClient | None = None,
) -> Runtime:
    paths = Paths(config_path)
    config = config or load_config(config_path)
    store = StateStore(paths)
    registry = TenantRegistry(config, store)
    provider = TokenProvider(config, paths, store, registry, app_factory=app_factory, cache=cache)
    graph = GraphClient(provider, http=http, transfer_http=transfer_http)
    rt = Runtime(config, paths, store, registry, provider, graph)
    rt.notices.extend(config.warnings)
    return rt
