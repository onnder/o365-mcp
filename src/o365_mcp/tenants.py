"""Tenants of the identity: discovered, included, excluded, aliased (spec §3.1).

A tenant is *available* when it is discovered (or listed in ``include``), is not in
``exclude`` and has no valid negative cache entry.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

from .config import Config, is_guid
from .errors import UNKNOWN_TENANT, TenantError
from .state import StateStore


@dataclass(frozen=True)
class Tenant:
    tenant_id: str | None
    domain: str | None = None
    name: str | None = None
    category: str | None = None
    source: str = "discovered"  # home | discovered | include
    is_home: bool = False
    domains: tuple[str, ...] = field(default=())

    @property
    def key(self) -> str:
        """Stable key for state.json and cursors."""
        return (self.tenant_id or self.domain or "").lower()

    @property
    def label(self) -> str:
        """How tools and errors name the tenant: primary domain, else tenant ID."""
        return self.domain or self.tenant_id or "?"

    @property
    def authority_id(self) -> str:
        return self.tenant_id or self.domain or "organizations"

    def names(self) -> set[str]:
        out = {d.lower() for d in self.domains}
        if self.tenant_id:
            out.add(self.tenant_id.lower())
        if self.domain:
            out.add(self.domain.lower())
        return out

    def describe(self) -> dict[str, Any]:
        return {
            "tenant": self.label,
            "name": self.name,
            "tenant_id": self.tenant_id,
            "home": self.is_home,
            "category": self.category,
            "source": self.source,
        }


def _from_arm(entry: dict[str, Any], home_tid: str | None) -> Tenant:
    tid = entry.get("tenantId") or entry.get("tenant_id")
    domain = entry.get("defaultDomain") or entry.get("default_domain")
    domains = tuple(entry.get("domains") or ())
    return Tenant(
        tenant_id=tid,
        domain=domain,
        name=entry.get("displayName") or entry.get("display_name"),
        category=entry.get("tenantCategory") or entry.get("category"),
        source="discovered",
        is_home=bool(home_tid and tid and tid.lower() == home_tid.lower()),
        domains=domains,
    )


class TenantRegistry:
    def __init__(self, config: Config, store: StateStore) -> None:
        self.config = config
        self.store = store

    # Built fresh from state on every call: the CLI may change state.json while the
    # server runs, and the file is tiny.
    def all(self, data: dict[str, Any] | None = None) -> list[Tenant]:
        data = data if data is not None else self.store.load()
        identity = data.get("identity") or {}
        home_tid = identity.get("home_tenant_id")
        tenants: list[Tenant] = [
            _from_arm(t, home_tid) for t in (data.get("discovery") or {}).get("tenants", [])
        ]

        def find(name: str) -> Tenant | None:
            name = name.lower()
            return next((t for t in tenants if name in t.names()), None)

        if home_tid and find(home_tid) is None:
            upn = identity.get("upn") or ""
            domain = upn.split("@", 1)[1].lower() if "@" in upn else None
            tenants.insert(
                0, Tenant(tenant_id=home_tid, domain=domain, source="home", is_home=True)
            )
        for item in self.config.include:
            resolved = self.config.aliases.get(item.lower(), item)
            if find(resolved) is None:
                guid = is_guid(resolved)
                tenants.append(
                    Tenant(
                        tenant_id=resolved.lower() if guid else None,
                        domain=None if guid else resolved.lower(),
                        source="include",
                    )
                )
        tenants.sort(key=lambda t: (not t.is_home, t.label))
        return tenants

    def is_excluded(self, tenant: Tenant) -> bool:
        names = tenant.names()
        for item in self.config.exclude:
            resolved = self.config.aliases.get(item.lower(), item).lower()
            if resolved in names:
                return True
        return False

    def resolve(self, identifier: str, data: dict[str, Any] | None = None) -> Tenant:
        """Domain, alias or tenant ID -> Tenant. Unknown identifiers are an error."""
        data = data if data is not None else self.store.load()
        wanted = identifier.strip().lower()
        wanted = self.config.aliases.get(wanted, wanted).lower()
        tenants = self.all(data)
        for tenant in tenants:
            if wanted in tenant.names():
                return tenant
        raise TenantError(
            {
                "tenant": identifier,
                "classification": UNKNOWN_TENANT,
                "message": f"Unknown tenant '{identifier}'.",
                "known": [t.label for t in tenants if not self.is_excluded(t)],
                "command": "o365-mcp tenants list",
            }
        )

    def home(self, data: dict[str, Any] | None = None) -> Tenant | None:
        return next((t for t in self.all(data) if t.is_home), None)

    def status(self, tenant: Tenant, data: dict[str, Any]) -> tuple[str, dict | None]:
        if self.is_excluded(tenant):
            return "excluded", None
        err = self.store.negative_entry(tenant.key, data)
        if err is not None:
            return "error", err
        return "available", None

    def partition(
        self, data: dict[str, Any] | None = None
    ) -> tuple[list[Tenant], list[tuple[Tenant, dict]]]:
        """(available tenants, [(tenant, cached error)]) - excluded tenants are omitted."""
        data = data if data is not None else self.store.load()
        available: list[Tenant] = []
        failed: list[tuple[Tenant, dict]] = []
        for tenant in self.all(data):
            state, err = self.status(tenant, data)
            if state == "available":
                available.append(tenant)
            elif state == "error" and err is not None:
                failed.append((tenant, err))
        return available, failed
