"""ARM tenant discovery: state.json, include fallback, no repeated failures."""

from __future__ import annotations

import httpx
import pytest
import respx
from conftest import (
    ARM_TENANTS,
    GUEST_DOMAIN,
    HOME,
    HOME_TID,
    IDENTITY,
    err_result,
    make_config,
)

from o365_mcp.constants import ARM_DEFAULT_SCOPE, ARM_TENANTS_URL
from o365_mcp.discovery import discover, should_auto_discover
from o365_mcp.runtime import build_runtime
from o365_mcp.tenants import TenantRegistry


def only_identity(store):
    store.update(lambda d: d.update(identity=dict(IDENTITY), login_epoch=1))


@respx.mock
async def test_discovery_writes_tenants_to_state(world, paths, store):
    only_identity(store)
    route = respx.get(ARM_TENANTS_URL).mock(
        return_value=httpx.Response(200, json={"value": ARM_TENANTS})
    )
    rt = build_runtime(paths.config, config=make_config(), app_factory=world.factory, cache=1)
    result = await discover(rt.provider, store, HOME, httpx.AsyncClient())
    assert result.status == "ok"
    assert route.calls[0].request.headers["Authorization"] == f"Bearer at-{HOME_TID}"
    silent = [c for c in world.calls if c[0] == "silent"]
    assert silent[0][3]["scopes"] == [ARM_DEFAULT_SCOPE]
    disc = store.load()["discovery"]
    assert disc["status"] == "ok"
    assert {t["defaultDomain"] for t in disc["tenants"]} == {"contoso.com", GUEST_DOMAIN}
    assert {t["tenantCategory"] for t in disc["tenants"]} == {"Home"}
    tenants = TenantRegistry(make_config(), store).all()
    assert [t.label for t in tenants] == ["contoso.com", GUEST_DOMAIN]
    # ARM reports tenantCategory "Home" for guest tenants too; home comes from the identity.
    assert [(t.category, t.is_home) for t in tenants] == [("Home", True), ("Home", False)]


@respx.mock
async def test_second_discovery_reports_added_and_removed(world, paths, store):
    only_identity(store)
    rt = build_runtime(paths.config, config=make_config(), app_factory=world.factory, cache=1)
    respx.get(ARM_TENANTS_URL).mock(
        side_effect=[
            httpx.Response(200, json={"value": ARM_TENANTS[:1]}),
            httpx.Response(200, json={"value": ARM_TENANTS[1:]}),
        ]
    )
    await rt.discover()
    rt.take_notices()
    second = await rt.discover()
    assert second is not None
    assert second.added == [GUEST_DOMAIN]
    assert second.removed == ["contoso.com"]
    notices = rt.take_notices()
    assert any(GUEST_DOMAIN in n for n in notices)
    assert any("no longer" in n for n in notices)


@respx.mock
async def test_without_arm_consent_include_is_used_with_warning(world, paths, store):
    only_identity(store)
    world.silent[HOME_TID] = err_result(65001)
    cfg = make_config(include=[GUEST_DOMAIN])
    rt = build_runtime(paths.config, config=cfg, app_factory=world.factory, cache=1)
    route = respx.get(ARM_TENANTS_URL)
    result = await rt.discover()
    assert result is not None
    assert result.status == "error"
    assert result.error is not None
    assert result.error["classification"] == "consent_required"
    assert not route.called
    assert any("include" in n for n in rt.take_notices())
    assert [t.label for t in rt.registry.all()] == ["contoso.com", GUEST_DOMAIN]
    # an ARM failure must not block Graph in the home tenant
    assert store.load()["negative"] == {}
    # same epoch: the server does not repeat it automatically; after login it does
    assert not should_auto_discover(store.load())
    store.record_login(None)
    assert should_auto_discover(store.load())


@respx.mock
async def test_foreign_next_link_is_rejected(world, paths, store):
    only_identity(store)
    respx.get(ARM_TENANTS_URL).mock(
        return_value=httpx.Response(
            200, json={"value": ARM_TENANTS, "nextLink": "https://evil.example/tenants"}
        )
    )
    rt = build_runtime(paths.config, config=make_config(), app_factory=world.factory, cache=1)
    result = await rt.discover()
    assert result is not None
    assert result.status == "error"


@pytest.mark.parametrize("status", ["never", "ok"])
def test_should_auto_discover(status):
    assert should_auto_discover({"login_epoch": 1, "discovery": {"status": status, "epoch": 1}})
