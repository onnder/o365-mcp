"""Fan-out: merge, errors, skipped guests, per-tenant cursor."""

from __future__ import annotations

import pytest
from conftest import GUEST_DOMAIN, GUEST_TID, HOME_TID, logged_in_state, make_config

from o365_mcp.errors import AuthError
from o365_mcp.fanout import CursorError, decode_cursor, encode_cursor, fan_out
from o365_mcp.tenants import Tenant, TenantRegistry

G = "https://graph.microsoft.com/v1.0"


def registry(store, **cfg) -> TenantRegistry:
    return TenantRegistry(make_config(**cfg), store)


class Recorder:
    def __init__(self, pages=None, fail=None):
        self.pages = pages or {}
        self.fail = fail or {}
        self.calls: list[tuple[str, str | None]] = []

    async def __call__(self, tenant: Tenant, link: str | None):
        self.calls.append((tenant.label, link))
        if tenant.label in self.fail:
            raise self.fail[tenant.label]
        return self.pages.get((tenant.label, link), ([{"id": f"{tenant.label}-x"}], None))


async def test_merges_two_tenants_with_tenant_label(store):
    logged_in_state(store)
    rec = Recorder()
    env = await fan_out(registry(store), service="teams", fetch=rec)
    assert [i["tenant"] for i in env["items"]] == ["contoso.com", GUEST_DOMAIN]
    assert env["errors"] == [] and env["skipped"] == [] and env["next"] is None
    assert env["tenants"] == {"contoso.com": "Contoso", GUEST_DOMAIN: "Fabrikam"}


async def test_error_of_one_tenant_goes_to_errors(store):
    logged_in_state(store)
    err = AuthError(
        {
            "tenant": GUEST_DOMAIN,
            "classification": "consent_required",
            "error_codes": [65001],
            "correlation_id": "c",
            "command": f"o365-mcp login --tenant {GUEST_DOMAIN}",
        }
    )
    rec = Recorder(fail={GUEST_DOMAIN: err})
    env = await fan_out(registry(store), service="teams", fetch=rec)
    assert [i["tenant"] for i in env["items"]] == ["contoso.com"]
    assert env["errors"][0]["tenant"] == GUEST_DOMAIN
    assert env["errors"][0]["error_codes"] == [65001]
    assert env["errors"][0]["command"].endswith(GUEST_DOMAIN)


async def test_guest_is_skipped_for_mail(store):
    logged_in_state(store)
    rec = Recorder()
    env = await fan_out(registry(store), service="mail", fetch=rec)
    assert [c[0] for c in rec.calls] == ["contoso.com"]
    assert env["skipped"] == [{"tenant": GUEST_DOMAIN, "reason": "service_unavailable_for_guest"}]


async def test_explicit_guest_for_mail_is_an_error(store):
    logged_in_state(store)
    rec = Recorder()
    env = await fan_out(registry(store), service="mail", fetch=rec, tenant=GUEST_DOMAIN)
    assert rec.calls == []
    assert env["errors"][0]["classification"] == "service_unavailable_for_guest"


async def test_negative_cached_tenant_reported_without_call(store):
    logged_in_state(store)
    store.record_failure(
        GUEST_TID, {"tenant": GUEST_DOMAIN, "classification": "admin_guest_tenant"}
    )
    rec = Recorder()
    env = await fan_out(registry(store), service="teams", fetch=rec)
    assert [c[0] for c in rec.calls] == ["contoso.com"]
    assert env["errors"] == [
        {"tenant": GUEST_DOMAIN, "classification": "admin_guest_tenant", "cached": True}
    ]


async def test_excluded_tenant_is_not_queried(store):
    logged_in_state(store)
    rec = Recorder()
    env = await fan_out(registry(store, exclude=[GUEST_DOMAIN]), service="teams", fetch=rec)
    assert [c[0] for c in rec.calls] == ["contoso.com"]
    assert env["errors"] == [] and env["skipped"] == []


async def test_cursor_continues_only_tenants_with_more_data(store):
    logged_in_state(store)
    home_next = f"{G}/me/joinedTeams?$skiptoken=h"
    rec = Recorder(pages={("contoso.com", None): ([{"id": "h1"}], home_next)})
    env = await fan_out(registry(store), service="teams", fetch=rec)
    assert env["next"] is not None
    assert decode_cursor(env["next"]) == {HOME_TID: home_next}

    rec2 = Recorder(pages={("contoso.com", home_next): ([{"id": "h2"}], None)})
    env2 = await fan_out(registry(store), service="teams", fetch=rec2, cursor=env["next"])
    assert rec2.calls == [("contoso.com", home_next)]
    assert [i["id"] for i in env2["items"]] == ["h2"]
    assert env2["next"] is None


def test_cursor_rejects_foreign_urls_and_garbage():
    bad = encode_cursor({HOME_TID: "https://evil.example/x"})
    assert bad is not None
    with pytest.raises(CursorError):
        decode_cursor(bad)
    with pytest.raises(CursorError):
        decode_cursor("not-a-cursor")


async def test_no_tenants_means_login_required(store):
    rec = Recorder()
    env = await fan_out(registry(store), service="teams", fetch=rec)
    assert env["errors"][0]["command"] == "o365-mcp login"
    assert rec.calls == []


async def test_unknown_explicit_tenant(store):
    logged_in_state(store)
    env = await fan_out(registry(store), service="teams", fetch=Recorder(), tenant="nope.example")
    assert env["errors"][0]["classification"] == "unknown_tenant"
