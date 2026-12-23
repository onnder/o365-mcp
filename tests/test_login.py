"""`o365-mcp login`: one interactive attempt, never a loop."""

from __future__ import annotations

import io

import pytest
from conftest import (
    CLIENT,
    GUEST_DOMAIN,
    GUEST_TID,
    HOME_TID,
    IDENTITY,
    OID,
    UPN,
    FakeWorld,
    err_result,
    logged_in_state,
    make_config,
    seed_cache,
)

from o365_mcp import login as login_mod
from o365_mcp.config import parse_config
from o365_mcp.constants import GRAPH_DEFAULT_SCOPE, TIER_A_SCOPES, TIER_B_SCOPES
from o365_mcp.login import run_login


def success(oid: str = OID, tid: str = HOME_TID, upn: str = UPN) -> dict:
    return {
        "access_token": "at",
        "id_token_claims": {"oid": oid, "tid": tid, "preferred_username": upn},
    }


def login(world, paths, **kw):
    world.strict = False
    out, err = io.StringIO(), io.StringIO()
    code, identity = run_login(
        kw.pop("config", make_config()),
        paths,
        app_factory=world.factory,
        out=out,
        err=err,
        **kw,
    )
    return code, identity, out.getvalue(), err.getvalue()


INTERACTIVE = {"interactive", "initiate_device_flow", "acquire_token_by_device_flow"}


def interactive_calls(world: FakeWorld) -> list[str]:
    return [n for n in world.names() if n in INTERACTIVE]


def test_failure_makes_exactly_one_attempt_and_reports_details(world, paths):
    world.interactive = err_result(50076, "interaction_required")
    code, identity, _, err = login(world, paths)
    assert code == 1
    assert identity is None
    assert interactive_calls(world) == ["interactive"]
    assert "silent" not in world.names()
    for needle in ("50076", "corr-1", "trace-1", "no retry"):
        assert needle in err


def test_exception_is_reported_not_retried(world, paths):
    world.interactive = RuntimeError("no browser")
    code, _, _, err = login(world, paths)
    assert code == 1
    assert interactive_calls(world) == ["interactive"]
    assert "no browser" in err


def test_device_code_without_user_code_stops_before_polling(world, paths):
    world.device_flow = {"error": "invalid_client", "error_codes": [7000218]}
    code, *_ = login(world, paths, device_code=True)
    assert code == 1
    assert interactive_calls(world) == ["initiate_device_flow"]


def test_device_code_one_poll_on_failure(world, paths):
    world.device_flow = {"user_code": "ABC", "message": "go to the device login page"}
    world.interactive = err_result(53003, "access_denied")
    code, _, out, err = login(world, paths, device_code=True)
    assert code == 1
    assert interactive_calls(world) == ["initiate_device_flow", "acquire_token_by_device_flow"]
    assert "device login page" in out
    assert "53003" in err


def test_success_records_identity_and_new_epoch(world, paths, store):
    logged_in_state(store)
    store.record_failure(GUEST_TID, {"classification": "admin_guest_tenant"})
    store.update(lambda d: d.update(identity=None))
    world.interactive = success()
    code, identity, _, _ = login(world, paths)
    assert code == 0
    assert identity is not None
    assert identity["oid"] == OID
    assert identity["home_tenant_id"] == HOME_TID
    assert identity["upn"] == UPN
    data = store.load()
    assert data["login_epoch"] == 2
    assert data["negative"] == {}
    assert interactive_calls(world) == ["interactive"]
    assert world.apps[0].authority.endswith("/organizations")


def test_relogin_uses_home_authority_and_login_hint(world, paths, store):
    logged_in_state(store)
    world.interactive = success()
    code, *_ = login(world, paths)
    assert code == 0
    assert world.apps[0].authority.endswith(f"/{HOME_TID}")
    assert world.calls[0][3]["login_hint"] == UPN


def test_other_identity_is_refused(world, paths, store):
    logged_in_state(store)
    world.interactive = success(oid="bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb")
    code, *_ = login(world, paths)
    assert code == 3
    assert store.load()["identity"]["oid"] == OID


def test_guest_login_uses_guest_authority(world, paths, store, monkeypatch):
    logged_in_state(store)

    def cache_with_identity(p):
        import msal

        cache = msal.SerializableTokenCache()
        seed_cache(cache)
        return cache

    monkeypatch.setattr(login_mod, "build_token_cache", cache_with_identity)
    world.interactive = success(oid="99999999-9999-9999-9999-999999999999", tid=GUEST_TID)
    code, *_ = login(world, paths, tenant=GUEST_DOMAIN)
    assert code == 0
    assert world.apps[0].authority.endswith(f"/{GUEST_TID}")
    assert store.load()["identity"] == IDENTITY  # unchanged by a guest login


def test_guest_login_requires_home_login_first(world, paths):
    code, *_ = login(world, paths, tenant=GUEST_DOMAIN)
    assert code == 2
    assert world.calls == []


def test_legacy_cache_is_left_untouched(world, paths):
    paths.ensure_dir()
    paths.token_cache.write_bytes(b"old-cache")
    code, _, _, err = login(world, paths)
    assert code == 2
    assert world.calls == []
    assert paths.token_cache.read_bytes() == b"old-cache"
    assert "untouched" in err


@pytest.mark.parametrize(
    ("config", "tier_b", "expected"),
    [
        (make_config(), False, [GRAPH_DEFAULT_SCOPE]),
        (parse_config({}), False, list(TIER_A_SCOPES)),
        (parse_config({}), True, list(TIER_B_SCOPES)),
    ],
)
def test_scopes(world, paths, config, tier_b, expected):
    world.interactive = success()
    login(world, paths, config=config, tier_b=tier_b)
    assert world.calls[0][3]["scopes"] == expected


def test_fallback_client_is_graph_cli(world, paths):
    world.interactive = success()
    login(world, paths, config=parse_config({}))
    assert world.apps[0].client_id == "14d82eec-204b-4c2f-b7e8-296a70dab67e"
    assert world.apps[0].client_id != CLIENT


@pytest.mark.parametrize(
    "result",
    [
        # "Need admin approval" -> "Return to the application without granting consent"
        {"error": "access_denied", "error_description": "The user has denied access."},
        err_result(65001, "invalid_grant"),
        err_result(65004, "access_denied"),
        err_result(90094, "invalid_grant"),
        err_result(90095, "invalid_grant"),
    ],
)
def test_guest_consent_refusal_is_admin_guest_not_login_required(
    world, paths, store, monkeypatch, result
):
    logged_in_state(store)

    def cache_with_identity(p):
        import msal

        cache = msal.SerializableTokenCache()
        seed_cache(cache)
        return cache

    monkeypatch.setattr(login_mod, "build_token_cache", cache_with_identity)
    world.interactive = result
    code, _, _, err = login(world, paths, tenant=GUEST_DOMAIN)
    assert code == 1
    assert interactive_calls(world) == ["interactive"]
    assert "classification: admin_guest_tenant" in err
    assert "login_required" not in err
    assert "do not repeat the login" in err
    assert "One interactive login is needed" not in err


def test_home_access_denied_is_admin_home(world, paths):
    world.interactive = {"error": "access_denied", "error_description": "denied"}
    code, _, _, err = login(world, paths)
    assert code == 1
    assert "classification: admin_home_tenant" in err


def test_interactive_flag_does_not_change_other_errors(world, paths):
    world.interactive = err_result(50076, "interaction_required")
    code, _, _, err = login(world, paths)
    assert code == 1
    assert "classification: login_required" in err
