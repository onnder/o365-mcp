"""CLI: help, offline status, tenants list, logout, identity check at serve."""

from __future__ import annotations

import json

import msal
import pytest
from conftest import GUEST_DOMAIN, GUEST_TID, logged_in_state, seed_cache

from o365_mcp import cli
from o365_mcp.tokencache import build_token_cache


def run(capsys, *argv: str) -> tuple[int, str, str]:
    code = cli.main(list(argv))
    cap = capsys.readouterr()
    return code, cap.out, cap.err


def write_config(paths) -> None:
    paths.ensure_dir()
    paths.config.write_text('client_id = "cccccccc-cccc-cccc-cccc-cccccccccccc"\n')


def test_help_lists_commands(capsys):
    with pytest.raises(SystemExit):
        cli.main(["--help"])
    out = capsys.readouterr().out
    for cmd in ("serve", "login", "logout", "tenants", "status"):
        assert cmd in out


def test_status_is_offline(capsys, paths, store, no_network):
    write_config(paths)
    logged_in_state(store)
    store.record_failure(
        GUEST_TID, {"classification": "consent_required", "error_codes": [65001], "command": "x"}
    )
    seed_cache(build_token_cache(paths))
    code, out, _ = run(capsys, "--config", str(paths.config), "status")
    assert code == 0
    assert "adele@contoso.com" in out
    assert GUEST_DOMAIN in out and "consent_required" in out
    assert "refresh tokens: 1" in out

    code, out, _ = run(capsys, "--config", str(paths.config), "status", "--json")
    info = json.loads(out)
    assert info["tokens"]["access_tokens"][0]["valid"] is True
    assert {t["tenant"]: t["state"] for t in info["tenants"]} == {
        "contoso.com": "available",
        GUEST_DOMAIN: "error",
    }


def test_status_without_anything(capsys, paths, no_network):
    code, out, _ = run(capsys, "--config", str(paths.config), "status")
    assert code == 0
    assert "not logged in" in out
    assert "fallback" in out


def test_tenants_list_offline(capsys, paths, store, no_network):
    write_config(paths)
    logged_in_state(store)
    code, out, _ = run(capsys, "--config", str(paths.config), "tenants", "list", "--json")
    assert code == 0
    assert [t["tenant"] for t in json.loads(out)] == ["contoso.com", GUEST_DOMAIN]


def test_logout_deletes_cache_and_invalidates_negative_cache(capsys, paths, store):
    write_config(paths)
    logged_in_state(store)
    store.record_failure(GUEST_TID, {"classification": "x"})
    seed_cache(build_token_cache(paths))
    code, *_ = run(capsys, "--config", str(paths.config), "logout", "--yes")
    assert code == 0
    assert not paths.token_cache.exists()
    assert store.negative_entry(GUEST_TID) is None


def test_serve_refuses_foreign_identity(capsys, paths, store, monkeypatch):
    write_config(paths)
    logged_in_state(store)
    seed_cache(build_token_cache(paths), oid="bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb")
    monkeypatch.setattr("o365_mcp.server.create_server", lambda rt: pytest.fail("must not start"))
    code, _, err = run(capsys, "--config", str(paths.config), "serve")
    assert code == 1
    assert "identity" in err


def test_invalid_config_exit_code(capsys, paths):
    paths.ensure_dir()
    paths.config.write_text('client_id = "nope"\n')
    code, _, err = run(capsys, "--config", str(paths.config), "status")
    assert code == 2
    assert "config error" in err


def test_seed_cache_helper_is_real_msal_cache():
    cache = msal.SerializableTokenCache()
    seed_cache(cache)
    assert cache.search(msal.TokenCache.CredentialType.REFRESH_TOKEN, query={})
