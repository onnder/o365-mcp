"""config.toml, state.json, token cache files: parsing, permissions, locking."""

from __future__ import annotations

import fcntl
import os
import stat
import threading
import time

import pytest
from conftest import GUEST_DOMAIN, GUEST_TID, HOME_TID, OTHER_TID, logged_in_state, make_config
from msal_extensions import CrossPlatLock

from o365_mcp.config import ConfigError, load_config, parse_config
from o365_mcp.errors import TenantError
from o365_mcp.state import StateStore
from o365_mcp.tenants import TenantRegistry
from o365_mcp.tokencache import build_token_cache, is_legacy_cache


def mode(path) -> int:
    return stat.S_IMODE(os.stat(path).st_mode)


def test_missing_config_uses_fallback_client_with_warning(tmp_path):
    cfg = load_config(tmp_path / "nope.toml")
    assert cfg.uses_fallback_client
    assert any("client_id" in w for w in cfg.warnings)


def test_config_parsing(tmp_path):
    p = tmp_path / "config.toml"
    p.write_text(
        'client_id = "cccccccc-cccc-cccc-cccc-cccccccccccc"\n'
        "[tenants]\n"
        'include = ["fabrikam.com"]\n'
        'exclude = ["tailspin.com"]\n'
        "[tenants.aliases]\n"
        'fab = "fabrikam.com"\n'
        "[tenants.client_override]\n"
        '"fabrikam.com" = "dddddddd-dddd-dddd-dddd-dddddddddddd"\n'
    )
    cfg = load_config(p)
    assert cfg.client_id == "cccccccc-cccc-cccc-cccc-cccccccccccc"
    assert cfg.include == ("fabrikam.com",)
    assert cfg.exclude == ("tailspin.com",)
    assert cfg.aliases == {"fab": "fabrikam.com"}
    assert cfg.client_override == {"fabrikam.com": "dddddddd-dddd-dddd-dddd-dddddddddddd"}
    assert cfg.warnings == ()


@pytest.mark.parametrize(
    "data",
    [
        {"client_id": "not-a-guid"},
        {"tenants": {"include": "fabrikam.com"}},
        {"tenants": {"client_override": {"fabrikam.com": "x"}}},
    ],
)
def test_invalid_config(data):
    with pytest.raises(ConfigError):
        parse_config(data)


def test_state_file_mode_600_and_atomic(paths, store):
    logged_in_state(store)
    assert mode(paths.state) == 0o600
    assert mode(paths.dir) == 0o700


def test_token_cache_mode_600_even_if_file_existed(paths, store):
    paths.ensure_dir()
    paths.token_cache.write_text("")
    os.chmod(paths.token_cache, 0o644)
    cache = build_token_cache(paths)
    assert mode(paths.token_cache) == 0o600
    cache.modify  # noqa: B018 - PersistedTokenCache instance
    assert type(cache).__name__ == "PersistedTokenCache"


def test_legacy_cache_detection(paths, store):
    paths.ensure_dir()
    paths.token_cache.write_bytes(b"x")
    assert is_legacy_cache(paths)
    logged_in_state(store)
    assert not is_legacy_cache(paths)


def test_state_lock_blocks_concurrent_writer(paths, store):
    logged_in_state(store)
    fd = os.open(paths.state_lock, os.O_RDWR | os.O_CREAT, 0o600)
    fcntl.flock(fd, fcntl.LOCK_EX)
    done = threading.Event()

    def writer():
        store.record_failure(GUEST_TID, {"classification": "x"})
        done.set()

    t = threading.Thread(target=writer)
    t.start()
    time.sleep(0.3)
    assert not done.is_set(), "writer must wait for the lock"
    fcntl.flock(fd, fcntl.LOCK_UN)
    os.close(fd)
    t.join(5)
    assert done.is_set()
    assert GUEST_TID in store.load()["negative"]


def test_token_cache_lock_blocks_concurrent_writer(paths, store):
    logged_in_state(store)
    cache = build_token_cache(paths)
    lock_path = str(paths.token_cache) + ".lockfile"
    done = threading.Event()

    def writer():
        from conftest import seed_cache

        seed_cache(cache)
        done.set()

    with CrossPlatLock(lock_path):
        t = threading.Thread(target=writer)
        t.start()
        time.sleep(0.5)
        assert not done.is_set(), "token cache write must wait for the lock"
    t.join(10)
    assert done.is_set()
    assert paths.token_cache.stat().st_size > 0
    assert mode(paths.token_cache) == 0o600


# --- tenants: include, exclude, aliases ---------------------------------------------


def test_registry_discovered_include_exclude_alias(paths, store):
    logged_in_state(store)
    cfg = make_config(
        include=[OTHER_TID, "tailspin.com"],
        exclude=["fab"],
        aliases={"fab": GUEST_DOMAIN, "home": "contoso.com"},
    )
    reg = TenantRegistry(cfg, store)
    labels = [t.label for t in reg.all()]
    assert labels[0] == "contoso.com"  # home first
    assert set(labels) == {"contoso.com", GUEST_DOMAIN, OTHER_TID, "tailspin.com"}
    available, _failed = reg.partition()
    assert GUEST_DOMAIN not in [t.label for t in available]
    assert reg.resolve("HOME").tenant_id == HOME_TID
    assert reg.resolve(GUEST_TID).label == GUEST_DOMAIN
    assert reg.resolve("contoso.onmicrosoft.com").tenant_id == HOME_TID
    with pytest.raises(TenantError) as exc:
        reg.resolve("unknown.example")
    assert exc.value.error["classification"] == "unknown_tenant"


def test_registry_without_discovery_uses_include_and_upn_domain(paths, store):
    logged_in_state(store, discovered=False)
    reg = TenantRegistry(make_config(include=[GUEST_DOMAIN]), store)
    tenants = reg.all()
    assert [t.label for t in tenants] == ["contoso.com", GUEST_DOMAIN]
    assert tenants[0].is_home and tenants[0].tenant_id == HOME_TID
    assert tenants[1].authority_id == GUEST_DOMAIN


def test_negative_entry_from_old_epoch_is_ignored(paths, store):
    logged_in_state(store)
    store.record_failure(GUEST_TID, {"classification": "admin_guest_tenant"})
    assert store.negative_entry(GUEST_TID) is not None
    store.record_logout()
    assert store.negative_entry(GUEST_TID) is None
    StateStore(paths).load()  # still a valid file
