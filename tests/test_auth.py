"""Auth layer of the server: silent only, persistent negative cache, classification."""

from __future__ import annotations

import ast
import asyncio
from pathlib import Path

import msal
import pytest
from conftest import (
    GUEST,
    GUEST_DOMAIN,
    GUEST_TID,
    HOME,
    HOME_TID,
    OVERRIDE_CLIENT,
    FakeWorld,
    err_result,
    logged_in_state,
    make_config,
    seed_cache,
)

from o365_mcp.auth import IdentityMismatchError, TokenProvider, check_identity
from o365_mcp.config import Config, Paths
from o365_mcp.errors import (
    ADMIN_GUEST,
    ADMIN_HOME,
    CONFIG_ERROR,
    CONSENT_REQUIRED,
    LOGIN_REQUIRED,
    TRANSIENT,
    AuthError,
    classify,
)
from o365_mcp.state import StateStore
from o365_mcp.tenants import TenantRegistry


def provider(
    world: FakeWorld, paths: Paths, store: StateStore, config: Config | None = None
) -> TokenProvider:
    config = config or make_config()
    return TokenProvider(
        config,
        paths,
        store,
        TenantRegistry(config, store),
        app_factory=world.factory,
        cache=object(),
    )


async def test_silent_success_returns_token(world, paths, store):
    logged_in_state(store)
    tok = await provider(world, paths, store).token(HOME)
    assert tok == f"at-{HOME_TID}"
    assert world.count("silent") == 1
    assert store.load()["negative"] == {}


async def test_one_pca_per_tenant_with_tenant_authority(world, paths, store):
    logged_in_state(store)
    p = provider(world, paths, store)
    await p.token(HOME)
    await p.token(GUEST)
    await p.token(GUEST)
    authorities = sorted(a.authority for a in world.apps)
    assert authorities == [
        f"https://login.microsoftonline.com/{HOME_TID}",
        f"https://login.microsoftonline.com/{GUEST_TID}",
    ]


async def test_failure_goes_to_negative_cache_and_is_not_retried(world, paths, store):
    logged_in_state(store)
    world.silent[GUEST_TID] = err_result(50076, "interaction_required")
    p = provider(world, paths, store)
    with pytest.raises(AuthError) as first:
        await p.token(GUEST)
    assert first.value.error["classification"] == LOGIN_REQUIRED
    assert first.value.error["command"] == f"o365-mcp login --tenant {GUEST_DOMAIN}"
    assert first.value.error["correlation_id"] == "corr-1"
    with pytest.raises(AuthError) as second:
        await p.token(GUEST)
    assert second.value.error["cached"] is True
    assert world.count("silent", GUEST_TID) == 1


async def test_negative_cache_survives_restart_and_login_clears_it(world, paths, store):
    logged_in_state(store)
    world.silent[GUEST_TID] = err_result(50020)
    with pytest.raises(AuthError):
        await provider(world, paths, store).token(GUEST)
    assert GUEST_TID in StateStore(paths).load()["negative"]

    # "restart": brand new objects reading the same state.json
    restarted = FakeWorld()
    restarted.silent_default = world.silent_default
    with pytest.raises(AuthError) as exc:
        await provider(restarted, paths, StateStore(paths)).token(GUEST)
    assert exc.value.error["classification"] == ADMIN_GUEST
    assert restarted.count("silent") == 0

    # login changes the token cache -> new epoch -> entry no longer valid
    StateStore(paths).record_login(None)
    tok = await provider(restarted, paths, StateStore(paths)).token(GUEST)
    assert tok == f"at-{GUEST_TID}"
    assert restarted.count("silent", GUEST_TID) == 1


async def test_tenants_refresh_clears_negative_cache(world, paths, store):
    logged_in_state(store)
    world.silent[GUEST_TID] = err_result(53003)
    p = provider(world, paths, store)
    with pytest.raises(AuthError):
        await p.token(GUEST)
    store.clear_negative()
    del world.silent[GUEST_TID]
    assert await p.token(GUEST) == f"at-{GUEST_TID}"


async def test_guest_failure_keeps_home_working(world, paths, store):
    logged_in_state(store)
    world.silent[GUEST_TID] = err_result(530036)
    p = provider(world, paths, store)
    with pytest.raises(AuthError):
        await p.token(GUEST)
    assert await p.token(HOME) == f"at-{HOME_TID}"


@pytest.mark.parametrize(
    "result",
    [
        None,
        err_result(530036),  # "token will never be usable and should be deleted"
        err_result(65001, "invalid_grant"),
        err_result(50076, "interaction_required"),
        err_result(70043),
    ],
)
async def test_server_never_calls_interactive_or_remove_account(world, paths, store, result):
    logged_in_state(store)
    world.strict = True  # FakeApp raises on interactive/device/remove_account
    world.silent[GUEST_TID] = result
    p = provider(world, paths, store)
    with pytest.raises(AuthError):
        await p.token(GUEST)
    forbidden = {"interactive", "initiate_device_flow", "acquire_token_by_device_flow"}
    assert not forbidden & set(world.names())
    assert "remove_account" not in world.names()


async def test_no_refresh_token_is_login_required(world, paths, store):
    logged_in_state(store)
    world.silent[GUEST_TID] = None
    with pytest.raises(AuthError) as exc:
        await provider(world, paths, store).token(GUEST)
    assert exc.value.error["classification"] == LOGIN_REQUIRED


async def test_not_logged_in(world, paths, store):
    with pytest.raises(AuthError) as exc:
        await provider(world, paths, store).token(HOME)
    assert exc.value.error["command"] == "o365-mcp login"
    assert world.count("silent") == 0


async def test_no_account_in_cache(world, paths, store):
    logged_in_state(store)
    world.logged_in = False
    with pytest.raises(AuthError) as exc:
        await provider(world, paths, store).token(HOME)
    assert exc.value.error["classification"] == LOGIN_REQUIRED
    assert world.count("silent") == 0


async def test_transient_error_is_not_negative_cached(world, paths, store):
    logged_in_state(store)

    def boom(app, scopes):
        raise ConnectionError("network down")

    world.silent[GUEST_TID] = boom
    p = provider(world, paths, store)
    with pytest.raises(AuthError) as exc:
        await p.token(GUEST)
    assert exc.value.error["classification"] == TRANSIENT
    assert store.load()["negative"] == {}


async def test_concurrent_calls_make_one_silent_attempt(world, paths, store):
    logged_in_state(store)
    world.silent[GUEST_TID] = err_result(50020)
    p = provider(world, paths, store)
    results = await asyncio.gather(*(p.token(GUEST) for _ in range(5)), return_exceptions=True)
    assert all(isinstance(r, AuthError) for r in results)
    assert world.count("silent", GUEST_TID) == 1


async def test_client_override_uses_other_client(world, paths, store):
    logged_in_state(store)
    config = make_config(client_override={GUEST_DOMAIN: OVERRIDE_CLIENT})
    p = provider(world, paths, store, config)
    await p.token(GUEST)
    await p.token(HOME)
    clients = {a.tenant: a.client_id for a in world.apps}
    assert clients[GUEST_TID] == OVERRIDE_CLIENT
    assert clients[HOME_TID] == config.client_id


async def test_client_override_by_alias(world, paths, store):
    logged_in_state(store)
    config = make_config(aliases={"fab": GUEST_DOMAIN}, client_override={"fab": OVERRIDE_CLIENT})
    p = provider(world, paths, store, config)
    await p.token(GUEST)
    assert world.apps[0].client_id == OVERRIDE_CLIENT


async def test_probe_ignores_negative_cache_and_success_clears_it(world, paths, store):
    logged_in_state(store)
    world.silent[GUEST_TID] = err_result(50020)
    p = provider(world, paths, store)
    with pytest.raises(AuthError):
        p.silent(GUEST)
    del world.silent[GUEST_TID]
    p.silent(GUEST, ignore_negative_cache=True)
    assert store.load()["negative"] == {}
    assert world.count("silent", GUEST_TID) == 2


@pytest.mark.parametrize(
    ("codes", "error", "is_home", "expected"),
    [
        ([50020], "invalid_grant", False, ADMIN_GUEST),
        ([50020], "invalid_grant", True, ADMIN_HOME),
        ([53003], "access_denied", False, ADMIN_GUEST),
        ([500213], "invalid_grant", False, ADMIN_GUEST),
        ([500212], "invalid_grant", False, ADMIN_HOME),
        ([53011], "invalid_grant", False, ADMIN_HOME),
        ([65001], "invalid_grant", False, CONSENT_REQUIRED),
        ([90094], "invalid_grant", False, CONSENT_REQUIRED),
        ([50076], "interaction_required", False, LOGIN_REQUIRED),
        ([70043], "invalid_grant", True, LOGIN_REQUIRED),
        ([700016], "unauthorized_client", True, CONFIG_ERROR),
        ([700016], "unauthorized_client", False, ADMIN_GUEST),
        ([90002], "invalid_request", True, CONFIG_ERROR),
        ([], "temporarily_unavailable", True, TRANSIENT),
        ([], "interaction_required", False, LOGIN_REQUIRED),
    ],
)
def test_classification(codes, error, is_home, expected):
    assert classify(codes, error, is_home=is_home) == expected


# --- identity check at server start ---------------------------------------------


def test_check_identity_states(paths, store):
    cache = msal.SerializableTokenCache()
    assert check_identity(store, cache) == "no_identity"
    logged_in_state(store)
    assert check_identity(store, cache) == "logged_out"
    seed_cache(cache)
    assert check_identity(store, cache) == "ok"


def test_check_identity_mismatch(paths, store):
    logged_in_state(store)
    cache = msal.SerializableTokenCache()
    seed_cache(cache, oid="bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb")
    with pytest.raises(IdentityMismatchError):
        check_identity(store, cache)


# --- static guarantee ------------------------------------------------------------

SERVER_SIDE = ["auth.py", "server.py", "graph.py", "fanout.py", "discovery.py", "runtime.py"]
FORBIDDEN = {
    "acquire_token_interactive",
    "initiate_device_flow",
    "acquire_token_by_device_flow",
    "acquire_token_by_username_password",
    "remove_account",
    "login",  # the interactive module
}


@pytest.mark.parametrize("module", SERVER_SIDE)
def test_server_side_modules_never_reference_interactive_api(module):
    src = Path(__file__).parents[1] / "src" / "o365_mcp" / module
    tree = ast.parse(src.read_text())
    names: set[str] = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Attribute):
            names.add(node.attr)
        elif isinstance(node, ast.Name):
            names.add(node.id)
        elif isinstance(node, ast.ImportFrom) and node.module:
            names.update(node.module.split("."))
            names.update(a.name for a in node.names)
    assert not FORBIDDEN & names


def test_guest_consent_required_has_no_login_command(paths, store):
    from o365_mcp.errors import structured_error

    guest = structured_error(err_result(65001), tenant_label=GUEST_DOMAIN, is_home=False)
    home = structured_error(err_result(65001), tenant_label="contoso.com", is_home=True)
    assert guest["classification"] == CONSENT_REQUIRED
    assert guest["command"] is None
    assert "admin consent" in guest["hint"]
    assert home["command"] == "o365-mcp login"


def test_silent_consent_errors_keep_their_classification():
    from o365_mcp.errors import structured_error

    # Silent (server) path is unchanged: interactive defaults to False.
    e = structured_error(err_result(65001), tenant_label=GUEST_DOMAIN, is_home=False)
    assert e["classification"] == CONSENT_REQUIRED
    denied = structured_error({"error": "access_denied"}, tenant_label=GUEST_DOMAIN, is_home=False)
    assert denied["classification"] == LOGIN_REQUIRED
