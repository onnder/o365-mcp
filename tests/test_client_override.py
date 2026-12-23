"""client_override to the Graph CLI client for a guest tenant (spec §3.3).

The guest tenant then gets its own refresh token (Graph CLI client) through one guest
login with dynamic Tier A scopes for a guest; the home tenant stays on our app.
"""

from __future__ import annotations

import io
import json
import urllib.parse
from typing import Any

import msal
import pytest
from conftest import (
    CLIENT,
    GUEST,
    GUEST_DOMAIN,
    GUEST_TID,
    HOME,
    HOME_TID,
    OTHER_TID,
    err_result,
    logged_in_state,
    make_config,
    seed_cache,
)

from o365_mcp import cli
from o365_mcp import login as login_mod
from o365_mcp.auth import TokenProvider, graph_scopes
from o365_mcp.config import Config
from o365_mcp.constants import (
    ARM_DEFAULT_SCOPE,
    GRAPH_CLI_CLIENT_ID,
    GRAPH_DEFAULT_SCOPE,
    GUEST_TIER_A_SCOPES,
    TIER_B_SCOPES,
)
from o365_mcp.errors import CONSENT_REQUIRED, LOGIN_REQUIRED, AuthError
from o365_mcp.login import run_login
from o365_mcp.tenants import TenantRegistry

# Exactly what a guest login with Graph CLI may ask (MSAL adds openid/profile/offline_access).
EXPECTED_GUEST_SCOPES = [
    "User.Read",
    "Files.ReadWrite.All",
    "Sites.ReadWrite.All",
    "Team.ReadBasic.All",
    "Channel.ReadBasic.All",
    "Chat.ReadWrite",
    "Chat.Create",
    "ChatMessage.Send",
    "ChannelMessage.Send",
    "OnlineMeetings.Read",
]
FORBIDDEN_FOR_GUEST = (
    "Mail.",
    "Calendars.",
    "People.",
    "ChannelMessage.Read.All",
    "ChannelMessage.ReadWrite",
    "Transcript",
)


def override_config(**extra: Any) -> Config:
    return make_config(
        aliases={"fab": GUEST_DOMAIN},
        client_override={"fab": GRAPH_CLI_CLIENT_ID},
        **extra,
    )


def guest_login(world, paths, monkeypatch, config: Config | None = None):
    def cache_with_identity(_p):
        cache = msal.SerializableTokenCache()
        seed_cache(cache)
        return cache

    monkeypatch.setattr(login_mod, "build_token_cache", cache_with_identity)
    world.strict = False
    out, err = io.StringIO(), io.StringIO()
    code, identity = run_login(
        config or override_config(),
        paths,
        tenant="fab",
        app_factory=world.factory,
        out=out,
        err=err,
    )
    return code, identity, out.getvalue(), err.getvalue()


def guest_success() -> dict[str, Any]:
    return {
        "access_token": "at",
        "id_token_claims": {
            "oid": "99999999-9999-9999-9999-999999999999",
            "tid": GUEST_TID,
            "preferred_username": "adele@contoso.com",
        },
    }


# --- scopes ---------------------------------------------------------------------


def test_guest_tier_a_is_exactly_the_guest_list():
    assert list(GUEST_TIER_A_SCOPES) == EXPECTED_GUEST_SCOPES
    assert graph_scopes(GRAPH_CLI_CLIENT_ID, is_home=False) == EXPECTED_GUEST_SCOPES
    assert graph_scopes(CLIENT, is_home=False) == [GRAPH_DEFAULT_SCOPE]
    assert graph_scopes(GRAPH_CLI_CLIENT_ID, is_home=False, tier_b=True) == list(TIER_B_SCOPES)


# --- login --tenant -------------------------------------------------------------


def test_guest_login_one_browser_attempt_with_graph_cli_and_guest_scopes(
    world, paths, store, monkeypatch
):
    logged_in_state(store)
    world.interactive = guest_success()
    code, _, out, _ = guest_login(world, paths, monkeypatch)
    assert code == 0
    assert [c[0] for c in world.calls] == ["interactive"]  # one attempt, browser, no silent
    _, tenant, client_id, kw = world.calls[0]
    assert (tenant, client_id) == (GUEST_TID, GRAPH_CLI_CLIENT_ID)
    assert kw["scopes"] == EXPECTED_GUEST_SCOPES
    assert not any(s.startswith(FORBIDDEN_FOR_GUEST) for s in kw["scopes"])
    assert not any("management.azure.com" in s or ".default" in s for s in kw["scopes"])
    assert kw["login_hint"] == "adele@contoso.com"
    assert GRAPH_CLI_CLIENT_ID in out


def test_guest_login_clears_only_that_tenants_negative_cache(world, paths, store, monkeypatch):
    logged_in_state(store)
    store.record_failure(GUEST_TID, {"classification": CONSENT_REQUIRED})
    store.record_failure(OTHER_TID, {"classification": "admin_guest_tenant"})
    before = store.load()
    world.interactive = guest_success()
    code, *_ = guest_login(world, paths, monkeypatch)
    assert code == 0
    after = store.load()
    assert store.negative_entry(GUEST_TID) is None
    assert store.negative_entry(OTHER_TID) == {"classification": "admin_guest_tenant"}
    assert after["login_epoch"] == before["login_epoch"]
    assert after["discovery"] == before["discovery"]
    assert after["identity"] == before["identity"]


def test_failed_guest_login_keeps_negative_cache_and_reports(world, paths, store, monkeypatch):
    logged_in_state(store)
    store.record_failure(GUEST_TID, {"classification": CONSENT_REQUIRED})
    world.interactive = err_result(65001, "invalid_grant")
    code, _, _, err = guest_login(world, paths, monkeypatch)
    assert code == 1
    assert [c[0] for c in world.calls] == ["interactive"]
    assert store.negative_entry(GUEST_TID) == {"classification": CONSENT_REQUIRED}
    assert "65001" in err and "no retry" in err


# --- silent (server) ------------------------------------------------------------


def provider(world, paths, store, config: Config) -> TokenProvider:
    return TokenProvider(
        config,
        paths,
        store,
        TenantRegistry(config, store),
        app_factory=world.factory,
        cache=object(),
    )


async def test_server_uses_graph_cli_with_guest_scopes_home_stays_on_app(world, paths, store):
    logged_in_state(store)
    p = provider(world, paths, store, override_config())
    await p.token(GUEST)
    await p.token(HOME)
    silent = {(c[1], c[2]): c[3]["scopes"] for c in world.calls if c[0] == "silent"}
    assert silent == {
        (GUEST_TID, GRAPH_CLI_CLIENT_ID): EXPECTED_GUEST_SCOPES,
        (HOME_TID, CLIENT): [GRAPH_DEFAULT_SCOPE],
    }


async def test_override_without_guest_login_asks_for_guest_login(world, paths, store):
    logged_in_state(store)
    world.silent[GUEST_TID] = None  # no refresh token for the Graph CLI client yet
    p = provider(world, paths, store, override_config())
    with pytest.raises(AuthError) as exc:
        await p.token(GUEST)
    assert exc.value.error["classification"] == LOGIN_REQUIRED
    assert exc.value.error["command"] == f"o365-mcp login --tenant {GUEST_DOMAIN}"


async def test_consent_required_with_graph_cli_offers_guest_login(world, paths, store):
    logged_in_state(store)
    world.silent[GUEST_TID] = err_result(65001)
    p = provider(world, paths, store, override_config())
    with pytest.raises(AuthError) as exc:
        await p.token(GUEST)
    assert exc.value.error["command"] == f"o365-mcp login --tenant {GUEST_DOMAIN}"
    # without the override (own app, .default) the admin decides first
    world.silent[GUEST_TID] = err_result(65001)
    p2 = provider(world, paths, store, make_config())
    with pytest.raises(AuthError) as exc2:
        p2.silent(GUEST, ignore_negative_cache=True)
    assert exc2.value.error["command"] is None


# --- real MSAL: what goes over the wire -------------------------------------------


class FakeHttp:
    """msal http_client: OIDC metadata for any tenant, records token requests."""

    def __init__(self) -> None:
        self.posts: list[tuple[str, dict[str, Any]]] = []

    class Resp:
        def __init__(self, body: dict[str, Any]) -> None:
            self.status_code = 200
            self.text = json.dumps(body)
            self.headers: dict[str, str] = {}

        def raise_for_status(self) -> None:
            return None

    def get(self, url: str, **_kw: Any) -> Resp:
        tenant = urllib.parse.urlparse(url).path.split("/")[1]
        base = f"https://login.microsoftonline.com/{tenant}"
        return self.Resp(
            {
                "authorization_endpoint": f"{base}/oauth2/v2.0/authorize",
                "token_endpoint": f"{base}/oauth2/v2.0/token",
                "issuer": f"{base}/v2.0",
                "device_authorization_endpoint": f"{base}/oauth2/v2.0/devicecode",
            }
        )

    def post(self, url: str, data: dict[str, Any] | None = None, **_kw: Any) -> Resp:
        self.posts.append((url, dict(data or {})))
        return self.Resp({"access_token": "new-at", "expires_in": 3600, "token_type": "Bearer"})

    def close(self) -> None:
        return None


def real_pca(
    client_id: str, tenant: str, cache: Any, http: FakeHttp
) -> msal.PublicClientApplication:
    return msal.PublicClientApplication(
        client_id,
        authority=f"https://login.microsoftonline.com/{tenant}",
        token_cache=cache,
        http_client=http,
        instance_discovery=False,
    )


@pytest.mark.filterwarnings("ignore:response_mode:UserWarning")
def test_msal_adds_only_reserved_scopes_to_the_guest_login(no_network):
    http = FakeHttp()
    app = real_pca(GRAPH_CLI_CLIENT_ID, GUEST_TID, msal.SerializableTokenCache(), http)
    flow = app.initiate_auth_code_flow(EXPECTED_GUEST_SCOPES, redirect_uri="http://localhost")
    query = urllib.parse.parse_qs(urllib.parse.urlparse(flow["auth_uri"]).query)
    assert sorted(query["scope"][0].split()) == sorted(
        ["openid", "profile", "offline_access", *EXPECTED_GUEST_SCOPES]
    )
    assert query["client_id"] == [GRAPH_CLI_CLIENT_ID]
    with pytest.raises(ValueError):  # why the code never lists them itself
        app.initiate_auth_code_flow(["openid", *EXPECTED_GUEST_SCOPES])


def test_silent_refresh_uses_graph_cli_refresh_token_and_guest_scopes(paths, store, no_network):
    """Real MSAL over a cache with our app's RT (home) and Graph CLI's RT (guest login)."""
    logged_in_state(store)
    cache = msal.SerializableTokenCache()
    seed_cache(cache)  # home: our app, .default
    seed_cache(cache, client_id=GRAPH_CLI_CLIENT_ID, realm=GUEST_TID, scope="User.Read")
    http = FakeHttp()
    config = override_config()
    p = TokenProvider(
        config,
        paths,
        store,
        TenantRegistry(config, store),
        app_factory=lambda cid, auth, c: real_pca(cid, auth.rsplit("/", 1)[-1], c, http),
        cache=cache,
    )

    home = p.silent(HOME)
    assert home["access_token"] == "at" and http.posts == []  # cached, our app

    guest = p.silent(GUEST)  # AT scope does not cover the guest list: refresh with Graph CLI RT
    assert guest["access_token"] == "new-at"
    [(url, body)] = http.posts
    assert url == f"https://login.microsoftonline.com/{GUEST_TID}/oauth2/v2.0/token"
    assert body["grant_type"] == "refresh_token"
    assert body["client_id"] == GRAPH_CLI_CLIENT_ID
    requested = set(body["scope"].split())
    assert requested - {"openid", "profile", "offline_access"} == set(EXPECTED_GUEST_SCOPES)
    assert ARM_DEFAULT_SCOPE not in requested


# --- status (offline) -------------------------------------------------------------


def test_status_shows_client_override(paths, store, no_network, capsys):
    paths.ensure_dir()
    paths.config.write_text(
        f'client_id = "{CLIENT}"\n\n[tenants.aliases]\nfab = "{GUEST_DOMAIN}"\n\n'
        f'[tenants.client_override]\nfab = "{GRAPH_CLI_CLIENT_ID}"\n'
    )
    logged_in_state(store)
    assert cli.main(["--config", str(paths.config), "status"]) == 0
    text = capsys.readouterr().out
    assert f"client override: Graph CLI ({GRAPH_CLI_CLIENT_ID})" in text
    assert text.count("client override") == 1  # home stays on the app
    info = cli.collect_status(paths.config)
    by = {t["tenant"]: t for t in info["tenants"]}
    assert by[GUEST_DOMAIN]["client_override"] is True
    assert by["contoso.com"]["client_id"] == CLIENT
