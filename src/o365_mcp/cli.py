"""Command line: ``o365-mcp {serve,login,logout,tenants,status}`` (spec §4)."""

from __future__ import annotations

import argparse
import asyncio
import contextlib
import json
import sys
import time
from pathlib import Path
from typing import Any, TextIO

import msal

from . import __version__
from .auth import client_for
from .config import Config, ConfigError, Paths, default_config_path, load_config
from .constants import GRAPH_CLI_CLIENT_ID
from .errors import AuthError, TenantError
from .state import StateStore
from .tenants import TenantRegistry
from .tokencache import build_token_cache, is_legacy_cache


def _parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="o365-mcp",
        description="Microsoft 365 MCP server for one identity across its home and guest tenants.",
    )
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    p.add_argument(
        "--config",
        type=Path,
        default=None,
        help="config.toml (default: $O365_MCP_CONFIG or ~/.config/o365-mcp/config.toml)",
    )
    sub = p.add_subparsers(dest="command", required=True, metavar="COMMAND")

    sub.add_parser("serve", help="run the MCP server on stdio (silent auth only)")

    lp = sub.add_parser("login", help="one interactive sign-in attempt (browser by default)")
    lp.add_argument("--tenant", help="guest tenant: primary domain, alias or tenant ID")
    lp.add_argument("--device-code", action="store_true", help="use device code instead")
    lp.add_argument(
        "--tier-b",
        action="store_true",
        help="fallback client only: request the admin-consent scopes (Tier B) separately",
    )

    lo = sub.add_parser("logout", help="delete the token cache (all tenants)")
    lo.add_argument("--yes", action="store_true", help="do not ask for confirmation")

    tp = sub.add_parser("tenants", help="tenant discovery and status")
    tsub = tp.add_subparsers(dest="tenants_command", required=True, metavar="ACTION")
    tsub.add_parser("refresh", help="run ARM discovery again and clear the negative cache")
    tl = tsub.add_parser("list", help="tenants, their state and last error (offline)")
    tl.add_argument("--json", action="store_true")

    sp = sub.add_parser("status", help="identity, client, tenants and tokens (offline)")
    sp.add_argument("--probe", metavar="TENANT", help="exactly one silent token attempt")
    sp.add_argument("--json", action="store_true")
    return p


# --- helpers -----------------------------------------------------------------


def _ts(epoch: Any) -> str:
    try:
        return time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(int(epoch)))
    except (TypeError, ValueError):
        return "?"


def client_label(config: Config, client_id: str | None) -> str:
    if client_id and client_id.lower() == GRAPH_CLI_CLIENT_ID:
        return "Graph CLI"
    if client_id and config.client_id and client_id.lower() == config.client_id.lower():
        return "app"
    return client_id or "?"


def token_overview(
    paths: Paths, identity: dict[str, Any] | None, config: Config | None = None
) -> dict[str, Any]:
    """Offline view of the token cache: refresh tokens and access token expiry per tenant."""
    if not identity or not paths.token_cache.exists() or is_legacy_cache(paths):
        return {"refresh_tokens": 0, "access_tokens": []}
    cache = build_token_cache(paths)
    hid = f"{identity['oid']}.{identity['home_tenant_id']}".lower()
    ct = msal.TokenCache.CredentialType
    rts = [
        r
        for r in cache.search(ct.REFRESH_TOKEN, query={})
        if str(r.get("home_account_id", "")).lower() == hid
    ]
    now = time.time()
    ats = []
    for at in cache.search(ct.ACCESS_TOKEN, query={}):
        if str(at.get("home_account_id", "")).lower() != hid:
            continue
        exp = int(at.get("expires_on", 0) or 0)
        ats.append(
            {
                "realm": at.get("realm"),
                "client_id": at.get("client_id"),
                "client": client_label(config or Config(), at.get("client_id")),
                "resource": "arm" if "management.azure.com" in str(at.get("target")) else "graph",
                "expires": _ts(exp),
                "valid": exp > now,
            }
        )
    return {"refresh_tokens": len(rts), "access_tokens": ats}


def collect_status(config_path: Path) -> dict[str, Any]:
    paths = Paths(config_path)
    config = load_config(config_path)
    store = StateStore(paths)
    data = store.load()
    registry = TenantRegistry(config, store)
    identity = data.get("identity")
    tenants = []
    for t in registry.all(data):
        state, err = registry.status(t, data)
        client_id = client_for(config, t)
        entry = t.describe() | {
            "state": state,
            "client_id": client_id,
            "client": client_label(config, client_id),
            "client_override": client_id != config.effective_client_id,
        }
        if err:
            entry["last_error"] = {
                k: err.get(k)
                for k in ("classification", "error_codes", "correlation_id", "timestamp", "command")
            }
        tenants.append(entry)
    disc = data.get("discovery") or {}
    return {
        "config": str(paths.config),
        "config_exists": paths.config.exists(),
        "client": {
            "client_id": config.effective_client_id,
            "fallback": config.uses_fallback_client,
        },
        "warnings": list(config.warnings),
        "legacy_cache": is_legacy_cache(paths),
        "identity": identity,
        "login_epoch": data.get("login_epoch"),
        "discovery": {k: disc.get(k) for k in ("status", "at", "error", "added", "removed")},
        "tenants": tenants,
        "tokens": token_overview(paths, identity, config),
    }


def print_status(info: dict[str, Any], out: TextIO) -> None:
    ident = info["identity"] or {}
    print(f"config:    {info['config']}{'' if info['config_exists'] else ' (missing)'}", file=out)
    client = info["client"]
    fb = " (fallback: Microsoft Graph Command Line Tools)" if client["fallback"] else ""
    print(f"client:    {client['client_id']}{fb}", file=out)
    for w in info["warnings"]:
        print(f"warning:   {w}", file=out)
    if info["legacy_cache"]:
        print("warning:   token_cache.bin is from an older version; move or delete it", file=out)
    if ident:
        print(
            f"identity:  {ident.get('upn')} oid={ident.get('oid')} "
            f"home={ident.get('home_tenant_id')}",
            file=out,
        )
    else:
        print("identity:  not logged in (o365-mcp login)", file=out)
    disc = info["discovery"]
    print(f"discovery: {disc.get('status')} {disc.get('at') or ''}".rstrip(), file=out)
    if disc.get("error"):
        e = disc["error"]
        print(f"           {e.get('classification')} {e.get('error_codes')}", file=out)
    print("tenants:", file=out)
    for t in info["tenants"]:
        flag = "home " if t["home"] else "guest"
        line = f"  {t['tenant']:<32} {flag} {t['state']:<10} {t.get('name') or ''}"
        print(line.rstrip(), file=out)
        if t.get("client_override"):
            print(f"    client override: {t['client']} ({t['client_id']})", file=out)
        if t.get("last_error"):
            e = t["last_error"]
            print(
                f"    {e['classification']} {e.get('error_codes')} "
                f"corr={e.get('correlation_id')} -> {e.get('command')}",
                file=out,
            )
    tok = info["tokens"]
    print(f"tokens:    refresh tokens: {tok['refresh_tokens']}", file=out)
    for at in tok["access_tokens"]:
        state = "valid" if at["valid"] else "expired"
        print(
            f"  {at['resource']:<5} realm={at['realm']} client={at['client']} "
            f"{state} until {at['expires']}",
            file=out,
        )


# --- commands ------------------------------------------------------------------


def cmd_status(args: argparse.Namespace, config_path: Path, out: TextIO, err: TextIO) -> int:
    if args.probe:
        return cmd_probe(args.probe, config_path, out, err, as_json=args.json)
    info = collect_status(config_path)
    if args.json:
        print(json.dumps(info, ensure_ascii=False, indent=2), file=out)
    else:
        print_status(info, out)
    return 0


def cmd_probe(tenant: str, config_path: Path, out: TextIO, err: TextIO, *, as_json: bool) -> int:
    from .runtime import build_runtime

    rt = build_runtime(config_path)
    if is_legacy_cache(rt.paths):
        print("token_cache.bin is from an older version; nothing probed.", file=err)
        return 2
    try:
        target = rt.registry.resolve(tenant)
    except TenantError as exc:
        print(json.dumps(exc.error, ensure_ascii=False), file=err)
        return 2
    try:
        result = rt.provider.silent(target, ignore_negative_cache=True)
    except AuthError as exc:
        payload = {"tenant": target.label, "ok": False, "error": exc.error}
        print(json.dumps(payload, ensure_ascii=False, indent=None if as_json else 2), file=out)
        return 1
    payload = {
        "tenant": target.label,
        "ok": True,
        "token_source": result.get("token_source"),
        "expires_in": result.get("expires_in"),
        "scope": result.get("scope"),
    }
    print(json.dumps(payload, ensure_ascii=False, indent=None if as_json else 2), file=out)
    return 0


def cmd_login(args: argparse.Namespace, config_path: Path, out: TextIO, err: TextIO) -> int:
    from .login import EXIT_OK, run_login

    paths = Paths(config_path)
    config = load_config(config_path)
    code, _identity = run_login(
        config,
        paths,
        tenant=args.tenant,
        device_code=args.device_code,
        tier_b=args.tier_b,
        out=out,
        err=err,
    )
    if code != EXIT_OK or args.tenant:
        return code
    return _refresh(config_path, out, err, clear_negative=False)


def _refresh(config_path: Path, out: TextIO, err: TextIO, *, clear_negative: bool) -> int:
    from .runtime import build_runtime

    rt = build_runtime(config_path)
    if not rt.store.load().get("identity"):
        print("Not logged in: o365-mcp login", file=err)
        return 2
    if clear_negative:
        rt.store.clear_negative()

    async def run() -> Any:
        try:
            return await rt.discover()
        finally:
            await rt.aclose()

    result = asyncio.run(run())
    if result is None:
        print("No home tenant known.", file=err)
        return 2
    if result.status == "ok":
        print(f"Discovery: {len(result.tenants)} tenant(s).", file=out)
        for t in result.tenants:
            print(
                f"  {t.get('defaultDomain') or t.get('tenantId'):<32} "
                f"{t.get('tenantCategory') or '':<12} {t.get('displayName') or ''}".rstrip(),
                file=out,
            )
        if result.added:
            print(f"New: {', '.join(result.added)}", file=out)
        if result.removed:
            print(f"Gone: {', '.join(result.removed)}", file=out)
        return 0
    e = result.error or {}
    print(
        f"Discovery failed: {e.get('classification')} {e.get('error_codes')} "
        f"corr={e.get('correlation_id')} ({e.get('message')})",
        file=err,
    )
    for w in result.warnings:
        print(f"warning: {w}", file=err)
    return 1


def cmd_tenants(args: argparse.Namespace, config_path: Path, out: TextIO, err: TextIO) -> int:
    if args.tenants_command == "refresh":
        return _refresh(config_path, out, err, clear_negative=True)
    info = collect_status(config_path)
    if args.json:
        print(json.dumps(info["tenants"], ensure_ascii=False, indent=2), file=out)
        return 0
    for t in info["tenants"]:
        flag = "home " if t["home"] else "guest"
        print(f"{t['tenant']:<32} {flag} {t['state']:<10} {t.get('name') or ''}".rstrip(), file=out)
        if t.get("last_error"):
            e = t["last_error"]
            print(f"  {e['classification']} {e.get('error_codes')} -> {e.get('command')}", file=out)
    return 0


def cmd_logout(args: argparse.Namespace, config_path: Path, out: TextIO, err: TextIO) -> int:
    paths = Paths(config_path)
    if not paths.token_cache.exists():
        print("No token cache.", file=out)
        return 0
    if not args.yes:
        answer = input(f"Delete {paths.token_cache} (all tenants)? [y/N] ").strip().lower()
        if answer != "y":
            print("Cancelled.", file=out)
            return 1
    paths.token_cache.unlink()
    with contextlib.suppress(FileNotFoundError):
        Path(str(paths.token_cache) + ".lockfile").unlink()
    StateStore(paths).record_logout()
    print("Token cache deleted.", file=out)
    return 0


def cmd_serve(config_path: Path, err: TextIO) -> int:
    from .auth import IdentityMismatchError, check_identity
    from .runtime import build_runtime
    from .server import create_server

    rt = build_runtime(config_path)
    if is_legacy_cache(rt.paths):
        rt.notices.append(
            "token_cache.bin is from an older version and is ignored; run `o365-mcp login` "
            "after moving it away."
        )
    elif rt.store.exists():
        try:
            state = check_identity(rt.store, rt.provider.cache)
        except IdentityMismatchError as exc:
            print(f"o365-mcp: {exc}", file=err)
            return 1
        if state == "logged_out":
            rt.notices.append("Token cache is empty: run `o365-mcp login`.")
    create_server(rt).run()
    return 0


def main(argv: list[str] | None = None) -> int:
    args = _parser().parse_args(argv)
    config_path = (args.config or default_config_path()).expanduser()
    out, err = sys.stdout, sys.stderr
    try:
        if args.command == "serve":
            return cmd_serve(config_path, err)
        if args.command == "login":
            return cmd_login(args, config_path, out, err)
        if args.command == "logout":
            return cmd_logout(args, config_path, out, err)
        if args.command == "tenants":
            return cmd_tenants(args, config_path, out, err)
        if args.command == "status":
            return cmd_status(args, config_path, out, err)
    except ConfigError as exc:
        print(f"o365-mcp: config error: {exc}", file=err)
        return 2
    return 2


def entrypoint() -> None:
    sys.exit(main())
