#!/usr/bin/env python3
"""Create or verify the o365-mcp app registration in the home tenant (idempotent).

Uses the Azure CLI (`az`) that is already signed in with an account holding the needed
Entra role (Application Administrator / Cloud Application Administrator, and for the
admin consent of Microsoft Graph permissions Privileged Role Administrator).

Default mode only reads and prints the plan. ``--apply`` makes the changes; running it
again changes nothing and prints the state. Nothing secret is created (public client).

    python3 scripts/setup_app_registration.py --tenant <TID>              # plan
    python3 scripts/setup_app_registration.py --tenant <TID> --apply      # apply
    python3 scripts/setup_app_registration.py --tenant <TID> --apply --grant-admin-consent

Settings (spec §3.3): multitenant public client, redirect http://localhost, public client
flows allowed (device code), user assignment required, static permissions Tier A +
Tier B + Azure Service Management user_impersonation, the signed-in user assigned.
"""

from __future__ import annotations

import argparse
import json
import subprocess
import sys
import tempfile
import time
from collections.abc import Callable
from dataclasses import dataclass, field
from typing import Any

GRAPH_APP_ID = "00000003-0000-0000-c000-000000000000"  # Microsoft Graph (well-known)
ARM_APP_ID = "797f4846-ba00-4fd7-ba43-dac1f8f63013"  # Azure Service Management (well-known)
DEFAULT_ROLE_ID = "00000000-0000-0000-0000-000000000000"  # "Default Access" app role
GRAPH_API = "https://graph.microsoft.com/v1.0"

BASE_SCOPES = ["openid", "profile", "offline_access", "User.Read"]
TIER_A = [
    "Mail.ReadWrite",
    "Mail.Send",
    "Calendars.ReadWrite",
    "Calendars.Read.Shared",
    "People.Read",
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
# ChannelMessage.Read.All reads channel messages; ChannelMessage.ReadWrite alone does not.
TIER_B = ["ChannelMessage.Read.All", "ChannelMessage.ReadWrite", "OnlineMeetingTranscript.Read.All"]
TIER_B_OPTIONAL = ["CallTranscripts.Read.All"]
ARM_SCOPES = ["user_impersonation"]

Runner = Callable[[list[str]], Any]


def az_runner(args: list[str]) -> Any:
    proc = subprocess.run(  # noqa: S603 - fixed argv, no shell
        ["az", *args, "--output", "json"],  # noqa: S607
        capture_output=True,
        text=True,
        check=False,
    )
    if proc.returncode != 0:
        raise RuntimeError(f"az {' '.join(args[:4])} failed: {proc.stderr.strip()[:800]}")
    out = proc.stdout.strip()
    return json.loads(out) if out else None


@dataclass
class Desired:
    name: str
    graph_scopes: list[str]
    arm_scopes: list[str] = field(default_factory=lambda: list(ARM_SCOPES))


@dataclass
class Plan:
    changes: list[str] = field(default_factory=list)
    actions: list[tuple[str, list[str]]] = field(default_factory=list)  # (description, az args)


def scope_ids(runner: Runner, resource_app_id: str, names: list[str]) -> dict[str, str]:
    scopes = runner(
        ["ad", "sp", "show", "--id", resource_app_id, "--query", "oauth2PermissionScopes"]
    )
    by_value = {s["value"]: s["id"] for s in scopes or []}
    missing = [n for n in names if n not in by_value]
    if missing:
        raise RuntimeError(f"unknown delegated permissions on {resource_app_id}: {missing}")
    return {n: by_value[n] for n in names}


def required_resource_access(graph_ids: dict[str, str], arm_ids: dict[str, str]) -> list[dict]:
    def block(app_id: str, ids: dict[str, str]) -> dict:
        return {
            "resourceAppId": app_id,
            "resourceAccess": [{"id": i, "type": "Scope"} for i in sorted(ids.values())],
        }

    return [block(GRAPH_APP_ID, graph_ids), block(ARM_APP_ID, arm_ids)]


def _normalize_rra(rra: list[dict] | None) -> set[tuple[str, str, str]]:
    out: set[tuple[str, str, str]] = set()
    for res in rra or []:
        for acc in res.get("resourceAccess", []):
            out.add((res["resourceAppId"].lower(), acc["id"].lower(), acc["type"]))
    return out


def plan_app(
    app: dict | None, rra: list[dict], names: dict[str, str] | None = None
) -> tuple[list[str], list[str]]:
    """Returns (human readable changes, az arguments) for creating or updating the app.

    ``names``: permission id -> name, to show exactly which permissions are added/removed.
    """
    settings = [
        "--sign-in-audience",
        "AzureADMultipleOrgs",
        "--public-client-redirect-uris",
        "http://localhost",
        "--is-fallback-public-client",
        "true",
    ]
    if app is None:
        return ["create app registration"], settings
    changes: list[str] = []
    args: list[str] = []
    if app.get("signInAudience") != "AzureADMultipleOrgs":
        changes.append(f"signInAudience {app.get('signInAudience')} -> AzureADMultipleOrgs")
        args += ["--sign-in-audience", "AzureADMultipleOrgs"]
    uris = (app.get("publicClient") or {}).get("redirectUris") or []
    if "http://localhost" not in uris:
        changes.append("add public client redirect http://localhost")
        args += ["--public-client-redirect-uris", *sorted({*uris, "http://localhost"})]
    if app.get("isFallbackPublicClient") is not True:
        changes.append("allow public client flows (isFallbackPublicClient)")
        args += ["--is-fallback-public-client", "true"]
    have, want = _normalize_rra(app.get("requiredResourceAccess")), _normalize_rra(rra)
    if have != want:
        label = {k.lower(): v for k, v in (names or {}).items()}
        diff = [f"+{label.get(i, i)}" for _, i, _ in sorted(want - have)]
        diff += [f"-{label.get(i, i)}" for _, i, _ in sorted(have - want)]
        changes.append(f"set required permissions: {' '.join(sorted(diff))}")
        args += ["--required-resource-accesses", "@RRA"]
    return changes, args


def missing_grants(
    grants: list[dict], wanted: dict[str, list[str]]
) -> dict[str, tuple[str | None, list[str]]]:
    """wanted: resource SP id -> scopes. Returns resource SP id -> (grant id, full scope list)
    for every resource whose AllPrincipals grant lacks something."""
    out: dict[str, tuple[str | None, list[str]]] = {}
    for resource, scopes in wanted.items():
        grant = next(
            (
                g
                for g in grants
                if g.get("resourceId") == resource and g.get("consentType") == "AllPrincipals"
            ),
            None,
        )
        have = set((grant or {}).get("scope", "").split())
        if not set(scopes) <= have:
            out[resource] = (grant.get("id") if grant else None, sorted(have | set(scopes)))
    return out


REREAD_ATTEMPTS = 3
REREAD_SECONDS = 5.0


def already_exists(exc: Exception) -> bool:
    """Graph answers a duplicate grant/assignment with 400 "... already exists"."""
    return "already exists" in str(exc).lower()


def rest(runner: Runner, method: str, path: str, body: dict | None = None) -> Any:
    args = ["rest", "--method", method, "--url", f"{GRAPH_API}/{path}"]
    if body is not None:
        args += ["--headers", "Content-Type=application/json", "--body", json.dumps(body)]
    return runner(args)


def read_grants(runner: Runner, sp_id: str) -> list[dict]:
    found = rest(runner, "GET", f"oauth2PermissionGrants?$filter=clientId eq '{sp_id}'")
    return (found or {}).get("value", [])


def run(
    runner: Runner,
    args: argparse.Namespace,
    out=print,
    sleep: Callable[[float], None] = time.sleep,
) -> int:
    account = runner(["account", "show"])
    if account.get("tenantId", "").lower() != args.tenant.lower():
        out(f"az is signed in to tenant {account.get('tenantId')}, not {args.tenant}. Stop.")
        return 2
    out(f"tenant: {account['tenantId']}  user: {account.get('user', {}).get('name')}")

    graph_scopes = (
        BASE_SCOPES + TIER_A + TIER_B + (TIER_B_OPTIONAL if args.call_transcripts else [])
    )
    desired = Desired(args.name, graph_scopes)
    graph_ids = scope_ids(runner, GRAPH_APP_ID, desired.graph_scopes)
    arm_ids = scope_ids(runner, ARM_APP_ID, desired.arm_scopes)
    rra = required_resource_access(graph_ids, arm_ids)

    apps = runner(["ad", "app", "list", "--filter", f"displayName eq '{args.name}'"]) or []
    if len(apps) > 1:
        out(f"{len(apps)} app registrations named '{args.name}'. Resolve manually. Stop.")
        return 2
    app = apps[0] if apps else None
    names = {i: n for n, i in {**graph_ids, **arm_ids}.items()}
    changes, app_args = plan_app(app, rra, names)
    pending: list[str] = list(changes)

    def write_rra() -> str:
        fh = tempfile.NamedTemporaryFile("w", suffix=".json", delete=False)  # noqa: SIM115
        json.dump(rra, fh)
        fh.close()
        return fh.name

    def materialize(a: list[str]) -> list[str]:
        return ["@" + write_rra() if x == "@RRA" else x for x in a]

    if app is None:
        if args.apply:
            app = runner(
                [
                    "ad",
                    "app",
                    "create",
                    "--display-name",
                    args.name,
                    *app_args,
                    "--required-resource-accesses",
                    "@" + write_rra(),
                ]
            )
    elif app_args and args.apply:
        runner(["ad", "app", "update", "--id", app["appId"], *materialize(app_args)])

    app_id = app["appId"] if app else None
    sp = None
    if app_id:
        sps = runner(["ad", "sp", "list", "--filter", f"appId eq '{app_id}'"]) or []
        sp = sps[0] if sps else None
    if sp is None:
        pending.append("create service principal (enterprise app)")
        if args.apply and app_id:
            sp = runner(["ad", "sp", "create", "--id", app_id])
    if sp is not None and sp.get("appRoleAssignmentRequired") is not True:
        pending.append("set user assignment required")
        if args.apply:
            runner(
                ["ad", "sp", "update", "--id", sp["id"], "--set", "appRoleAssignmentRequired=true"]
            )

    if sp is not None:
        me = runner(["ad", "signed-in-user", "show", "--query", "id"])
        assigned = runner(
            [
                "rest",
                "--method",
                "GET",
                "--url",
                f"{GRAPH_API}/servicePrincipals/{sp['id']}/appRoleAssignedTo",
            ]
        )
        if not any(a.get("principalId") == me for a in (assigned or {}).get("value", [])):
            pending.append("assign the signed-in user to the app")
            if args.apply:
                body = {"principalId": me, "resourceId": sp["id"], "appRoleId": DEFAULT_ROLE_ID}
                try:
                    rest(runner, "POST", f"servicePrincipals/{sp['id']}/appRoleAssignedTo", body)
                except RuntimeError as exc:
                    if not already_exists(exc):
                        raise
                    out("  note: user assignment already exists (directory replication delay)")

        graph_sp = runner(["ad", "sp", "show", "--id", GRAPH_APP_ID, "--query", "id"])
        arm_sp = runner(["ad", "sp", "show", "--id", ARM_APP_ID, "--query", "id"])
        wanted = {graph_sp: desired.graph_scopes, arm_sp: desired.arm_scopes}
        grants = read_grants(runner, sp["id"])
        todo = missing_grants(grants, wanted)
        for resource, (grant_id, scopes) in todo.items():
            what = "Microsoft Graph" if resource == graph_sp else "Azure Service Management"
            have = {
                x
                for g in grants
                if g.get("resourceId") == resource and g.get("consentType") == "AllPrincipals"
                for x in str(g.get("scope", "")).split()
            }
            added = " ".join(f"+{x}" for x in sorted(set(scopes) - have))
            pending.append(f"admin consent for {what}: {added}")
            if not (args.apply and args.grant_admin_consent):
                continue
            if grant_id:
                rest(
                    runner,
                    "PATCH",
                    f"oauth2PermissionGrants/{grant_id}",
                    {"scope": " ".join(scopes)},
                )
                continue
            body = {
                "clientId": sp["id"],
                "consentType": "AllPrincipals",
                "resourceId": resource,
                "scope": " ".join(scopes),
            }
            try:
                rest(runner, "POST", "oauth2PermissionGrants", body)
            except RuntimeError as exc:
                if not already_exists(exc):
                    raise
                # The grant exists but the GET above did not see it yet (replication delay):
                # read it again and extend it instead of creating a duplicate.
                existing = None
                for attempt in range(REREAD_ATTEMPTS):
                    again = missing_grants(read_grants(runner, sp["id"]), {resource: scopes})
                    if resource not in again:
                        existing = "complete"
                        break
                    gid, full = again[resource]
                    if gid:
                        rest(
                            runner,
                            "PATCH",
                            f"oauth2PermissionGrants/{gid}",
                            {"scope": " ".join(full)},
                        )
                        existing = "extended"
                        break
                    if attempt + 1 < REREAD_ATTEMPTS:
                        sleep(REREAD_SECONDS)
                if existing is None:
                    out(
                        f"  note: consent for {what} already exists but is not visible yet; "
                        "run the check again in a few minutes"
                    )

    if not pending:
        out("No changes: app registration is complete.")
    else:
        verb = "Applied" if args.apply else "Planned (run with --apply)"
        out(f"{verb}:")
        for item in pending:
            skipped = (
                args.apply and item.startswith("admin consent") and not args.grant_admin_consent
            )
            out(f"  - {item}{'  [not done: add --grant-admin-consent]' if skipped else ''}")
    if app_id:
        out(f"appId: {app_id}")
        out(f'config.toml:  client_id = "{app_id}"')
    return 0


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawTextHelpFormatter)
    p.add_argument("--tenant", required=True, help="home tenant ID az must be signed in to")
    p.add_argument("--name", default="o365-mcp", help="display name (default o365-mcp)")
    p.add_argument("--apply", action="store_true", help="make the changes (default: plan only)")
    p.add_argument(
        "--grant-admin-consent",
        action="store_true",
        help="with --apply: grant tenant-wide consent for the delegated permissions",
    )
    p.add_argument(
        "--call-transcripts", action="store_true", help="also CallTranscripts.Read.All (Tier B)"
    )
    args = p.parse_args(argv)
    try:
        return run(az_runner, args)
    except RuntimeError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
