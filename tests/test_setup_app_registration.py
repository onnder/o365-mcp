"""The app registration script against a fake `az` (no tenant is touched)."""

from __future__ import annotations

import argparse
import importlib.util
import json
import sys
from pathlib import Path
from typing import Any

import pytest

SCRIPT = Path(__file__).parents[1] / "scripts" / "setup_app_registration.py"
spec = importlib.util.spec_from_file_location("setup_app_registration", SCRIPT)
assert spec and spec.loader
sar = importlib.util.module_from_spec(spec)
sys.modules[spec.name] = sar
spec.loader.exec_module(sar)

TENANT = "11111111-1111-1111-1111-111111111111"
WRITES = {"create", "update", "POST", "PATCH"}


def scope_list(names: list[str]) -> list[dict[str, str]]:
    return [{"value": n, "id": f"id-{n}"} for n in names]


class FakeAz:
    def __init__(self) -> None:
        self.app: dict[str, Any] | None = None
        self.sp: dict[str, Any] | None = None
        self.assigned: list[dict] = []
        self.grants: list[dict] = []
        self.calls: list[list[str]] = []
        # Directory replication delay: the next N reads do not see existing objects yet.
        self.stale_grant_reads = 0
        self.stale_assignment_reads = 0
        graph = sar.BASE_SCOPES + sar.TIER_A + sar.TIER_B + sar.TIER_B_OPTIONAL
        self.scopes = {
            sar.GRAPH_APP_ID: scope_list(graph),
            sar.ARM_APP_ID: scope_list(["user_impersonation"]),
        }

    def writes(self) -> list[list[str]]:
        return [c for c in self.calls if WRITES & set(c)]

    def __call__(self, args: list[str]) -> Any:
        self.calls.append(args)
        a = args
        if a[:2] == ["account", "show"]:
            return {"tenantId": TENANT, "user": {"name": "admin@contoso.com"}}
        if a[:3] == ["ad", "sp", "show"]:
            if a[-1] == "oauth2PermissionScopes":
                return self.scopes[a[4]]
            return f"sp-{a[4]}"
        if a[:3] == ["ad", "app", "list"]:
            return [self.app] if self.app else []
        if a[:3] == ["ad", "app", "create"]:
            rra = json.loads(Path(a[a.index("--required-resource-accesses") + 1][1:]).read_text())
            self.app = {
                "appId": "app-1",
                "signInAudience": "AzureADMultipleOrgs",
                "publicClient": {"redirectUris": ["http://localhost"]},
                "isFallbackPublicClient": True,
                "requiredResourceAccess": rra,
            }
            return self.app
        if a[:3] == ["ad", "app", "update"]:
            assert self.app is not None
            if "--required-resource-accesses" in a:
                path = a[a.index("--required-resource-accesses") + 1][1:]
                self.app["requiredResourceAccess"] = json.loads(Path(path).read_text())
            if "--is-fallback-public-client" in a:
                self.app["isFallbackPublicClient"] = True
            return None
        if a[:3] == ["ad", "sp", "list"]:
            return [self.sp] if self.sp else []
        if a[:3] == ["ad", "sp", "create"]:
            self.sp = {"id": "sp-app", "appRoleAssignmentRequired": False}
            return self.sp
        if a[:3] == ["ad", "sp", "update"]:
            assert self.sp is not None
            self.sp["appRoleAssignmentRequired"] = True
            return None
        if a[:3] == ["ad", "signed-in-user", "show"]:
            return "user-1"
        if a[0] == "rest":
            method = a[a.index("--method") + 1]
            url = a[a.index("--url") + 1]
            body = json.loads(a[a.index("--body") + 1]) if "--body" in a else None
            if url.endswith("/appRoleAssignedTo"):
                if method == "GET":
                    if self.stale_assignment_reads:
                        self.stale_assignment_reads -= 1
                        return {"value": []}
                    return {"value": self.assigned}
                if any(x["principalId"] == (body or {}).get("principalId") for x in self.assigned):
                    raise RuntimeError(
                        "az rest --method POST failed: Bad Request("
                        "Permission being assigned already exists on the object)"
                    )
                self.assigned.append(body or {})
                return body
            if "oauth2PermissionGrants" in url:
                if method == "GET":
                    if self.stale_grant_reads:
                        self.stale_grant_reads -= 1
                        return {"value": []}
                    return {"value": self.grants}
                if method == "POST":
                    assert body is not None
                    if any(
                        g["clientId"] == body["clientId"]
                        and g["resourceId"] == body["resourceId"]
                        and g["consentType"] == body["consentType"]
                        for g in self.grants
                    ):
                        raise RuntimeError(
                            "az rest --method POST failed: Bad Request("
                            '{"error":{"code":"Request_BadRequest",'
                            '"message":"Permission entry already exists."}})'
                        )
                    self.grants.append({**(body or {}), "id": f"g{len(self.grants)}"})
                    return body
                if method == "PATCH":
                    gid = url.rsplit("/", 1)[-1]
                    next(g for g in self.grants if g["id"] == gid).update(body or {})
                    return None
        raise AssertionError(f"unexpected az call: {a}")


def ns(**kw) -> argparse.Namespace:
    base = {
        "tenant": TENANT,
        "name": "o365-mcp",
        "apply": False,
        "grant_admin_consent": False,
        "call_transcripts": False,
    }
    return argparse.Namespace(**(base | kw))


def run(az: FakeAz, **kw) -> list[str]:
    lines: list[str] = []
    assert sar.run(az, ns(**kw), out=lines.append, sleep=lambda _s: None) == 0
    return lines


def test_plan_mode_never_writes():
    az = FakeAz()
    lines = run(az)
    assert az.writes() == []
    assert any("create app registration" in line for line in lines)


def test_apply_is_idempotent():
    az = FakeAz()
    run(az, apply=True, grant_admin_consent=True)
    assert az.app and az.sp and az.sp["appRoleAssignmentRequired"] is True
    assert az.assigned[0]["principalId"] == "user-1"
    scopes = {g["resourceId"]: set(g["scope"].split()) for g in az.grants}
    assert {
        "Mail.ReadWrite",
        "ChannelMessage.Read.All",
        "ChannelMessage.ReadWrite",
        "offline_access",
    } <= scopes[f"sp-{sar.GRAPH_APP_ID}"]
    assert scopes[f"sp-{sar.ARM_APP_ID}"] == {"user_impersonation"}
    first_writes = len(az.writes())

    lines = run(az, apply=True, grant_admin_consent=True)
    assert len(az.writes()) == first_writes, "second run must not change anything"
    assert "No changes: app registration is complete." in lines
    assert 'config.toml:  client_id = "app-1"' in lines


def test_drift_is_repaired_and_consent_extended():
    az = FakeAz()
    run(az, apply=True, grant_admin_consent=True)
    assert az.app is not None
    az.app["isFallbackPublicClient"] = False
    az.grants[0]["scope"] = "openid"
    lines = run(az, apply=True, grant_admin_consent=True)
    assert any("public client flows" in line for line in lines)
    assert any("admin consent for Microsoft Graph" in line for line in lines)
    assert az.app["isFallbackPublicClient"] is True
    assert "Mail.Send" in az.grants[0]["scope"]


def test_admin_consent_needs_explicit_flag():
    az = FakeAz()
    lines = run(az, apply=True)
    assert az.grants == []
    assert any("add --grant-admin-consent" in line for line in lines)


def test_wrong_tenant_stops_before_anything():
    az = FakeAz()
    lines: list[str] = []
    assert sar.run(az, ns(tenant="99999999-9999-9999-9999-999999999999"), out=lines.append) == 2
    assert az.calls == [["account", "show"]]


def test_missing_scope_name_is_an_error():
    az = FakeAz()
    az.scopes[sar.GRAPH_APP_ID] = scope_list(["openid"])
    with pytest.raises(RuntimeError):
        sar.run(az, ns(), out=lambda _: None)


# --- replication delay: reproduces "Permission entry already exists." on a second --apply ---


def test_second_apply_with_stale_grant_read_does_not_fail():
    az = FakeAz()
    run(az, apply=True, grant_admin_consent=True)
    az.stale_grant_reads = 1  # the GET right after does not see the grants yet
    run(az, apply=True, grant_admin_consent=True)  # used to raise RuntimeError
    assert len(az.grants) == 2, "no duplicate grant"


def test_stale_read_with_incomplete_grant_extends_it():
    az = FakeAz()
    run(az, apply=True, grant_admin_consent=True)
    az.grants[0]["scope"] = "openid"
    az.stale_grant_reads = 1
    run(az, apply=True, grant_admin_consent=True)
    assert "Mail.Send" in az.grants[0]["scope"]
    assert len(az.grants) == 2


def test_existing_assignment_is_tolerated():
    az = FakeAz()
    run(az, apply=True, grant_admin_consent=True)
    az.stale_assignment_reads = 1
    lines = run(az, apply=True, grant_admin_consent=True)
    assert len(az.assigned) == 1
    assert any("already exists" in line for line in lines)


def test_grant_never_visible_reports_note_and_succeeds():
    az = FakeAz()
    run(az, apply=True, grant_admin_consent=True)
    az.stale_grant_reads = 10
    lines = run(az, apply=True, grant_admin_consent=True)
    assert any("not visible yet" in line for line in lines)
    assert len(az.grants) == 2


def test_other_errors_still_fail():
    az = FakeAz()
    run(az, apply=True)

    def boom(args):
        if "POST" in args and any("oauth2PermissionGrants" in a for a in args):
            raise RuntimeError("az rest failed: Forbidden(Insufficient privileges)")
        return FakeAz.__call__(az, args)

    with pytest.raises(RuntimeError, match="Insufficient"):
        sar.run(boom, ns(apply=True, grant_admin_consent=True), out=lambda _: None)


def test_plan_names_exactly_the_added_permission_and_consent(monkeypatch):
    """An app created with the old Tier B: the dry-run lists +ChannelMessage.Read.All only."""
    az = FakeAz()
    monkeypatch.setattr(sar, "TIER_B", [s for s in sar.TIER_B if s != "ChannelMessage.Read.All"])
    run(az, apply=True, grant_admin_consent=True)
    monkeypatch.undo()
    before = len(az.writes())
    lines = run(az)  # plan only
    assert len(az.writes()) == before
    planned = [line.strip() for line in lines if line.startswith("  - ")]
    assert planned == [
        "- set required permissions: +ChannelMessage.Read.All",
        "- admin consent for Microsoft Graph: +ChannelMessage.Read.All",
    ]
