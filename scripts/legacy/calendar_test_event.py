#!/usr/bin/env python3
"""Login (if needed) + create a 15min test event today. Run from repo root:
  PYTHONPATH=src O365_SCOPES=default O365_USER_UPN=user@contoso.com python3.13 scripts/calendar_test_event.py
"""
from __future__ import annotations

import sys
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo

import httpx

from o365_mcp.auth import _cache_path, _get_scopes, _public_app, run_device_code_login
import msal

TZ = ZoneInfo("Europe/Bratislava")
GRAPH = "https://graph.microsoft.com/v1.0"


def token() -> str:
    scopes = _get_scopes()
    cache = msal.SerializableTokenCache()
    path = _cache_path()
    if path.exists():
        cache.deserialize(path.read_text())
    app = _public_app(cache)
    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(scopes, account=accounts[0])
        if result and result.get("access_token"):
            return result["access_token"]
    print("Potrebné nové prihlásenie (Calendars.ReadWrite)…\n")
    run_device_code_login()
    cache.deserialize(_cache_path().read_text())
    app = _public_app(cache)
    result = app.acquire_token_silent(scopes, account=app.get_accounts()[0])
    if not result or not result.get("access_token"):
        print("Login zlyhal.", file=sys.stderr)
        sys.exit(1)
    return result["access_token"]


def main() -> None:
    now = datetime.now(TZ)
    start = (now + timedelta(minutes=30)).replace(second=0, microsecond=0)
    end = start + timedelta(minutes=15)
    payload = {
        "subject": "MCP kalendár test (Cursor)",
        "start": {"dateTime": start.strftime("%Y-%m-%dT%H:%M:%S"), "timeZone": "Europe/Bratislava"},
        "end": {"dateTime": end.strftime("%Y-%m-%dT%H:%M:%S"), "timeZone": "Europe/Bratislava"},
        "body": {"contentType": "Text", "content": "Test z o365-mcp. Môžeš zmazať."},
        "isOnlineMeeting": True,
        "onlineMeetingProvider": "teamsForBusiness",
    }
    headers = {"Authorization": f"Bearer {token()}", "Content-Type": "application/json"}
    resp = httpx.post(f"{GRAPH}/me/calendar/events", json=payload, headers=headers, timeout=30)
    if resp.status_code not in (200, 201):
        print(f"CREATE failed {resp.status_code}:\n{resp.text}", file=sys.stderr)
        sys.exit(1)
    d = resp.json()
    print("OK — event vytvorený:")
    print(f"  {d.get('subject')}")
    print(f"  {d.get('start')} → {d.get('end')}")
    print(f"  {d.get('webLink')}")
    teams = (d.get("onlineMeeting") or {}).get("joinUrl")
    if teams:
        print(f"  Teams: {teams}")
    print(f"  id: {d.get('id')}")


if __name__ == "__main__":
    main()
