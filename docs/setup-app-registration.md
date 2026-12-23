# Založenie app registration o365-mcp (checklist)

Pre administrátora home tenantu. Všetko okrem skriptu je ručná kontrola v portáli.
Skript je idempotentný: bez `--apply` len vypíše stav a plán, druhý beh s `--apply` nič
nemení.

## Predpoklady

- [ ] Aktivovaná Entra rola (napr. cez PIM): Application Administrator alebo Cloud
      Application Administrator; na admin consent pre Microsoft Graph Privileged Role
      Administrator (alebo Global Administrator).
- [ ] `az` je prihlásené do home tenantu: `az login --tenant <home tenant ID> --allow-no-subscriptions`
      (jeden pokus).

## Skript

```bash
# 1. plán (nič nemení)
python3 scripts/setup_app_registration.py --tenant <home tenant ID>
# 2. založenie / oprava
python3 scripts/setup_app_registration.py --tenant <home tenant ID> --apply
# 3. admin consent (tenant-wide, delegated permissions)
python3 scripts/setup_app_registration.py --tenant <home tenant ID> --apply --grant-admin-consent
# 4. kontrola: musí vypísať "No changes"
python3 scripts/setup_app_registration.py --tenant <home tenant ID>
```

Skript nastaví:

- multitenant (`AzureADMultipleOrgs`), public client, redirect `http://localhost`,
- povolené public client flows (pre `login --device-code`),
- static permissions: Graph `openid profile offline_access User.Read` + Tier A + Tier B
  (`ChannelMessage.Read.All` na čítanie správ kanála, `ChannelMessage.ReadWrite` na ich úpravu,
  `OnlineMeetingTranscript.Read.All`, voliteľne
  `CallTranscripts.Read.All` cez `--call-transcripts`) + Azure Service Management
  `user_impersonation`,
- enterprise app s **user assignment required** a priradením prihláseného používateľa,
- s `--grant-admin-consent` tenant-wide consent (`oauth2PermissionGrants`, `AllPrincipals`).

Na konci vypíše `appId` a riadok do `~/.config/o365-mcp/config.toml`:

```toml
client_id = "<appId>"
```

## Kontrola v portáli

- [ ] Entra → App registrations → o365-mcp: Supported account types = multitenant,
      Authentication → Mobile and desktop → `http://localhost`, Allow public client flows = Yes.
- [ ] Entra → Enterprise apps → o365-mcp → Permissions: všetky permissions „Granted for …“.
- [ ] Enterprise apps → o365-mcp → Properties: Assignment required = Yes;
      Users and groups: identita je priradená.
- [ ] Teams admin center → Meetings → Meeting settings → Transcript API access →
      Microsoft Graph access: zistiť stav a podľa potreby zapnúť
      ([Learn](https://learn.microsoft.com/microsoftteams/meeting-transcript-api-access)).
      PowerShell: `Get-CsTeamsMeetingConfiguration` / `Set-CsTeamsMeetingConfiguration
      -EnableGraphTranscriptAccess $true -Identity Global`.

## Guest tenanty

V guest tenante app nevzniká automaticky. Najprv jeden silent pokus
(`o365-mcp status --probe <guest>`). Pri `consent_required` požiadať admina guest tenantu
o admin consent pre o365-mcp (zoznam permissions vyššie) alebo použiť
`[tenants.client_override]`.
