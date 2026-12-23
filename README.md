# o365-mcp

Tenantovo nezávislý [MCP](https://modelcontextprotocol.io) server pre Microsoft 365. Agent
(OpenCode, OpenChamber, iný MCP klient) cez neho číta dáta jednej identity cez Microsoft
Graph v jej home tenante aj v jej guest tenantoch (B2B), bez akéhokoľvek tenant ID v kóde.

Stav: **vlna 0** (základ): auth vrstva, discovery tenantov, Graph klient, fan-out a tooly
`me_get` a `graph_get`. Ďalšie vlny pridajú mail, Teams, súbory, kalendár a zápis.

## Ako to funguje

- Jedna inštancia = jedna identita = jeden `config.toml` ([ADR 0001](docs/adr/0001-identita-zdielany-rt-fan-out.md)).
- `o365-mcp login` urobí **jeden** interaktívny pokus (prehliadač, auth code + PKCE). Server
  potom robí len silent refresh. Jeden refresh token slúži všetkým tenantom.
- Guest tenanty sa zistia cez ARM `GET /tenants`. Bez ARM consentu platí `include` z configu.
- Čítanie bez parametra `tenant` ide cez všetky dostupné tenanty (fan-out). Zlyhaný tenant
  sa objaví v `errors` s príkazom, ktorý má spustiť používateľ, a do ďalšieho loginu sa
  neskúša (negatívna cache).

## Inštalácia

Potrebuje [uv](https://docs.astral.sh/uv/) a Python 3.13.

```bash
git clone https://github.com/onnder/o365-mcp ~/projects/o365-mcp
cd ~/projects/o365-mcp
uv sync
.venv/bin/o365-mcp --help
```

## App registration

Odporúčaná je vlastná multitenant app registration v home tenante (public client, static
permissions, admin consent). Idempotentný skript a checklist:
[docs/setup-app-registration.md](docs/setup-app-registration.md).

Bez `client_id` sa použije Microsoft Graph Command Line Tools
(`14d82eec-204b-4c2f-b7e8-296a70dab67e`) s dynamickými scopes. ARM discovery a scopes s
admin consentom potom nemusia fungovať.

## Konfigurácia

`~/.config/o365-mcp/config.toml` (iná cesta: `--config` alebo `O365_MCP_CONFIG`):

```toml
client_id = "<appId vlastnej app registration>"   # voliteľné

[tenants]
include = []          # fallback bez ARM discovery (doména alebo tenant ID)
exclude = []          # tenanty, ktoré server nemá používať

[tenants.aliases]     # voliteľné
# fab = "fabrikam.com"

[tenants.client_override]   # voliteľné: iný client pre tenant (= samostatný login)
# "fabrikam.com" = "14d82eec-204b-4c2f-b7e8-296a70dab67e"
```

Program `config.toml` nikdy neprepisuje. Vedľa neho vzniknú `token_cache.bin` a `state.json`
(identita, objavené tenanty, negatívna cache), oba s právami 600.

## Prihlásenie

```bash
.venv/bin/o365-mcp login                         # home tenant, prehliadač, potom discovery
.venv/bin/o365-mcp status                        # offline prehľad: identita, tenanty, tokeny
.venv/bin/o365-mcp status --probe fabrikam.com   # presne jeden silent pokus pre tenant
.venv/bin/o365-mcp login --tenant fabrikam.com   # jeden pokus priamo v guest tenante
                                                 # (zruší negatívnu cache len tohto tenantu)
.venv/bin/o365-mcp tenants refresh               # discovery znova, zruší negatívnu cache
.venv/bin/o365-mcp tenants list
.venv/bin/o365-mcp logout                        # zmaže token cache (všetky tenanty)
```

Pri `client_override` na Microsoft Graph Command Line Tools žiada `login --tenant` aj server
dynamické scopes Tier A, v guest tenante bez Mail, Calendars a People. Admin-only scopes sa
nežiadajú, takže tooly, ktoré ich potrebujú (napr. správy v kanáloch), tam vrátia chybu.
Naša app registration žiada vždy `.default`.

Každý `login` je jeden pokus bez opakovania. Pri chybe vypíše `error_codes`,
`correlation_id`, `trace_id` a klasifikáciu (kto má konať) a skončí s nenulovým kódom.

## Zapojenie do OpenCode

`~/.config/opencode/opencode.json`, sekcia MCP serverov:

```jsonc
"o365": {
  "type": "local",
  "command": ["/Users/<user>/projects/o365-mcp/.venv/bin/o365-mcp", "serve"],
  "cwd": "/Users/<user>/projects/o365-mcp",
  "environment": { "O365_MCP_VERSION": "1" }
}
```

Po zmene kódu zvýš `O365_MCP_VERSION`, aby OpenCode server reštartoval.

## Tooly

| Tool (v OpenCode) | Čo robí |
|---|---|
| `o365_me_get(tenant?)` | `/me` v každom dostupnom tenante alebo v `tenant` |
| `o365_graph_get(path, tenant?, params?, cursor?)` | ľubovoľný Graph GET; bez `tenant` fan-out; `next` z výsledku pošli ako `cursor` |

Výstup je kompaktný JSON:
`{items:[{tenant,…}], skipped:[{tenant,reason}], errors:[{tenant,classification,error_codes,correlation_id,command,…}], next, tenants}`.
Cesty k mailu, kalendáru a people guest tenanty preskočia (`service_unavailable_for_guest`).

## Smoke test

Spúšťa používateľ, len čítanie:

```bash
.venv/bin/python scripts/smoke.py --wave 0 [--guest fabrikam.com]
```

## Vývoj

Pozri [AGENTS.md](AGENTS.md). Skrátene: `uv run pytest`, `uv run ruff check`,
`uv run ruff format --check`, `uv run pyright`. CI na GitHub Actions spúšťa to isté.
