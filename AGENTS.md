# AGENTS.md

Pravidlá pre agentov, ktorí pracujú na tomto repe. Pojmy sú v [GLOSSARY.md](GLOSSARY.md),
architektonické rozhodnutia v [docs/adr/](docs/adr/).

## Čo to je

Tenantovo nezávislý MCP server pre Microsoft 365. Jedna inštancia = jedna identita
(jeden `config.toml`). Server číta a zapisuje cez Microsoft Graph v home tenante identity
a v jej guest tenantoch. Server sa v OpenCode volá `o365`, tooly majú tvar
`<služba>_<sloveso>` (OpenCode ich ukáže ako `o365_<služba>_<sloveso>`).

## Pravidlá práce (záväzné)

- **Prihlásenie:** najviac jeden pokus na účet a tenant. Interaktívny login (`o365-mcp login`)
  spúšťa výhradne používateľ. Agent mu dá presný príkaz a počká na výsledok. Agent nevolá
  Graph ani ARM so skutočným tokenom, kým to používateľ výslovne nepovolí.
- **Server je len silent.** V serverovom kóde (`auth.py`, `server.py`, `graph.py`,
  `fanout.py`, `discovery.py`, `runtime.py`) sa nikdy nevolá interaktívny ani device code
  flow ani `remove_account`. Zdieľaný refresh token sa nikdy nemaže. Stráži to test
  `tests/test_auth.py::test_server_side_modules_never_reference_interactive_api`.
- **Zápis do M365:** nikdy bez výslovného potvrdenia používateľa v chate, ani pri testoch.
  Smoke test so zápisom (`scripts/smoke.py --write`) agent sám nespúšťa.
- **Tajomstvá:** nikdy do chatu ani do repa. Brať ich z password managera (napr. `op read`)
  alebo cez `openchamber_secret`.
- **Externé akcie** (GitHub repo, app registration, zmeny v Entra alebo Teams Admin Center)
  len po súhlase používateľa. Skript `scripts/setup_app_registration.py` agent nespúšťa.
- **Checklist:** po každom kroku hneď odškrtnúť checklist tiketu s dátumom a s tým, kto
  krok urobil alebo ako sa overil.

## Verejné repo

Repo je verejné. Do repa nesmú ísť:

- názvy zákazníkov ani firiem, tenant ID, domény, client ID konkrétnej app registration,
  e-maily ani mená,
- tajomstvá, token cache, `state.json`, `config.toml`.

V príkladoch a testoch používaj fiktívne hodnoty (`contoso.com`, `fabrikam.com`,
`11111111-…`). Jediné pevné ID v `src/` je dokumentovaný fallback client Microsoft Graph
Command Line Tools (`constants.GRAPH_CLI_CLIENT_ID`); stráži to `tests/test_hygiene.py`.
Konkrétna konfigurácia patrí len do `~/.config/o365-mcp/`.

## Vývoj

```bash
uv sync                      # .venv v repe, Python 3.13
uv run pytest                # mock testy, bez siete
uv run ruff check && uv run ruff format --check
uv run pyright
uv lock --upgrade && uv sync # upgrade závislostí (verzie sú pinnuté v pyproject.toml)
```

Po zmene kódu zvýš `O365_MCP_VERSION` v `environment` záznamu `o365` v `opencode.json`,
aby OpenCode server reštartoval.

## Mapa kódu

| Modul | Zodpovednosť |
|---|---|
| `config.py` | `config.toml` (len čítanie), cesty |
| `state.py` | `state.json`: identita, discovery, negatívna cache, `login_epoch`; zámok a mode 600 |
| `tokencache.py` | `PersistedTokenCache` (msal-extensions), mode 600, lock |
| `errors.py` | štruktúrované chyby, klasifikácia AADSTS |
| `tenants.py` | tenanty: discovery + `include` − `exclude`, aliasy, rozlíšenie identifikátora |
| `auth.py` | silent-only `TokenProvider`, `PublicClientApplication` na tenant, kontrola identity |
| `login.py` | jediný interaktívny pokus (len CLI) |
| `discovery.py` | ARM `GET /tenants` |
| `graph.py` | async Graph klient: retry, semafory, download, upload session, monitor |
| `fanout.py` | fan-out cez tenanty, kurzor `next` |
| `server.py` | MCP server, `me_get`, `graph_get`, registrácia služieb |
| `toolkit.py` | spoločné pre tooly: fan-out, volanie v jednom tenante, argumenty, stiahnutie + extrakcia |
| `tools_mail.py`, `tools_calendar.py` | mail a kalendár (len home tenant) |
| `tools_teams.py` | tímy, kanály, chaty; `scope_unavailable` pri chýbajúcom admin-only scope |
| `tools_files.py` | súbory (Search API, OneDrive, knižnice, `?format=pdf`) a sites |
| `extract.py`, `htmltext.py` | text z docx/xlsx/pptx/pdf/eml a HTML → text |
| `selects.py`, `limits.py` | predvolené `$select`, limity a throttling |
| `cli.py` | `serve`, `login`, `logout`, `tenants`, `status` |

Testy používajú len fiktívne fakes (`tests/conftest.py`): MSAL je nahradený `FakeApp`,
HTTP cez `respx` alebo `httpx.MockTransport`. PDF vzorky v `tests/fixtures/` generuje
`tests/fixtures/make_pdfs.py` (fiktívny obsah, font DejaVu).

`scripts/legacy/` obsahuje skripty starej verzie, prenesené bez refactoru. Používajú staré
API a nie sú funkčné; ruff a pyright ich vynechávajú.
