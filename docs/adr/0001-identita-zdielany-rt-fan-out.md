# ADR 0001: Jedna identita, zdieľaný refresh token a fan-out cez tenanty

- Stav: prijaté
- Dátum: 2026-12-23

## Kontext

Komunikácia a dokumenty jedného projektu bývajú rozložené vo viacerých tenantoch: v home
tenante identity a v jednom alebo viacerých guest tenantoch (B2B). Množina guest tenantov
sa mení. Server nesmie mať v kóde žiadne tenant ID, client ID ani UPN.

Entra viaže refresh token na kombináciu používateľa a clienta, nie na tenant: „A client can
use a refresh token to acquire access tokens across any combination of resource and tenant
where it has permission to do so“
([Refresh tokens](https://learn.microsoft.com/entra/identity-platform/refresh-tokens)).
MSAL Python ukladá jeden refresh token na používateľa a client bez realmu a pri chybe
refreshu ho nemaže. Parameter `authority` v `acquire_token_silent` však ignoruje.

## Rozhodnutie

1. **Jedna inštancia servera = jedna identita = jeden `config.toml`.** Druhá identita je druhá
   inštancia s vlastným `--config`.
2. **Jedna token cache na identitu** (`msal-extensions` `PersistedTokenCache`, súbor s mode 600
   a lockom). Jeden zdieľaný refresh token pre všetky tenanty.
3. **`PublicClientApplication` pre každý tenant** (authority `…/<tenant>`) nad spoločnou cache.
4. **Server robí len `acquire_token_silent_with_error`.** Interaktívny flow a `remove_account`
   sa v serveri nevolajú nikdy. Strata zdieľaného refresh tokenu by zrušila prístup do všetkých
   tenantov, preto sa nemaže ani pri chybách typu `AADSTS530036`, ktoré mazanie odporúčajú.
5. **Negatívna cache v `state.json`:** tenant so zlyhaným silent pokusom sa ďalej neskúša.
   Záznam nesie `login_epoch`, ktorý zvyšuje `login` a `logout`, takže prežije reštart a zruší
   ho až zmena token cache alebo `tenants refresh`. Tak nevzniká slučka zlyhaných
   non-interactive sign-inov v cudzom tenante.
6. **Discovery tenantov cez ARM `GET /tenants`** (delegated `user_impersonation`) pri logine,
   pri `tenants refresh` a lenivo pri prvom volaní toolu po štarte servera (jedna discovery
   zdieľaná súbežnými volaniami; samotný štart servera nerobí žiadne sieťové volanie). Bez ARM
   consentu platí `include` z configu.
7. **Fan-out:** čítanie a vyhľadávanie bez parametra `tenant` ide súbežne cez všetky dostupné
   tenanty. Výstup `{items:[{tenant,…}], skipped, errors, next}`; chyba jedného tenantu
   neovplyvní ostatné. Zápis vyžaduje explicitný `tenant` (okrem služieb len v home tenante).
8. **Login len cez CLI**, jeden interaktívny pokus, predvolene v prehliadači (auth code + PKCE).
   Device code len ako voľba, lebo session z device code je „protocol tracked“ a guest tenant
   s blokom device code flow by zablokoval aj silent refresh.
9. **Client:** vlastná multitenant app registration (public client, static permissions, login
   s `.default`) pokryje Graph aj ARM jedným consentom. Bez `client_id` v configu sa použije
   Microsoft Graph Command Line Tools s dynamickými scopes a s varovaním.

## Dôsledky

- Jeden login stačí pre home tenant aj pre guest tenanty, kde je client odsúhlasený a kde to
  dovolí Conditional Access. Inak `o365-mcp login --tenant <guest>`.
- Každý zlyhaný silent je záznam v non-interactive sign-in logs cieľového tenantu. Negatívna
  cache drží ich počet na jeden na tenant a login.
- Pre tenant s `client_override` treba samostatný login (iný client = iný refresh token).
  S Graph CLI clientom žiadajú login aj silent dynamické scopes Tier A pre guesta (bez Mail,
  Calendars, People a bez admin-only scopes). Guest login zruší negatívnu cache len svojho
  tenantu, `login_epoch` sa nemení.
- Klasifikácia chýb (`admin_guest_tenant`, `admin_home_tenant`, `login_required`,
  `consent_required`, plus technické `config_error` a `transient`) hovorí, kto má konať.

## Zistenia z praxe

- 2026-12-23: ARM `GET /tenants` vracia `tenantCategory = "Home"` aj pre B2B guest tenanty.
  Home tenant sa preto určuje len z identity (`tid` v ID tokene pri logine), `tenantCategory`
  sa iba zobrazuje.
- 2026-12-23: ARM `defaultDomain` je pri guest tenantoch `*.onmicrosoft.com`. Vlastné domény
  sú v zozname `domains` a identifikátor tenantu sa rozlišuje aj podľa nich.
- 2026-12-23: prvý silent pokus do guest tenantu bez consentu pre app skončí `AADSTS65001`
  ešte pred vyhodnotením Conditional Access. MFA trust a blok device code sa teda dajú overiť
  až po udelení consentu.
