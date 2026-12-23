# o365-mcp

MCP server, cez ktorý agent v OpenCode/OpenChamber priamo číta a zapisuje dáta Microsoft 365 jednej identity naprieč tenantmi, do ktorých má táto identita prístup.

## Language

**Identita**:
Jeden pracovný účet používateľa v Entra ID. Patrí do práve jedného home tenantu.
_Avoid_: účet, user, profil

**Home tenant**:
Tenant, v ktorom identita vznikla a kde má mailbox, kalendár a OneDrive.
_Avoid_: domovský tenant, primárny tenant, organizácia

**Guest tenant**:
Iný tenant, do ktorého je identita pozvaná ako B2B guest. Množina guest tenantov sa v čase mení.
_Avoid_: resource tenant, externý tenant, zákaznícky tenant

**Dostupný tenant**:
Home tenant alebo guest tenant, s ktorým server práve pracuje: objavený alebo ručne pridaný, nie je vylúčený a nemá zaznamenané zlyhanie prístupu.
_Avoid_: pripojený tenant, aktívny tenant

**Negatívna cache**:
Záznam v `state.json` o tenante, pre ktorý zlyhal silent pokus o token. Kým platí, server pre ten tenant ďalší pokus nerobí. Prežije reštart a zruší ju login, logout alebo `tenants refresh`.
_Avoid_: blacklist, zoznam chýb

**Fan-out**:
Jedno čítanie alebo vyhľadávanie spustené súbežne vo všetkých dostupných tenantoch, s výsledkom spojeným do `items`, `skipped` a `errors`.
_Avoid_: broadcast, multi-query

**Projekt**:
Pracovná zákazka, ktorej komunikácia a dokumenty môžu byť rozložené vo viacerých tenantoch. Server tento pojem nepozná. Mapovanie projektu na tímy, sites a tenanty patrí do projektových skillov.
_Avoid_: zákazník, tenant
