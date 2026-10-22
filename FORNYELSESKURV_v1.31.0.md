# Fornyelseskurv del 1 (v1.31.0) – forslag til løsning

**Status:** forslag til ejerens godkendelse. Der er ikke skrevet kode. Issue #59.
Krav og versionsplacering er godkendt af ejeren 22-10-2026 (se `ROADMAP.md` → "Fornyelseskurv før CCWR og tilbud").
Implementeringen starter først, når dette forslag er godkendt.

Del 1 dækker: opret kurv fra markerede linjer, nummer `FK-` + fem cifre, kurvvisning, I gang med eksisterende
statusforrang, tilføj/fjern/flyt linjer, samme linje i flere kurve med gul ⚠ og aktivitetslog. Import af Ciscos quote i
kurven og dannelse af tilbud er del 2 (foreslået v1.32.0, ikke godkendt).

---

## 1. Kort fortalt

- En **fornyelseskurv** er en navngivet samling linjer fra Fornyelsesoverblikket med eget nummer, fx `FK-00042`.
- Man markerer linjer i overblikket og trykker **Flyt til fornyelseskurv**. Der vælges en ny eller en åben kurv.
- En linje i en åben kurv tæller som **I gang**, når der ikke er en stærkere status. Kurven **skriver aldrig en status**.
- At fjerne eller flytte en linje skriver heller ingen status. Det er aldrig et kundefravalg.
- En kurv slettes aldrig. Den kan **afsluttes** og **genåbnes**. Alt står i aktivitetsloggen.

## 2. Skærmbilleder

Skitserne bruger opdigtede data. Billederne ligger i `docs/fornyelseskurv/`.

**A. Fornyelsesoverblikket.**
- Ny knap i linjen for markerede linjer: **🧺 Flyt til fornyelseskurv**.
- Kurvnummeret vises i kolonnen "Tilbudsnr." ved siden af tilbudsreferencerne fra v1.28.0. Klik åbner kurven.
- Ligger linjen i flere åbne kurve, vises en **gul ⚠**. Ved musen over står fx: "Linjen ligger også i fornyelseskurv FK-00041 og FK-00043."
- Statuskategorien viser "I gang", og tilbudsbehandling viser "I fornyelseskurv".
- Nyt filter: **Kurv:** alle / i en kurv / ikke i en kurv. Det gør det let at finde linjer, ingen har taget.

![Overblikket](docs/fornyelseskurv/a_overblik.png)

**B. Dialogen "Flyt til fornyelseskurv".**
- Valget står på **ny kurv** eller **en åben kurv**. Kurve med samme koncern (GU) står øverst, og man kan søge på FK-nummer.
- Ligger nogle af linjerne allerede i en anden åben kurv, vises det:
  - **Flyt dem** er valgt på forhånd. Så fjernes de fra den gamle kurv.
  - **Lad dem også ligge i den gamle kurv** giver ⚠.

![Dialog](docs/fornyelseskurv/b_dialog.png)

**C. Fornyelseskurve – liste og en kurv.**
- Nyt menupunkt under Renewal: **Fornyelseskurve**.
- Listen viser for hver kurv:
  - nummer og navn
  - koncern
  - ansvarlig
  - antal linjer med fordeling på I gang, Booket og Fravalgt
  - første og sidste udløb
  - status Åben eller Afsluttet
- Filtre: mine/alle, åbne/afsluttede og søg.
- **Kurven selv** viser:
  - **Hoved:** navn (kan rettes), ansvarlig (kan rettes) og note.
  - **Linjer:** kunde, Cisco-konto, produkt, serie, instans, slutdato, status på kunden og statuskategori.
  - **Handlinger på markerede linjer:**
    - Fjern fra kurv
    - Flyt til anden kurv
    - Kopiér serie-/instansnumre til CCWR
  - **Genvej:** "Flyt kundekonto til ny kurv" (vælg Cisco-konto → alle dens linjer).
  - **Knapper:** Afslut kurv / Genåbn kurv og 🕘 historik.

![Kurv](docs/fornyelseskurv/c_kurv.png)

Det, ejeren beskrev om at **udvide perioden for en kunde**, klares i del 1 med overblikkets eksisterende filtre:
søg på kunden og ret Fra/Til. Der bygges ikke et nyt kundeskærmbillede.

## 3. Regler

### 3.1 Status og statuskategori
- Kurven giver en **afledt** behandling, "I fornyelseskurv", på samme måde som "I tilbud" fra v1.27.0. Den skrives ikke i
  databasen som status og overskriver aldrig en status.
- Rækkefølgen i `statuses.classify()` er uændret:
  1. Servicetilstand (E) = Fravalgt → **Fravalgt**, også hvis linjen ligger i en kurv.
  2. Udfyldt status på kunden (fx Booket, Kunden har fravalgt, Afventer kunden) → den status' kategori.
  3. Tom status + tilbudsnr. i PMC-arket → "Tilbud sendt" (I gang).
  4. Tom status + tilbudsbehandling i programmet (tilbud **eller kurv**) → **I gang**.
  5. Ellers Ikke behandlet.
- En kurv tæller kun, når den er **åben**, og linjens nuværende periode passer (se 3.4).
- Kurven registreres aldrig som "Tilbud sendt".
- **Samme regel overalt:**
  - Fornyelsesoverblikket, dashboardet og Excel-eksporten
  - Min uge, prognose, konkurrence og KAM (via `renewal.work_lines`)
  - PMC-arket og Min side (`home.py`)

### 3.2 Flere kurve
- Samme linje må ligge i flere åbne kurve. Så vises den gule ⚠ med de øvrige kurvnumre ved musen over, både i
  overblikket og i kurven.
- **Flyt** fjerner linjen fra den kurv, den flyttes fra, i samme handling. Linjen ligger ikke et øjeblik i begge eller
  i ingen.
- **Tilføj** (fra overblikket med "Lad dem også ligge i den gamle kurv") lader linjen blive i den gamle kurv.

### 3.3 Fjern, flyt, afslut og genåbn – hvad sker der med linjens status?

| Handling | Linjen i kurven | Status på kunden | Statuskategori bagefter |
|---|---|---|---|
| Tilføj til kurv | Aktiv i kurven | Uændret | I gang, hvis der ikke er en stærkere status (3.1) |
| Fjern fra kurv | Markeres som fjernet (med tid, person og årsag) – **slettes ikke** | Uændret – **aldrig "Kunden har fravalgt"** | Som om linjen ikke var i kurven: I gang fra en anden åben kurv eller et tilbud, ellers den skrevne status, ellers Ikke behandlet |
| Flyt til anden kurv | Fjernet i den gamle, aktiv i den nye (én handling) | Uændret | Uændret (stadig i en kurv) |
| Afslut kurv | Alle linjer bevares i kurven som afsluttet historik | Uændret | Kurven giver ikke længere I gang. Linjer uden skrevet status falder tilbage (ofte til Ikke behandlet) |
| Genåbn kurv | Linjerne er aktive igen | Uændret | Som ved Tilføj |

- **Afslut kurv** viser først en optælling: "12 linjer er Booket, 2 er Fravalgt, 3 har ingen afsluttende status og går
  tilbage til Ikke behandlet." Man skal bekræfte, hvis der er linjer uden afsluttende status. Der vælges en årsag:
  - Færdig
  - Oprettet ved en fejl
  - Andet (fritekst)
- Booket og Fravalgt sættes som i dag i overblikket (og i del 2 via tilbuddet), ikke af kurven.
- Kurvens ansvarlige ændrer ikke linjernes ansvarlige. Reglen fra v1.28.0 om ansvarlig gælder uændret.

### 3.4 Nye udløbsperioder (én fornyelse ad gangen, v1.23.0)
- Når en linje lægges i en kurv, gemmes linjens periode: Ciscos slutdato, eller PMC-arkets udløbsdato for "Kun i PMC".
- Viser Cisco senere en slutdato **mere end 30 dage** senere (samme regel som `periods.is_new`), hører kurven til den
  **tidligere** fornyelse:
  - linjen tæller ikke længere som I gang via den kurv
  - i kurven vises den med mærket "Ny periode hos Cisco – hører til tidligere fornyelse"
  - den bliver i kurven som historik. Intet flyttes eller slettes automatisk.
- En flytning på 30 dage eller mindre er den samme periode. Der sker ikke noget.
- Den nye periode starter forfra: linjen kan lægges i en **ny** kurv. Den gamle kurv bevarer sin historik og kan afsluttes.
- En booket eller fravalgt tidligere periode tæller fortsat på sin egen dato i Min uge (uændret fra v1.23.0).

### 3.5 Linjer, der forsvinder
- Forsvinder en linje fra Ciscos data, bliver den i kurven. Kurven gemmer de få oplysninger, der skal til for at vise
  den: kunde, Cisco-konto, koncern, produkt, serie, instans og periode. Den vises som "Findes ikke længere i overblikket".
- Kurven gemmer ikke hele rækker, priser, kontaktpersoner eller filer.

### 3.6 Hvilke linjer kan komme i en kurv
- Hovedlinjer fra Fornyelsesoverblikket: service, licens og "Kun i PMC".
- Minor-linjer følger deres hovedlinje og lægges ikke i kurven hver for sig, som i tilbuddene.
- Subscriptions er ikke med i del 1.
- Højst 2.000 linjer pr. handling.
- Markeringen skal høre til den udgave af overblikket, linjerne blev vist i. Det er samme kontrol som ved masseændring:
  er overblikket bygget om imellem, gemmes intet, og listen hentes igen.

## 4. Datamodel

To nye tabeller og én tæller. Intet i de eksisterende tabeller ændres eller slettes. Der kommer ingen ny historiktabel:
historikken er aktivitetsloggen.

**`baskets`** – én række pr. kurv

| Felt | Indhold |
|---|---|
| `id` | Intern nøgle |
| `number` | `FK-00042` (unik, genbruges aldrig) |
| `name` | Navn, som standard koncern- eller kundenavnet fra første linje. Kan rettes |
| `gu`, `gu_name` | Koncern fra første linje (til sortering og visning) |
| `owner` | Ansvarlig. Som standard den, der opretter kurven (testprofil). Kan rettes |
| `note` | Fritekst, højst 3.000 tegn |
| `state` | `open` / `closed` |
| `created_at`, `created_by` | Hvornår og hvem |
| `closed_at`, `closed_by`, `close_reason` | Sidste afslutning. Genåbning nulstiller dem, men begge dele står i loggen |

**`basket_lines`** – én række pr. linje pr. gang, den er lagt i en kurv

| Felt | Indhold |
|---|---|
| `id` | Intern nøgle |
| `basket_id` | Kurven |
| `ident` | Linjens faste nøgle i overblikket (samme nøgle som programmets egne statusrettelser) |
| `period` | Linjens periode, da den blev lagt i kurven |
| `customer`, `customer_id`, `gu`, `product`, `serial`, `instance` | Mindste visning, hvis linjen forsvinder |
| `added_at`, `added_by` | Hvornår og hvem |
| `removed_at`, `removed_by`, `removed_reason` | Tom = aktiv. Årsag: "Fjernet" eller "Flyttet til FK-…" |

- Højst én **aktiv** række pr. kurv og linje (unikt indeks på `basket_id, ident`, hvor `removed_at` er tom). En linje,
  der fjernes og lægges i igen, får en ny række, så hele forløbet kan ses.
- **Nummer:** fortløbende fra `FK-00001`. Det tildeles i samme transaktion, som kurven oprettes. Et nummer bruges aldrig
  igen. Ved `FK-99999` stopper oprettelsen med en tydelig besked. Det er langt ude i fremtiden.
- Kurve og linjer slettes aldrig af programmet. Opdateringen fra v1.30.0 opretter kun de nye tabeller.

## 5. Hvor det kobles ind (teknisk)

- **`baskets.py` (nyt modul):** opsætning af tabeller, opret, tilføj, fjern, flyt, afslut, genåbn, ret navn,
  ansvarlig og note, samt opslaget "aktive kurve pr. linje" (`ident` → `[(nummer, periode)]`) til visningen.
- **`statuses.py`:** ny behandling `in_basket` i `HANDLING_TREATMENTS`. Etiketten "I fornyelseskurv" står i
  `pmc.TREATMENT_LABELS`. Ingen nye statuslister andre steder.
- **`renewal.classify_row`, `_dashboard`, `search`, eksport og `work_lines`:** bruger kurvopslaget sammen med tilbuddene.
  Tilbudsbehandling (Godkendt/Sendt/I tilbud) vises før "I fornyelseskurv". Kategorien er I gang i alle tilfælde.
- **`home.py` og `pmc.py` (PMC-arket):** bruger samme opslag, så tallene er ens.
- **Ingen ombygning af overblikket:** kurvoplysningen læses, når der søges, som tilbudsreferencerne. En kurvhandling
  bygger altså ikke overblikket om.
- **`app.py`:** nye `/api/baskets…`-handlinger. Alle ændringer kræver redigeringsret til Fornyelsesoverblikket
  (`need('renewal')`). At se kurve kræver se-ret. Aktøren sættes af serveren (v1.30.0).
- **`activity.py`:** nye hændelser i kataloget (afsnit 6). Ny enhedstype `basket` med se-ret via `renewal`. Hver
  linjehændelse skrives også på linjen (`line`), så 🕘 på linjen viser "Lagt i FK-00042". Alt skrives i samme
  transaktion som ændringen.
- **`index.html`:** knappen, dialogen, chip og ⚠ i overblikket, kurvfilteret og den nye side "Fornyelseskurve".

## 6. Aktivitetslog

| Hændelse | Tekst | Skrives på |
|---|---|---|
| `basket_created` | Fornyelseskurv oprettet | kurv |
| `basket_line_added` | Linje lagt i fornyelseskurv | kurv + linje |
| `basket_line_removed` | Linje fjernet fra fornyelseskurv | kurv + linje |
| `basket_line_moved` | Linje flyttet til anden fornyelseskurv | begge kurve + linje |
| `basket_updated` | Fornyelseskurv rettet (navn, ansvarlig, note – før/efter) | kurv |
| `basket_closed` | Fornyelseskurv afsluttet (med årsag og optælling) | kurv |
| `basket_reopened` | Fornyelseskurv genåbnet | kurv |

Ved mange linjer i én handling skrives én hændelse pr. linje plus én samlet hændelse på kurven, så historikken på hver
linje er komplet.

## 7. Tests (planlagt)

- **`tests/basket_test.py` (uden server):**
  - nummerformat og fortløbende numre
  - I gang og statusforrang: Servicetilstand Fravalgt, Booket og en skreven status vinder
  - fjern og flyt skriver aldrig status
  - flytning sker i én handling
  - flere kurve giver ⚠-oplysning
  - afslut og genåbn
  - ny periode (>30 dage) og ≤30 dage
  - linje, der forsvinder
  - aktivitetslog og kontrol af kæden
  - rettigheder
  - ingen ombygning ved kurvhandlinger
- **`tests/basket_ui_test.py` (med server, tom database):**
  - knappen og dialogen
  - chip og gul ⚠ med teksten ved musen over
  - kurvsiden, flyt kundekonto til ny kurv, afslut med optælling
  - ingen JS-fejl
- Eksisterende tests køres igen: tilbud/booking, aktivitetslog, statuskategorier, perioder, rettigheder og overblik.
  Opdateringen fra v1.30.0 testes med opdigtede data.

## 8. Ikke med i del 1

- Import af Ciscos quote i kurven og dannelse af tilbud fra kurven (del 2, foreslået v1.32.0).
- Valg af Navision-debitor på kurven. Debitorkilden undersøges under #58.
- Opgaver, kontrolpunkter og risici. Tilknytningen er ikke besluttet (TODO 39).
- Subscriptions i kurve.
- Automatisk afslutning af en kurv.

## 9. Spørgsmål til ejeren (få, konkrete)

1. **Nummerering:** fortløbende fra `FK-00001`. Er det i orden, eller skal der startes et andet sted, fx `FK-10001`?
2. **Allerede i en kurv:** når "Flyt til fornyelseskurv" bruges på linjer, der ligger i en anden åben kurv, er **Flyt**
   (fjern fra den gamle) valgt på forhånd. "Lad dem også ligge i den gamle kurv" kan vælges. Er det rigtigt?
3. **Afslut kurv:** alle med redigeringsret til overblikket må afslutte og genåbne (som Genåbn tilbud). Afslutning
   kræver bekræftelse, når der er linjer uden afsluttende status, og en årsag. Er det rigtigt?
4. **Fejloprettede kurve:** de afsluttes med årsagen "Oprettet ved en fejl" i stedet for at blive slettet, så intet
   forsvinder af historikken. Er det i orden?
