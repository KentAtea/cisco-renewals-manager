# Cisco Renewals Manager

Lokalt værktøj til Atea Danmarks Cisco Renewal-team: fornyelsesoverblik (Cisco CCW-R + PMC-ark), Subscriptions,
EA Opportunity Finder, kundekartotek og tilbudsgenerering. Programmet kører på brugerens egen pc (Windows eller Mac) på
http://127.0.0.1:8765. **Alle data bliver på pc'en** i `renewals.db` – den må aldrig lægges på GitHub.

## Start programmet

Krav: Windows med Python 3.10 eller nyere (`py -3 --version`). Ingen ekstra pakker – xlsxwriter og truststore ligger
som `*_vendor.zip` i mappen.

1. Dobbeltklik på `START_WINDOWS.bat` (eller kør `py -3 app.py` i mappen).
2. Browseren åbner http://127.0.0.1:8765. Luk det sorte vindue for at stoppe programmet.
3. Data importeres i programmet: CCW-R-eksporter under Indstillinger, PMC-arket under PMC-ark,
   subscription-Excel under Subscriptions-overblik.

Kun én version kan køre ad gangen (port 8765). Starter en ny version ikke, så luk alle Python-processer først.
PDF-eksport kræver `INSTALL_PDF.bat` én gang.

**Mac (fra v1.29.0):** samme program, database og opdaterings-ZIP. Kræver Python 3.10+ fra python.org (universal2 –
Apple Silicon og Intel). Dobbeltklik på `START_MAC.command`; PDF kræver `INSTALL_PDF_MAC.command` én gang. Se
[MAC_INSTALLATION.md](MAC_INSTALLATION.md) for installation, godkendelse i macOS første gang og testvejledning.

## Opdatering hos brugerne

Nye versioner leveres som ZIP og installeres under **Indstillinger → Opdatér programmet** (derefter Ctrl+F5).
`renewals.db` overskrives aldrig; der tages backup før opdatering.

Byg en pakke (versionsnummer skal også stå i `VERSION` i `app.py`):

```
python tools/package.py . 1.19.0
```

Pakken skrives til `release/` og indeholder kun programfiler – aldrig tests, testdata, databaser, logs eller backups.

## Tests

Al testdata i `testdata/` er **opdigtet** (TESTKUNDE ALFA A/S, example.com osv.). Brug aldrig rigtige kundefiler i repoet.

Uden server (Python + openpyxl):

```
pip install openpyxl
python tests/history_test.py
python tests/uncovered_test.py
```

Mod en kørende server (start `python app.py` i en anden terminal, i en mappe uden rigtig `renewals.db`):

```
python tests/http_test.py        # import, PMC, CCW-R, subscriptions, tilbud
python tests/ea_test.py          # EA Opportunity Finder (kræver tom database)
python tests/v1105_test.py fresh   (kræver tom database)
python tests/stop_server.py      # stopper testserveren
```

Browsertests (kræver Playwright: `pip install playwright` og `playwright install chromium`):

```
python tests/ui_test.py
python tests/renewal_ui.py       # nyt Fornyelsesoverblik
python tests/recon_ui.py         # afstemning PMC <-> Cisco
python tests/sidebar_test.py
python tests/kam_ui_test.py
python tests/cf_ui_test2.py
```

Testene skriver skærmbilleder til `shots/` og en testdatabase i mappen – begge holdes ude af Git (`.gitignore`).

## Sikkerhed og data

- Programmet lytter kun på 127.0.0.1 og kræver en nøgle pr. opstart for alle ændringer (X-CRM-Token).
- Kundedata, priser og kontrakter må ikke deles med eksterne tjenester uden Ateas godkendelse.
- `.gitignore` holder databaser, logs, backups, Excel/CSV/PDF-eksporter og `.env`/nøglefiler ude af repoet.

---

# Versionshistorik

# v1.66.0 – Service til produkt (#348)
Ciscos fil "Service to Product" fortæller, hvilke service-SKU'er der passer til et produkt i hvert serviceprogram. Ejerens krav og
beslutninger på #348 (senest 03-12-2026: prisreglen, flere serviceprogrammer, v1.66.0, testplanen, designtillægget og udviklingsstart).
Bygget i to dele: PR A (#359, serveren, lagt sammen) og PR B (brugerfladen). Merge af PR B, udgivelse og ZIP er ikke godkendt.

**Brugerfladen (PR B, designspec #347 afsnit 4 og 6 og tillægget på #348):**
- **Kassen "Service til produkt"** i Indstillinger → Prisliste (kun administrator), mellem GPL-kassen og Cisco-prisstigning. Træk filen
  ind (én fil pr. serviceprogram, op til 200 MB) – fremdrift i tre trin, Annullér og "Gem serviceliste" som i GPL-kassen.
- Forhåndsvisningen viser programmet og Ciscos dato, om filen er det første program, et nyt program (de andre bevares), eller om den
  erstatter et programs aktive fil (også når navnet står lidt anderledes i filen), antal koblinger, markører, rækker uden service-SKU
  og dækningen ("x af y udækkede enheder får mindst ét serviceforslag (før: z)"). Er filen den samme som den aktive, er Gem grå. En
  ældre dato end den aktive fil giver en gul advarsel.
- Tabellen "Indlæste serviceprogrammer" har én række pr. program (fil, Ciscos dato, indlæst, antal, alder); filer over 30 dage nævnes i
  én advarsel. "Tidligere filer" viser alle programmers filer som Aktiv/Erstattet. Et program kan ikke fjernes.
- **Find enhed:** en udækket enhed får knappen **"Vis serviceforslag (n)"**. Forslagene vises med serviceniveau og service-SKU (og
  serviceprogram, når flere programmer er indlæst), højst 20 ad gangen med "Vis alle n", og kan søges i. Prisen står som "Listepris pr.
  enhed (12 mdr.)" og "× n enheder"; prisen fra filen har teksten »Pris fra Service til produkt«, og uden pris står "Pris ikke oplyst af
  Cisco". Uden Se på Fornyelsesoverblik vises ingen priser. Kun visning – intet gemmes på enheden. Tomme tilstande: ingen fil (med "Gå
  til Prisliste" for administratoren), intet produkt-SKU og intet forslag til produktet.

**Serveren (PR A):**
- Ny import i Indstillinger → Prisliste (kun administrator): forhåndsvisning, Annullér og Gem som ved GPL (#347). Filen læses
  strømmende og sendes kun én gang; forhåndsvisningen skriver aldrig i `renewals.db`. Kun én fil ad gangen på tværs af GPL og
  Service til produkt.
- Programmet kendes på navnet i filen (aldrig filnavnet; store/små bogstaver og mellemrum er ligegyldige). Flere programmer står
  side om side. En ny fil for samme program gemmer kun ændringerne; samme fil igen giver 0 ændringer. Intet slettes.
- Ciscos markører (Not Mapped, NONORD, N/A, Not Present, Not Available) bliver aldrig til en SKU eller en pris.
- Find enhed: en udækket enhed får et resumé, og `/api/find/serviceforslag` giver forslagene pr. program og serviceniveau.
  Pris: GPL-prisen for netop service-SKU'en; mangler den (også ved en konflikt i GPL), servicens pris fra filen med teksten
  »Pris fra Service til produkt«; ellers intet beløb (aldrig 0). Priser kun med Se på Fornyelsesoverblik.
- GPL gemmer nu også de service-SKU'er, programmerne foreslår til udækkede enheder.
- Aldrig i kundeportal, kundetilbud, KAM-pakke, Navision eller Excel-eksporter. Hændelsen `stp_file_imported` uden priser.

Tests: `tests/stp_348_test.py` (stor fil: `python tests/stp_348_test.py stor`) · med server: `tests/stp_348_http_test.py` og
`tests/stp_348_ui_test.py` (nye).

# v1.65.2 – "Se som …" står inden for skærmen på mobil (#357)
**Fejlrettelse.** På en smal skærm (fx 375 px) gik dialogen "Se som …" ud over skærmens nederste kant, når den blev åbnet fra
menuskuffen i julens periode – julepynten skubbede knappen længere ned. Godkendt af ejeren 01-12-2026.

- Dialogen åbner under knappen, når der er plads, ellers over den. Er skærmen for lav, står den så højt som muligt, og resten af
  listen nås ved at rulle i dialogen. Den står altid helt inden for skærmen.
- Kun placeringen er ændret. Indhold, tastaturbetjening, rettigheder og "Kun visning" er som før.

Tests: `tests/stilb_190_ui_test.py` (afsnit 1b, ny – uafhængig af dato og sæsonpynt).

# v1.65.1 – Rigtigt navn i CCW-R-importkvitteringen (#294)
**Fejlrettelse.** Efter import af en Subscriptions-eksport stod der "Importeret: Service 2.887", selv om linjerne var gemt rigtigt
som Subscriptions. Kravene K1–K2, v1.65.1 og testplanen er godkendt af ejeren 28-11-2026, udviklingsstart 29-11-2026.

- Kvitteringen bruger nu de samme navne som Datakilder: Service, Licenser, Subscriptions, Udækkede enheder og Ukendt kategori
  (før "Ukendt"). Eksempel: "Importeret: Service 3 · Licenser 2 · Subscriptions 4".
- Kun navnet er ændret. Tallene, rækkefølgen og resten af kvitteringen er som før. Importen, kategoriseringen og data er uændrede.

Tests: `tests/kvittering_294_ui_test.py` (ny).

# v1.65.0 – Ciscos listepriser (GPL) (#347 del 1)
Krav K1, K2, K4, K6 og K7 på #347, designspec og v1.65.0 godkendt af ejeren 26-11-2026 (AFL-I347-8). Ejerens valg 26-11-2026: kun de
SKU'er, programmet bruger, gemmes. Bygget i to dele: PR A (#350, serveren) og PR B (#352, brugerfladen), begge lagt sammen 28-11-2026
på ejerens besked. Ejeren har testet en test-ZIP med Ciscos rigtige prisfil (bestået).

**Brugerfladen (PR B):**
- **Ny fane Indstillinger → Prisliste** (kun administrator, efter Data og import): en info-boks om, at listepriserne er fortrolige og i USD,
  kassen **Ciscos listepriser (GPL)** og kassen **Cisco-prisstigning · varslede prisændringer**, som er flyttet uændret hertil fra Data og
  import. "Gå til Prisliste" på Min uge-kortet Cisco-prisstigning åbner fanen med fokus på prisstigningens trækfelt.
- **Ciscos listepriser (GPL):** træk filen ind (op til 200 MB). Fremdrift i tre trin (sender filen, læser fanerne, forhåndsvisning klar)
  med bjælke; Annullér stopper og rydder op ("Annulleret – intet er gemt."). Forhåndsvisning med faner, varerækker, SKU'er, dubletter,
  konflikter ("Vis de n"), ugyldige rækker ("Vis dem"), dækning og alder. Gem prisliste med fremdrift. Aktiv prisliste med Ciscos dato
  og alder (gult mærke og advarsel over 30 dage), dækning med vinduet "SKU'er uden listepris", tidligere prislister, "Sådan henter du
  filen hos Cisco" og det interne Excel-udtræk.
- **Kolonnen "Listepris (GPL, 12 mdr.)"** kan vælges i kolonnevalget i Fornyelsesoverblikket (lige efter Listepris (PMC)) og i Cisco
  Service (gruppen Pris). Den er ikke valgt som standard og vises for alle med Se på Fornyelsesoverblik. Beløb i USD med antal og
  stykpris, ellers "Ikke i prislisten" med årsagen eller "Ingen prisliste". "Sådan regnes tallene" forklarer kolonnen med prislistens dato.

**Serveren (PR A):**

- **Import af Ciscos prisliste (Products & Services, hel liste).** Filen genkendes på titlen "Global Price List …" og overskrifterne
  (Product, Product Description, Price in USD, Service Program, Orderability, End Of Sale Date). Alle faner læses i strømme, op til
  200 MB. Grupperingsrækker springes over. Prisen læses uden dollartegn og uden afrunding ("$.95" = 0,95). Samme SKU med samme pris
  = én SKU; med forskellige priser = ingen pris (konflikt).
- **Forhåndsvisning før gem:** antal faner, varerækker, SKU'er, dubletter, konflikter, ugyldige rækker, Ciscos dato, alder og
  dækning. Intet gemmes, før der trykkes Gem. Filen sendes kun én gang. Kun én forhåndsvisning ad gangen; lukkes siden, stopper læsningen.
- **Kun SKU'er i brug gemmes** (Service SKU på servicelinjerne og produkt-SKU på udækkede enheder). Tidligere lister bevares; en ny
  liste gemmer kun ændringerne. En SKU, der først kommer til efter indlæsningen, får årsagen "indlæs prislisten igen".
- **Listepris på servicelinjerne** i Fornyelsesoverblikket og Cisco Service = SKU'ens pris × antal (USD, 12 mdr.). Ingen pris giver
  "Ikke i prislisten" med årsag (samme ord som Cisco-prisstigning). Licenslinjer får ingen listepris. Ingen tal, mål eller beløb ændres.
- **Dækning, alder og mangler:** hvor mange servicelinjer og SKU'er der har en pris, og en advarsel, når listen er over 30 dage gammel.
- **Internt Excel-udtræk** (kun administrator): SKU'er med pris, SKU'er uden pris og "Om udtrækket". Ingen kundenavne.
- **Fortrolighed:** import og udtræk kun for administratoren, spærret under "Se som …". Listeprisen ses kun med Se på
  Fornyelsesoverblik og kommer aldrig i kundeportalen, kundetilbud, KAM-pakken, Navision eller de almindelige Excel-eksporter.
- Nye tabeller `gpl_lists` og `gpl_items` (kun tilføjelse). Ingen eksisterende data ændres.

# v1.64.1 – Vælg perioden for udløb på Cisco-prisstigningen (#336, 25-11-2026)
**Udvidelse af kortet fra v1.62.2/v1.62.3.** Ejerens valg A og krav 1–7 af 25-11-2026, designspec godkendt 25-11-2026 (også ikonet på
kortet). Version v1.64.1 er godkendt af ejeren 25-11-2026.

- **Periode på kortet:** kortet "Cisco-prisstigning" på Min uge har felterne **Udløb fra** og **Udløb til** (dd-mm-åååå) og knappen
  **Vis periode** (eller Enter). Ved åbning og genindlæsning står de på i dag til samme dato seks måneder frem. Begge datoer tæller med,
  og en fra-dato før i dag tager også udløbne fornyelser med, der stadig er åbne. **Brug standardperioden** går tilbage. Perioden gælder
  også sortering, "Se alle", Mine tal / Teamets tal og "Grundlaget for <kunde>", og den huskes kun, mens siden er åben.
- **Begge datoer vises** i kortets undertekst ("(i dag + 6 måneder)" eller "(valgt periode)") og øverst i "Grundlaget for <kunde>".
- **Forkerte datoer** (tomt felt, forkert form, en dato der ikke findes, fra efter til) giver en forklaring under feltet; kortet bliver
  stående med den gyldige periode.
- **Excel-udtrækket med egen periode:** eksportvalget har fra- og til-dato ved siden af Grundlag. Det foreslår kortets periode (ellers
  standardperioden) og kan ændres for det enkelte udtræk uden at ændre kortet. Der dannes ingen fil ved forkerte datoer. Filnavnet har
  periodens datoer, og fanen "Om udtrækket" viser de datoer, filen er beregnet for.
- **Ikonet "Eksportér til Excel"** på kortet (kun administrator, ikke under "Se som …") åbner eksportvalget i et vindue med kortets
  periode og valg. Udtrækket kan stadig også hentes under Indstillinger → Data og import.
- Ingen ændring i database, import, prisliste, beregning eller rettigheder.

**Min uge i ny stil (#339, samme version).** Krav 1–6 på #339, version v1.64.1 fastlagt af Project Manager sammen med #336.

- **Dine opgaver og Kommende udløb står i den mørke top** under fanerne (blå ved jul, ellers grå). Dine opgaver kan skjules og vises
  igen under **Tilpas siden** som de øvrige kort.
- **Lys grå baggrund under toppen**, så de hvide kasser står tydeligt frem.
- **Hver kasse har et farvet hoved med ikon** efter kortets indhold: orange for kunder at tage fat i, blå for prognose og mål,
  teal for overblik, grøn for fremdrift, rød for Uden serviceansvarlig og Cisco-prisstigning, og gul for konkurrencen.
- **Søjlerne** har lyst spor og mellemrum mellem farvefelterne. Prognosen har totalen over hver søjle og markerer den nuværende måned
  med »nu«.
- **Status i kvartalet:** tallet har kortets farve, og hver chip under Kommende udløb har en farvet prik.
- **Julepynt:** sneen ligger kun på opgavekortene i toppen, ikke på de hvide kasser.
- Kun udseende: samme tal, klik, layout pr. profil og rettigheder.

# v1.64.0 – Ny stil: mørk top, kasser med farvet hoved og menuikoner (#333, 25-11-2026)
**Kun udseende.** Ejerens beslutning 24-11-2026 på #333 (Min uge C, kassehoved 1+3, menu B); hovedbeskrivelsen på #333 er
specifikationen. Version v1.64.0 er fastlagt af Project Manager efter ejerens uddelegering. Ingen tal, data, rettigheder,
felter, knapper eller handlinger er ændret. Login, kundeportalen og "Vis som kunde" er uændrede.

- **Menuen (menu B):** hvert menupunkt har en lille farvet firkant med en tegning (fx hus for Min uge, liste for
  Fornyelsesoverblik, upload for Opret tilbud). Tallene 1–2–3 ved tilbudspunkterne er væk.
- **Fælles udseende:** mørkere grå baggrund. Alle kasser er hvide med tynd kant, let skygge og runde hjørner. Kasser med et hoved
  har mørkt hoved, hvid titel, et farvet ikon og en farvestreg (orange, blå, teal, grøn, gul eller rød efter indhold).
- **Mørk top på alle sider:** titel, undertitel, faner og opgavekort står i en mørk top. De fire kort for periodens status står
  under toppen med farvet top og en fremdriftsbjælke – med de samme tal som før.
- **Min uge og EA – Min side:** toppen får sæsontemaets farve (ved jul blå 700) med hilsen, nedtælling og "Skjul pynt for mig" til
  venstre og tegningen øverst til højre. Uden tema – eller når man har skjult pynten – er toppen grå. Fanerne, knapperne og Ugens
  postmand står på én linje. Sne på opgavekortene og nissen ved opgavekort 2.
- **Fornyelsesoverblik:** Dine opgaver i toppen, filtrene i en teal kasse til venstre og listen i en blå kasse til højre.
- **Subscriptions:** filtrene i fuld bredde (teal) og aftalerne i en blå kasse. En udfoldet aftale har stadig den grønne kant.
- **Opret tilbud:** trinvisning 1–2–3 i toppen (også på Servicelinjer og Gemte tilbud), TESTVERSION-advarslen og fire kasser:
  1 · Importér (teal), 2 · Tilbudsoplysninger (teal), Valuta og kurs (orange) og 3 · Opret tilbud (grøn). Felterne er de samme –
  kurs og valuta står nu i deres egen kasse (ejerens beslutning 25-11-2026).
- Tastaturet følger den synlige rækkefølge, og fokusringen er hvid på mørk bund. Ved udskrift vises ingen mørke flader.

# v1.62.3 – "Se alle" og internt Excel-udtræk for Cisco-prisstigningen (#331, 24-11-2026)
**Udvidelse af kortet fra v1.62.2.** Ejerens beslutninger 24-11-2026 på #331 (ejerbeslutning 1–3 og fortolkning a–h). Version v1.62.3
er godkendt af ejeren 24-11-2026.

- **"Se alle" på kortet:** har kortet "Cisco-prisstigning" på Min uge flere end 5 kunder, viser knappen **Se alle (n)** hele listen i den
  valgte sortering i samme kort; **Fold sammen** viser top 5 igen. Et skift af sortering beholder den udfoldede liste. Mine tal viser
  kun egne kunder. Samme felter som kortet – ingen beløb eller priser. Klik på en kunde åbner "Grundlaget for <kunde>".
- **Internt Excel-udtræk (kun administrator):** **Eksportér (.xlsx)** ved den aktive prisfil under Indstillinger → Data og import med
  valget **Teamets tal** / **Kun mine kunder**. Fanerne Kunder (én række pr. kunde på kortets niveau, debitornumre, serviceansvarlig,
  sum nuværende og fremtidig GPL, stigning i beløb og %), Enheder (én række pr. berørt hovedlinje med instans, produkt, serienr., hel
  Service SKU, slutdato, antal, GPL før/efter pr. stk., stigning, status, markering "Udløber før ikrafttræden"/"Berørt – uden debitor",
  Price Protection og Cisco-konto) og Om udtrækket (kilder, datoer, periode, valg, antal og uvurderede linjer pr. årsag). Samme grundlag,
  periode og beregning som kortet. Ukendte værdier står som "ukendt", aldrig 0. Filnavnet indeholder ingen kundenavne.
- Serveren håndhæver, at kun administratoren kan eksportere (spærret under "Se som …"). Hændelsen `export` logges med valg og antal –
  ingen kundedata. Intet gemmes i databasen. Kortets regler, tal og sorteringer er uændrede.

# v1.62.2 – Kortet "Cisco-prisstigning" på Min uge (#329, 24-11-2026)
**Ny funktion.** Cisco hæver listepriserne på servicevarer 5. december 2026. Nyt kort på Min uge viser de fem kunder, der
rammes mest af prisstigningen blandt de åbne servicefornyelser de næste seks måneder. Ejerens beslutninger 24-11-2026 på #329:
krav, ingen beløb, fire sorteringer, grundlaget (B3), version v1.62.2 og designet. Version v1.62.2 er godkendt af ejeren 24-11-2026.

- **Prislisten:** ny kasse under Indstillinger → Data og import (kun administrator). Ciscos fil indlæses; kun fanen Services bruges
  (Service SKU, EMEA Current GPL og EMEA Future GPL – mellemrum og store/små bogstaver ignoreres). Ikrafttrædelsesdatoen skrives
  ind (står ikke i filen). Forhåndsvisning før gem: antal SKU'er, stiger, falder, uændret, ugyldige rækker og modstridende dubletter.
  En ny prisliste erstatter den aktive; tidligere lister bevares. Samme fil igen giver samme tal.
- **Grundlaget:** Ciscos Service-linjer, der tæller med, og som hverken er Booket eller Fravalgt, med slutdato fra i dag til og med
  samme dato seks måneder frem. Under EA, Fornyes via subscription og takeover er ikke med. Samme enhed og periode tælles én gang.
  Minor-linjer med egen Service SKU tæller med i procenten, men ikke som ekstra enhed. Match kun på præcis Service SKU.
  Procenten regnes på alle kundens vurderede linjer (samlet stigning ÷ samlet listepris). En enhed er berørt, når hovedlinjens
  egen pris ændres.
- **Kortet:** kunde, næste udløb (mærket "før <dato>", hvis det er før prisændringen), berørte enheder, vægtet stigning i % og
  serviceansvarlig. Fire sorteringer: Størst samlet stigning (standard), Flest berørte enheder, Højeste stigning i %, Udløber først.
  **Ingen beløb eller priser vises** – beløbet bruges kun bag kortet til den første sortering. Følger Mine tal / Teamets tal.
- **Klik på en kunde:** vinduet "Grundlaget for <kunde>" med linjerne (instans, serienummer, produkt, Service SKU, antal, slutdato,
  stigning i %, før/efter prisændringen og kendt Price Protection fra gemte Renewal-tilbud). "n linjer kunne ikke vurderes" viser
  linjerne med årsag. Tomme tilstande: "Ingen prisliste" og "Ingen kunder får en prisstigning i perioden".
- Kun visning: ingen status, regel eller tal ændres. Nye tabeller `price_lists` og `price_items` (kun tilføjelse).

# v1.62.1 – Se linjerne, før en Cisco-konto placeres på en debitor (#324, 16-11-2026)
**Rettelse i visningen.** Kundekartotekets forslag "Placér Cisco-konto … på debitor …", vinduet "Placér på …" og listen
Uden debitor viste kun et antal. Teamet kunne ikke se, hvilke linjer en placering gælder. Ejerens beslutning 16-11-2026:
en placering kan kun vurderes sikkert, når man ser de konkrete linjer. Version v1.62.1 er godkendt af ejeren 16-11-2026.

- **Linjerne:** forslaget, vinduet og listen Uden debitor viser de linjer, der får debitoren – instansnummer, serienummer,
  produkt og slutdato. Højst 20 + "og n mere". I forslaget og listen står de bag "Vis linjerne"; i vinduet står de altid.
- **"Vis de n linjer i Fornyelsesoverblikket"** viser præcis de samme n linjer. Listen afgrænses på Cisco-kontoens ID – ikke
  på navnet – med mærkerne "Cisco-konto: <ID>" og "Debitor: uden debitor". To konti med samme navn blandes ikke.
- **Grundlaget:** "6 af 9 linjer har debitor 10002." Har kontoens linjer også andre debitorer, står det med antal, fx
  "Kontoens linjer ligger også på 10003 (2).".
- **Kun visning:** reglerne for forslag og placering, Fortryd og aktivitetsloggen er uændrede. Intet gemmes, når linjerne
  vises. Takeover-linjer er stadig ikke med (#261).

# v1.62.0 – Hovedkontrakt pr. linje og forslag til Navision-kladden (#295 afsnit B, 14-11-2026)
**Ny visning.** Navisions QS-fil har fem felter om hovedkontrakten (`SP_MainContract…`). Programmet gemmer dem nu og viser,
hvilken hovedkontrakt hver linje ligger på – og foreslår, hvilken hovedkontrakt Navision-kladden skal oprettes på (krav 13 og
15–17). Version og udviklingsstart er godkendt af ejeren 13-11-2026. Bygget i to PR'er: B1 hovedkontrakten (PR #319) og
B2 forslaget (PR #320).

- **QS-importen** gemmer de fem felter pr. QS-linje. En fil uden kolonnerne virker som før, og en tom celle sletter ikke en
  gemt værdi. Står der forskellig startdato, Faktureres til eller Ændringsstatus for samme kontrakt, bruges feltet ikke – der
  gættes ikke.
- **Kolonnen Hovedkontrakt** i Fornyelsesoverblikket og QS-listen. Den er ikke med som standard, men kan vælges under
  Kolonner … (gemmes pr. profil). Der kan søges, filtreres og sorteres på den. En linje får kun hovedkontrakten fra den QS-linje,
  den er sikkert koblet til – aldrig ud fra navn eller debitornummer.
- **Kundekortet:** ＋ på en debitor viser linjerne delt op pr. hovedkontrakt, nyeste øverst og "Ingen hovedkontrakt" sidst.
  "Vis alle n i Fornyelsesoverblikket" viser præcis gruppens linjer. Søgning på et kontraktnummer finder kunden.
- **Nyeste hovedkontrakt** = Ændringsstatus "Åben", seneste startdato og ved samme startdato det højeste nummer. Udløbsdatoen
  er kun en oplysning pr. linje.
- **Forslaget på gentegningskladden:** "Opret Navision-kladden på hovedkontrakt <nr.> (nyeste)" med debitor, startdato, hvor
  linjerne ligger i dag, og knappen Kopiér. Har kladden flere debitorer, vises ét forslag pr. debitor. Linjer uden debitor får
  en gul besked med linket "Åbn Uden debitor". Linjetabellen har kolonnen Hovedkontrakt.
- **Forslaget på Renewal-tilbuddet:** under Navision-kladdenummer står den nyeste hovedkontrakt for debitoren i feltet
  Debitor nr. Intet udfyldes, og intet vises på EA-tilbud.
- **Spærret debitor** (ejerens beslutning 14-11-2026, AFL-I295-16): forslaget vises med en tydelig advarsel. Intet blokeres,
  og debitoren flyttes ikke.
- **Uændret:** status, kommentarer, bookinger, periodehistorik, regler for ansvarlig og tallene. Navision-udtrækket er byte for
  byte det samme. Forslaget er kun en hjælp – nummeret skrives selv i Navision. Overblikket bygges om én gang efter
  opdateringen, og en QS-forhåndsvisning fra før opdateringen skal laves igen.
- **Kendt begrænsning:** kun hovedkontrakter med mindst én linje i QS-filen kan blive "nyeste". Mister en linje sin
  hovedkontrakt i Navision, beholder den den gamle, indtil en ny værdi kommer.
- **Pakken:** opdateringspakken v1.62.0 indeholder alt, der er lagt sammen i `main`. Er v1.61.0 (og v1.60.0) ikke udleveret,
  når v1.62.0 pakkes, kommer de med i samme pakke.

Tests: `tests/hovedkontrakt_295_b1_test.py` · `tests/hovedkontrakt_295_b1_ui_test.py` · `tests/hovedkontrakt_295_b2_test.py` ·
`tests/hovedkontrakt_295_b2_ui_test.py` (alle nye).

# v1.61.0 – Takeover-muligheder: egen liste, og de tæller ikke (#261, 13-11-2026)
**Ny regel og visning.** Cisco viser nogle linjer som mulige overtagelser ("Potential Takeover" = Yes). Det er muligheder –
ikke Ateas egne fornyelser – og Cisco har skjult kundens nummer på dem. Ejerens beslutning 5 på #255: de tæller ikke, og det
skjulte kundenummer bruges aldrig. Designet og version og udviklingsstart er godkendt af ejeren 12-11-2026. Bygget i to
PR'er: PR A serveren (PR #312) og PR B brugerfladen (PR #317).

- **Takeover-linjer tæller ikke** – på samme måde som Do Not Renew (#258). Det gælder periodekortene og Status i kvartalet,
  Min uge (også "Uden debitor"), konkurrencen, Uden serviceansvarlig, Fornyelsesoverblikkets standardliste og kundekortets
  "Linjer" og "Åbne". Søgning finder dem stadig.
- **Egen liste:** Filtre → Mere → Kategori → "Takeover-muligheder" med antal og en forklaring øverst. Linjerne står grå med
  mærket "Takeover-mulighed" og "Tæller ikke med i tallene". "Sådan regnes tallene" har linket "Vis takeover-muligheder".
- **Det skjulte kundenummer bruges aldrig** til ansvarlig via samme Cisco-konto, til "Uden debitor" og placering af en
  Cisco-konto, til "Ret serviceansvarlig" med Cisco-konto (#229), til automatisk placering af aftaler eller i kundeportalen.
  Ansvarlig viser "Ingen ansvarlig · Ikke via Cisco-kontoen (takeover)". Står samme nummer også på en almindelig linje, bruges
  det dér som hidtil.
- **Gemte valg på sådan en konto** (en placering, en serviceansvarlig-regel eller en tildeling i kundeportalen) slettes ikke,
  men har ingen virkning og er mærket "Gælder ikke – kun takeover-linjer" eller "I bero – kontoen findes kun på takeover-linjer
  hos Cisco". Kunden ser aldrig takeover-linjer.
- **Find enhed** og **Datakontrol, kontrol 1** forklarer takeover-linjer. Advarslen i CCW-R-forhåndsvisningen bruger de samme ord.
- **Uændret:** koblingen til PMC-arket (på instansnummeret), status, kommentarer, historik og bookinger. Intet slettes.
  Overblikket bygges om én gang efter opdateringen.
- **Pakken:** opdateringspakken v1.61.0 indeholder alt, der er lagt sammen i `main`. Er v1.60.0 ikke udleveret, når v1.61.0
  pakkes, kommer v1.60.0 (og v1.59.0–v1.59.3) med i samme pakke.

Tests: `tests/takeover_261_test.py` · `tests/takeover_261_ui_test.py` (begge nye).

# v1.60.0 – Sæsontemaer: julepynt og temapakker (#275 del 1, 12-11-2026)
**Ny funktion.** Programmet kan pynte op i en periode af året – fx jul – uden en ny opdatering af programmet. Kravene,
designet og T1–T11 står på #275; version og udviklingsstart er godkendt af ejeren. Bygget i to PR'er: PR A serveren
(PR #309) og PR B brugerfladen og den medfølgende Jul (PR #313). Opdateringspakken v1.60.0 indeholder alt, der er
lagt sammen i `main` – også v1.59.0–v1.59.3.

- **Jul følger med og kommer af sig selv** fra 1-12 til og med 26-12 hvert år (ejerens beslutning 12-11-2026): et
  vinterbillede øverst på Min uge og EA – Min side med "Glædelig jul, <fornavn>" og nedtælling til juleaften, pynt øverst
  og nederst i menuen, sne på kasserne, en nisse, der kigger frem, og en nissehue på profilbilledet. Tegningerne er egne
  SVG-tegninger i Ateas farver uden tekst.
- **Pynten er kun pynt:** den læses ikke op, kan ikke få fokus, bevæger sig ikke og kommer aldrig med ved udskrift. Den
  vises aldrig på login-siden, i kundeportalen, på tilbud, i lister eller i filer. På mobil (375 px) bruges en mindre
  tegning, og menuens pynt ses kun i skuffen.
- **Hver medarbejder bestemmer selv:** "Skjul pynt for mig" i billedet eller Min profil → Sæsonpynt → "Vis sæsonpynt".
  Valget gælder kun én selv.
- **Administratoren** finder Indstillinger → System → Sæsontema: alle temaer med periode, Automatisk, status og "Lige nu",
  Forhåndsvis (kun administratoren ser temaet), Gem, "Stop <tema> nu" (kun den igangværende periode), Fjern (et uploadet
  tema markeres fjernet – intet slettes) og "Hvor vises pynten". Overlappende perioder afvises med rød kant og en besked.
- **Nye temaer som temapakke:** en .zip med billeder (kun SVG og PNG) og en beskrivelse. Programmet kontrollerer pakken og
  viser en kontrol med billederne, teksterne og resultatet, før noget gemmes. Vejledning: `TEMAPAKKER.md`.
- Hver ændring skrives i aktivitetsloggen. Temaerne ligger i databasen, overlever opdateringer og kommer med i
  sikkerhedskopien. Status, kommentarer, tal og alle andre data er uændrede.

Tests: `tests/temaer_275_test.py` · `tests/temaer_275_http_test.py` · `tests/temaer_275_ui_test.py` (alle nye).

# v1.59.3 – Kundekortet læser Navisions nye kolonner for koncernrelation og spærring (#295, 12-11-2026)
**Rettelse.** Navision-holdets nye QS-fil kalder de to kolonner `SP_KoncernRelation` og `SP_Spærret`. Programmet kendte kun
navnene `KoncernRelation` og `Spærret` og læste derfor ikke kolonnerne. Kundekortet viste ingen forslag fra Navision og intet
"Spærret i Navision". Version og start er godkendt af ejeren 12-11-2026 (v1.59.3 lægges sammen efter v1.59.2).

- **Begge navne virker:** kolonnerne genkendes både med og uden `SP_`. Står begge i filen, bruges navnet uden `SP_`.
- **Spærret læses som i Navision** (ejerens svar 12-11-2026): "Nej", en tom celle og "N/A" betyder *ikke spærret*. Alt andet,
  fx "Alle", betyder *spærret*. Før blev enhver tekst i feltet regnet som spærret.
- **Forslag om mulige dubletter** vises igen for debitorer med "Nej".
- **En QS-forhåndsvisning fra før opdateringen** afvises ved Gem med beskeden om, at den er lavet med en ældre udgave. Træk filen
  ind igen.
- **Første import af den nye fil** viser linjer med Spærret/koncernrelation som "ændret", fordi felterne nu læses for første
  gang. Status, kommentarer og ansvarlige ændres ikke af det.
- **Uændret:** hovedkontrakt-kolonnerne (`SP_MainContract…`) står fortsat som ekstra kolonner og bruges ikke – det er #295 afsnit B
  (ikke placeret endnu). En fil uden kolonnerne virker som før.

Tests: `tests/sp_kolonner_295_test.py` (ny) · regression: `tests/kundekort_295_test.py` · `tests/qs_214_test.py` · `tests/qs_253_test.py`.

# v1.59.2 – Minor-linjer vises kun ét sted ved søgning (#308, 12-11-2026)
**Fejlrettelse.** Søgte man i Fornyelsesoverblikket og foldede en hovedlinje ud med ＋, stod samme minor-linje to gange: én gang
som selvstændig række fra søgningen og én gang indrykket under hovedlinjen. Søgningens tal (antal linjer, nøgletallene øverst og
filterpanelet) talte desuden minor-linjerne med, selv om de ikke tæller selv (beslutning 14). Intet var dobbeltlagret – det var
kun visningen. Kravene er ejerens beslutning (forslag A, krav 1–6) og designspec'en på #308; designet, versionen og
udviklingsstarten er godkendt af ejeren 12-11-2026.

- **Én række pr. linje:** står hovedlinjen også i resultatet, står den fundne minor-linje kun indrykket under den, med mærket
  "Fundet ved søgningen". Hovedlinjen er så delvist udfoldet; ＋ henter de øvrige minor-linjer ("Vis alle 3 minor-linjer under …
  (1 vises)"), og － skjuler dem igen, men den fundne bliver stående.
- **Hovedlinjen er ikke i resultatet:** minor-linjen står i en gruppe sidst i listen, "Minor-linjer, hvor hovedlinjen ikke er i
  resultatet (n)", med mærket "Minor-linje under instans <nr>" og hovedlinjens serienummer. Den får ingen "x dage" eller "Udløbet"
  – datoen står med "Følger hovedlinjen".
- **＋ tilføjer kun linjer, der ikke allerede vises** – samme linje står aldrig to gange, heller ikke med "Linjer pr. side = Alle"
  eller ved sideskift (en minor-linje følger altid sin hovedlinje på samme side). Det gælder også "Vis minor-linjer" uden søgning
  på fanen Alle linjer; dér deles listen også efter hovedlinjer, og minor-linjerne nævnes særskilt ("· 4 minor-linjer vises – de
  tæller ikke med"). Dashboardet og filterpanelet uden søgning er uændrede.
- **Tallene ved søgning tæller kun hovedlinjer:** "Viser 2 linjer · søgning i alle linjer · 2 minor-linjer fundet – de tæller ikke
  med". Nøgletallene øverst og filterpanelet tæller kun hovedlinjer; ved "Vis minor-linjer" står antallet af fundne minor-linjer og
  noten "Ved søgning vises fundne minor-linjer altid".
- **Markering:** "Markér alle viste" tager rækker, der står for sig selv (hovedlinjer og gruppen sidst) – ikke indrykkede
  minor-linjer. Er en minor-linje valgt, står der "3 valgt · heraf 1 minor-linje".
- **Eksport:** ny kolonne "Hovedlinje (instansnummer)" lige efter Instansnummer – hovedlinjens instansnummer for minor-linjer, tom
  for hovedlinjer. Ellers samme rækker og rækkefølge.
- **＋/－** er større (24 × 24 px, 44 × 44 px på mobil), siger om den er åben, og ændringen læses op. Indrykkede minor-linjer læses
  op som "Minor-linje under instans <nr>.".
- **Uændret:** ingen linje slettes, og ingen fornyelsesregel, status, periode eller data ændres. Fanernes, opgavekortenes,
  periodekortenes og Min uges tal er uændrede. Minor-linjer kan fortsat findes ved søgning.

Tests: `tests/minor_search_308_test.py` (ny) · med server (tom database): `tests/minor_search_308_ui_test.py` (ny).

# v1.59.1 – Forhåndsvisning af en stor CCW-R-fil låser ikke længere programmet (#292, 11-11-2026)
**Fejlrettelse.** Forhåndsvisningen af en stor CCW-R-fil (fx teamets Services-eksport med ca. 827.000 rækker) holdt databasen
låst, mens hele filen blev læst – flere minutter. Imens fejlede alt andet, der skulle gemmes (status, kolonnevalg, login …),
med den engelske tekst "database is locked", og en forhåndsvisning, browseren havde opgivet, fortsatte på serveren. Kravene er
de 5 acceptkriterier i #292; version og udviklingsstart er godkendt af ejeren 11-11-2026.

- **Kort lås:** rækkerne gemmes i mellemlageret i små bidder (2.000 ad gangen), hver i sin egen korte skrivning. Andre, der
  gemmer imens, venter højst et øjeblik. "Annullér" rydder også i små bidder.
- **Kun én forhåndsvisning ad gangen:** starter man en ny, mens en anden er i gang (fx i en anden fane), får man beskeden "En
  anden forhåndsvisning af en CCW-R-fil er i gang (startet kl. …). Vent, til den er færdig, og prøv igen – eller annullér den
  ved at lukke den fane eller det vindue, hvor den kører. Intet er ændret." Den første fortsætter uforstyrret.
- **En opgivet forhåndsvisning stopper:** lukker man fanen, genindlæser siden eller vælger en ny fil i samme fane, stopper
  serveren den igangværende forhåndsvisning inden for et sekund, og det, den nåede at gemme i mellemlageret, fjernes. En ny fil i
  samme fane overtager uden fejlbesked.
- **Annullér og Importér kan ikke overlappe** (review): trykker man Importér, mens en forhåndsvisning annulleres, afvises importen
  ("Forhåndsvisningen er annulleret og kan ikke importeres. Intet er ændret. Træk filen ind igen."), og intet importeres – heller ikke
  hvis programmet stopper midt i en annullering. Annullér, mens importen kører, afvises med en besked, og knappen er slået fra, når
  Importér er trykket. Kommer de to helt samtidig, lykkes præcis den ene; er filen allerede importeret, svarer Annullér "Forhåndsvisningen
  findes ikke længere – den er allerede importeret eller udløbet. Intet er annulleret." (aldrig "annulleret").
- **Aldrig "database is locked":** venter en skrivning forgæves på en anden (30 sek.), får brugeren "Programmet er optaget af
  en anden handling, der gemmer i databasen (fx import af en stor fil). Intet er gemt. Vent et øjeblik, og prøv igen."
- **Uændret:** forhåndsvisningens tal, advarsler (#200, #208, #260) og selve importen (Bekræft). Ingen nye knapper eller skærme.
  Selve importen af en stor fil (Bekræft) holder fortsat låsen, mens den kører – det hører til #29.
- **Kendt begrænsning:** er en tidligere forhåndsvisning af en stor fil hverken bekræftet eller annulleret (fx fanen lukket
  bagefter), fjernes den i ét hug, når den næste starter – ca. 3 sekunder ved 800.000 rækker på testmaskinen. Andre venter så
  de sekunder, men får ingen fejl.

Tests: `tests/laast_db_292_test.py` (ny, stor kørsel: `python tests/laast_db_292_test.py 800000 --speeddb 800000`) ·
med server (tom database): `tests/laast_db_292_ui_test.py` (ny).

# v1.59.0 – Forsvundet hos Cisco: forsvundne linjer bliver i tallene, og forhåndsvisningen viser filens datointerval (#260, 10-11-2026)
**En linje, der forsvinder fra Ciscos komplette eksport uden at være Booket eller Fravalgt, falder ikke længere ud af tallene.**
Den bliver i Fornyelsesoverblikket som "Forsvundet hos Cisco – afklar", til teamet har afklaret den. Kravene er ejerens beslutning 6
(#255) og svarene 10-11-2026; designet, versionen og udviklingsstarten er godkendt af ejeren 10-11-2026.

- **Service som to filer (Active + Signed_Overdue):** før kunne den sidst importerede fil markere den førstes linjer som
  forsvundet, og en SIGNED-række kunne overskrive ACTIVE-rækken med samme kontrakt og instans. Nu husker hver import filens
  statusser. En Signed_Overdue-fil (kun SIGNED/OVERDUE) og en fil uden SIGNED/OVERDUE (fx Active) rører ikke hinandens linjer,
  uanset rækkefølgen (SIGNED og OVERDUE regnes som samme eksport, også når en udgave kun har den ene). Alle andre filer – også
  én samlet fil – virker som før.
- **Mærket:** orange "Forsvundet hos Cisco – afklar" i "Status på kunden" med "Sidst med i Ciscos eksport <dato>. Sæt Booket eller
  Fravalgt." Når linjen er Booket eller Fravalgt, står kun en grå linje "Forsvundet hos Cisco · sidst med <dato>". Kommer linjen
  igen i en eksport, forsvinder mærket af sig selv – status og kommentar er urørte. Kolonnen Cisco-status viser "sidst set <dato>".
- **Hvilke linjer:** Service og Licenser med slutdato højst 12 måneder tilbage (PYRR) og med slutdato i fremtiden (FYRR). Linjen
  tæller med den fælles regel (åben, indtil den er Booket eller Fravalgt). Ikke forsvundet: linjer, Cisco selv har fornyet (samme
  enhed i eksporten, ny kontrakt, eller ny instans efter de samme regler som Booket (Cisco) · ny instans), takeover-linjer, minor-linjer (også dem uden Service SKU) og linjer fra en
  delvis fil. Efter 12 måneder fra slutdatoen forlader linjen tallene som alle andre udløbne linjer.
- **Find dem:** Filtre → Mere → Kategori → "Forsvundet hos Cisco" (antal = listen). Historikken (🕘) har boksen "Forsvundet hos
  Cisco" med eksporten, der registrerede det. "Sådan regnes tallene" har en ny sætning.
- **CCW-R-forhåndsvisningen:** kolonnen "Slutdatoer i filen" pr. kategori og en advarsel, når Service eller Licenser ikke går 12
  måneder tilbage (31 dages tolerance) – ved en komplet fil med antallet af gemte linjer, der bliver "Forsvundet hos Cisco".
  Advarslen følger valget af Line Category. Importen standses aldrig.
- **Datakilder:** CCW-R viser alle filer, de nuværende linjer kommer fra (filnavn, importeret, antal, slutdatoer fra–til) og et
  mærke "Dækker de seneste 12 måneder" / "Går ikke 12 måneder tilbage". Alderen følger den ældste fil.
- **Ét udtryk:** "Forsvundet hos Cisco" erstatter "Ikke i seneste eksport" i Cisco-visningerne, Find enhed, Datakontrol,
  forhåndsvisningen og kvitteringen. Datakontrol kontrol 4 har et nyt link til de linjer, der skal afklares. Kun ordet er ændret dér.
- Intet slettes (kun #200's nul-linjer som før). Overblikket bygges om én gang efter opdateringen.

Tests: `tests/to_filer_260_test.py`, `tests/forsvundet_260_test.py` og `tests/forsvundet_260_ui_test.py` (nye).

# v1.58.0 – Kundekort på Navision-debitorer (#295 afsnit A, 11-11-2026)
**Kundekartoteket bygger nu på debitorerne fra Navision i stedet for Ciscos koncerner (GU).** Ét debitornummer er én kunde, og
koncernen er den øverste debitor. Krav 1–30 og E1–E9 er ejerens beslutninger 10-11-2026; designet er godkendt 10-11-2026. Udviklet i
tre dele: A1 model, import og opgradering (PR #298), A2 kundekortet (PR #300) og A3 Min uge, Fornyelsesoverblik og kladde (PR #303).

- **QS-importen træffer ingen beslutninger.** Den registrerer kun debitornavn, Look-Up Customer Name, Navisions koncernrelation og
  Spærret. Hver debitor bliver sit eget kundekort, indtil teamet samler dem.
- **Teamet samler og flytter på kortet:** Læg under, Læg sammen, Del op, Løsn, Flyt og "Læg alle n under denne koncern…" (kun
  Navisions forslag). Hver handling viser først, hvad der sker – også "n linjer får en anden ansvarlig" – og kan fortrydes. Intet
  slettes, og hver ændring står i aktivitetsloggen.
- **Forslag** kommer fra Navisions koncernrelation, samme Look-Up Customer Name og mulige dubletter. Et forslag ændrer intet, og
  "Ikke samme koncern" kan fortrydes. Ciscos konti, adresser og Party ID giver aldrig et forslag.
- **Uden debitor:** Cisco-konti og aftaler uden sikker kunde står på egen fane og placeres med ét klik.
- **Ansvarlig, noter og kontakter hører til debitoren.** Den faste serviceansvarlige (#229) gælder "Hele koncernen" eller "Kun
  debitor". Rækkefølgen for ansvarlig følger debitoren og koncernen – Ciscos GU bruges ikke.
- **Kundestruktur** i Data og import afløser Kundematch. Gamle kundekort med debitornumre omsættes automatisk én gang ved første
  opstart; intet slettes.
- **Fornyelsesoverblikket** har to nye standardkolonner efter Kunde: **Koncern** (link til kundekortet) og **Debitor** ("uden
  debitor", når linjen ingen har). "Vis fornyelser" på kortet viser præcis koncernens linjer med mærket "Koncern: …", og ＋ på en
  debitor har "Vis alle n i Fornyelsesoverblikket".
- **Min uge** samler "Kunder at tage fat i" og "Mine største åbne kunder" pr. koncern med ＋ for debitorerne og rækken "Uden
  debitor". Klik giver samme antal linjer som tallet. Uden QS-fil (ingen debitorer) vises kunderne som før (ejerens beslutning
  11-11-2026).
- **Gentegningskladden** har kolonnen Debitor, "Markér debitor…" og en boks om fakturering, når linjerne ligger på flere debitorer.
  **Renewal-tilbuddet** viser en gul advarsel under Debitor nr. og før booking. Begge er kun oplysninger – intet gemmes, intet
  blokeres, og Navision-udtrækket er uændret.
- Status, kommentarer, bookinger, periodehistorik og tal er uændrede. Afsnit B (hovedkontrakt) er ikke med.

**Efter opdateringen:** indlæs QS-filen samme dag som de andre filer. Så oprettes kundekortene, og Navisions forslag kan godkendes på
kortene.

Tests: `tests/kundekort_295_test.py`, `tests/kundekort_295_http_test.py`, `tests/kundekort_295_ui_test.py`, `tests/kundekort_295_a3_test.py`
og `tests/kundekort_295_a3_ui_test.py` (nye); testhjælperen `tests/kk_seed.py`. Afløser testene for #228, #230, #259 og #270.

# v1.57.0 – Beregning HW Support: fra Ciscos IB Assessment til EA-teamets beregningsark (#291, 10-11-2026)
**Nyt menupunkt under Cisco EA Team: "Beregning HW Support".** EA-teamet trækker Ciscos rå IB Assessment-fil ind og får straks
teamets beregningsark tilbage som Excel. Krav og regler er ejerens beslutninger 09-11-2026; designet er godkendt 09-11-2026 og
udviklingsstarten 10-11-2026.

- **Én side, ét trækfelt.** Træk filen ind, eller klik og vælg den (også med Enter/mellemrum). Ingen valg før filen. Filen
  "Beregning HW Support <dd.mm.åååå>_<IB Assessment Number>.xlsx" hentes med det samme, og "Hent filen igen" henter den igen.
- **Fanen Beregning** er teamets ark: Ciscos overskrifter i række 1 (fed, med filter) og alle linjer med uændrede værdier. Lige
  efter Extended Net Price står tre gule kolonner: **Kost pris pr måned**, **Salgspris pr. måned** og **Salgspris for perioden** –
  som rigtige Excel-formler med linjens egen rabat og periode.
- **Fanen Parameter** har cellen "Uplift (dækningsgrad) %" (starter på 10 %, kun 0–99 %). Ændres den i Excel, regnes alle linjer
  om. Fanen er mærket "Intern – indeholder kostpriser". **Ciscos originale fane** står uændret med samme navn: den nye fil bygges
  oven på Ciscos egen fil, så formler, datoer (også 1904-datosystemet), kanter, skjulte rækker og billeder bevares. Står der en
  formel i Ciscos fil, henviser Beregning til den celle i stedet for at gemme et fast tal.
- Pris 0 giver 0. En linje med anden prisenhed end Annual (eller uden prisenhed) får "kan ikke beregnes", og siden siger hvor
  mange. Kreditter trækkes ikke fra månedsprisen. Kun USD.
- Forkert fil giver en besked om hvorfor – fx manglende kolonne (med navnet, også Extended Net Price), flere faner, intet IB Assessment Number eller ingen
  linjer – og der laves ingen fil.
- Til alle med adgang til EA-team-tilbud (også kun "se"). Med i Min menu og Hjælp (?). Intet gemmes i programmet; eksporten
  skrives i aktivitetsloggen uden kundedata. EA-tilbuddets beregning og indlæsning af EA-tilbud er uændrede.
- To fælles beskedtyper (advarsel og fejl) er tilføjet til stil B, så andre sider kan bruge dem.

Tests: `tests/hwcalc_291_test.py` og `tests/hwcalc_291_ui_test.py` (nye); opdigtet testfil `testdata/ib_assessment_291.xlsx`.

# v1.56.0 – Booket (Cisco), når Cisco selv har fornyet til en ny instans (#257 del 2) (09-11-2026)
**Når Cisco selv har fornyet en licens til et nyt instansnummer, tæller den gamle linje nu som Booket (Cisco) – på samme måde som
når Cisco har en ny periode på samme instans.** Reglen er ejerens beslutning 3 (#253) og svaret 09-11-2026 (#257). Designet og
udviklingsstarten er godkendt af ejeren 09-11-2026.

- **Hvornår:** Ciscos felt "Renewed From Instance" på den nye række (eller "Renewed To Instance" på den gamle) peger på den anden
  instans, begge har samme kontrakt og samme kunde, og den nye er SIGNED og starter dagen efter den gamles slutdato.
- **Visning:** det grønne mærke Booket (Cisco) med "Ny instans · fornyet til …". Ciscos nye række står under linjen med det nye
  instansnummer og tæller ikke for sig selv. Intet skrives som status, ingen bookinglås og intet "Kræver handling".
- **Kun når det er entydigt:** peger flere rækker på samme instans, har en instans flere rækker, er afstanden en anden end én dag,
  er kontrakten eller kunden en anden, eller er rækken en takeover-række (maskeret kunde-ID), kobles intet – linjerne vises som i
  dag. Ændret SKU, serie eller antal forhindrer ikke koblingen.
- **Fravalgt vinder:** en fravalgt linje forbliver Fravalgt og viser det orange mærke "Cisco: fornyet til …" med "på en ny instans".
- **Søgning:** søgning på det nye instansnummer finder den gamle linje (også blandt flere indsatte numre). Find enhed er uændret.
- **Efter periodeskiftet** (den gamle instans er væk eller udløbet): den gamle periode gemmes under den gamle instans som Booket
  (Cisco). Den nye linje starter med tom status og kommentar og viser "↺ Tidligere (dato · instans <gammel>)". PMC-rækken for den
  gamle instans følger den nye linje via Ciscos kobling (kolonnen I PMC: "Ja · via <gammel>"); dens status og kommentar hører til
  den gamle periode. Servicetilstand følger PMC-koblingen som i dag (#207).
- **Historik (🕘):** boksen "Fornyelse hos Cisco" forklarer koblingen før og efter skiftet.
- Status i kvartalet tæller hver fornyelse én gang. Datakontrol er uændret. Overblikket bygges om én gang efter opdateringen
  (intet slettes). Forslag med bekræftelse (del 3) er ikke med i denne version.

# v1.55.3 – Do Not Renew: linjer, der fornyes via EA eller en subscription, tæller ikke (#258) · kobling på instans + serviceniveau (#257 del 1) (09-11-2026)
**Linjer, som Cisco selv har markeret "Do Not Renew", fordi de fornyes på anden vis, tæller ikke længere som åbne fornyelser.**
Reglerne er ejerens beslutning 4 (#255) og tillægget om L0SPT (08-11-2026). Designet er godkendt 08-11-2026 og
udviklingsstarten 09-11-2026.

- **Flyttet til en EA:** står der "Do Not Renew" og EA i Ciscos "Reason for ineligibility" (fx CXEA-TOV), er linjen **Under EA**
  – samme kategori som de øvrige EA-linjer, og den er med i "Vis linjer under EA".
- **Fornyes via subscription:** står der "Do Not Renew – SBP … Sub…", eller er det en L0SPT-række med Related Subscription ID, får
  linjen mærket **"Fornyes via subscription Sub…"**. Aftalen tælles i Subscriptions som før.
- **Separat hardwarekontrakt på samme enhed tæller som før.** L0SPT uden Related Subscription ID er uændret. Kun Ciscos egen tekst
  bruges – "Do Not Renew" alene giver ingen ændring.
- Tallene følger overalt: Status i kvartalet, Fornyelsesoverblikkets kort og faner, Min uge (også Kunder at tage fat i og Uden
  serviceansvarlig), konkurrencen og Kundekartoteket.
- **Søgning finder linjerne stadig** – også på Sub-ID'et. Rækken er grå, har mærket og grunden ("Cisco: …" / "EA-data: …") og
  teksten "Tæller ikke med i tallene". En besked over listen forklarer det, når søgningen viser sådanne linjer. Mærkerne står i
  kolonnerne **Mærker** og **Statuskategori** (vælg dem under Kolonner …). Mere → Kategori har "Fornyes via subscription".
- **"Vis aftalen"** ved mærket åbner Subscriptions med søgning på Sub-ID'et (kun for dem, der må se Subscriptions). Find enhed
  viser de samme mærker og forklaringer.
- Status, kommentarer, historik og bookinger er uændrede. Overblikket bygges om én gang efter opdateringen (intet slettes).

**Kobling på instans + serviceniveau (#257 del 1):** en række i PMC-arket eller QS-filen hører nu til den rigtige Cisco-linje,
også når samme enhed har to kontrakter med hvert sit serviceniveau (fx SNTP + SSSNP eller L0SPT + hardwareservice). Reglen er
ejerens beslutning 08-11-2026 og ligger i del 1 efter beslutningen 09-11-2026.

- Rækken kobles til den Cisco-linje med samme instansnummer **og** samme serviceniveau. Er der flere, bruges slutdatoen.
- Er der stadig flere eller ingen, gælder den hidtidige regel uændret – programmet gætter ikke. PMC-arket følger så
  instansnummeret som før, og Datakontrol 3 viser det. I QS-listen er linjen "Kræver afklaring" med en forklaring.
- Uden serviceniveau i rækken gælder den hidtidige regel (instans, ellers serie). #207 og tommarkørerne (#252) er uændrede.
- Status, kommentar, ansvarlig, værdi og Servicetilstand fra PMC-rækken står dermed kun på sin egen linje – ikke også på den
  anden kontrakt. Datakontrol 3 bliver mindre. En QS-linje kobles kun til netop sin Cisco-linje.
- Overblikket bygges om én gang efter opdateringen (intet slettes). En QS-forhåndsvisning fra før opdateringen skal laves igen.

**Booket (Cisco) på ny kontrakt og sikkert periodeskift (#257 del 1):** en fornyelse, som Cisco har lagt på en ny kontrakt, bliver
nu genkendt, og status og kommentar flytter ikke længere til "↺ Tidligere", før den gamle periode faktisk er slut. Reglerne er
ejerens beslutning 2 (#255) med præciseringerne 09-11-2026.

- **Ny kontrakt:** har Cisco en SIGNED-række for samme enhed på en ny kontrakt, der starter 1–30 dage efter slutdatoen, tæller
  linjen som **Booket (Cisco)** – præcis som på samme kontrakt. Hjælpeteksten siger "Ny kontrakt · fornyet til …", og Ciscos række
  under linjen viser den nye kontrakts nummer. Intet skrives som status, og der kommer ingen bookinglås.
- **Kun når det er entydigt:** har enheden flere samtidige kontrakter, parres kun den med samme serviceniveau. Er det stadig ikke
  entydigt (eller peger flere rækker på samme linje), parres intet, og linjerne vises som i dag (Datakontrol 1).
- **Sikkert periodeskift:** status og kommentar flyttes kun til periodehistorikken, når den gamle række er væk fra Ciscos eksport
  eller parret med den nye. En anden række for samme enhed med en senere slutdato er ikke nok – heller ikke ved genimport af
  samme fil.
- **Genskabelse:** linjer, hvor status eller kommentar for tidligt blev flyttet til "↺ Tidligere", får dem tilbage – kun i tomme
  felter (status og kommentar hver for sig). En ny værdi bliver stående. Intet slettes; historikken bevares, og hver genskabelse
  står i aktivitetsloggen. "↺ Tidligere" viser ikke en post for samme periode som linjens nuværende.
- Status i kvartalet tæller hver fornyelse én gang.

# v1.55.2 – QS-filen: Architecture-opdelinger med samme Architecture flere gange (#253, 08-11-2026)
**Rækker i QS-filen, der fordeler én enhed på flere Architecture-rækker, bliver nu lagt sammen til én QS-linje – også når
samme Architecture står flere gange, og når OTRR Adjusted Renewed er forskellig.**
Reglen er ejerens beslutning 08-11-2026 (#253), og versionen er godkendt samme dag (#255).

- En gruppe (samme enhed og samme [D Item End Date]) er en Architecture-opdeling, når kun Architecture, Quantity,
  [Adjusted Opportunity] og OTRR Adjusted Renewed er forskellige. Samme Architecture må stå flere gange (fx 0,55 + 0,36 +
  0,08 + 0,01 med én Architecture to gange, eller 0,65 + 0,35).
- Quantity og [Adjusted Opportunity] er summen som før. **OTRR Adjusted Renewed lægges ikke sammen:** den samlede linje får
  ingen værdi, og hver delrække beholder sin egen. Delrækkerne viser den i QS-forhåndsvisningen og under "Vis delrækker" i
  QS-listen.
- Er et andet felt forskelligt (fx Line Cancelled, Status, Debitor Nummer eller Servicetilstand), er gruppen stadig en konflikt
  og gemmes ikke. Tom Architecture og tal, der ikke kan læses, giver også stadig en konflikt. At Quantity giver 1, bruges
  fortsat ikke som kontrol. Årsagen "Architecture X står N gange" findes ikke længere.
- **Genimport:** indlæs samme QS-fil igen efter opdateringen. De gemte linjer er uændrede, og de tidligere konfliktgrupper
  kommer med som nye samlede linjer. En forhåndsvisning lavet før opdateringen kan ikke gemmes – indlæs filen igen.
- Databasen får en ny kolonne til delrækkernes OTRR (kun tilføjelse – intet slettes eller ændres). Match mod Cisco og
  PMC-arket er uændrede.

# v1.55.1 – "Ingen svar fra kunden" = Fravalgt, valuta i KAM-pakken, Kundematch med "Alle" og slutkunder i koncernen (#234, #265, #270 og #272, 08-11-2026)
**Fire rettelser: "Ingen svar fra kunden" tæller som Fravalgt (#234), KAM-pakken viser den rigtige valuta (#265), Kundematch med
"Alle" viser hver debitor præcis én gang (#270), og et CCW-R-tilbud kan tage alle slutkunder i koncernen med (#272).**
Versionsplacering og udviklingsstart er godkendt af ejeren (04-11, 07-11 og 08-11-2026). #234 er lagt sammen med PR #279, #265
med PR #280, #270 med PR #281 og #272 med PR #273.

**"Ingen svar fra kunden" tæller som Fravalgt (#234):**
- Statussen tæller nu som **Fravalgt** og som færdigbehandlet (før: I gang). Den bliver i grundlaget, så Booket % og
  Færdigbehandlet % bliver retvisende. Formlen er uændret.
- Det gælder straks for eksisterende linjer og tidligere perioder. Ingen skal registrere noget igen. Statusteksten, kommentarer og
  historik er uændrede.
- Fravalgt vinder over Booket (Cisco): en linje med statussen og en SIGNED-række for næste periode tæller som Fravalgt og får
  konfliktmærket.
- Statussen står nu også sidst blandt fravalgsårsagerne ("Annullér booking…" og sammenholdet med CCWR-eksporten). Et tilbud med en
  tilvalgt linje med statussen kan ikke bookes, før statussen er rettet – som for de andre Fravalgt-statusser.

**KAM-pakkens valuta (#265):**
- De tre PMC-kolonner i KAM-pakkens Excel (Overblik → EA-typer i koncernen, Udløbskalender, Data og EA-typefanerne) viser valutaen
  fra "Valuta for PMC-priser" (normalt USD) i stedet for "kr." – som Min uge efter v1.53.1. "Ikke bekræftet" giver beløbet uden
  valuta.
- Beløbene omregnes ikke og er stadig rigtige tal i Excel. Faner, kolonner, forbehold og e-mailteksten er uændrede.

**Kundematch med "Alle" (#270):**
- Med Linjer pr. side = Alle og flere end 1.000 debitorer begyndte listen midt i, når den blev hentet igen (faneskift til Data og
  import, efter en afgørelse, efter en QS-import og ved "Prøv igen"). De første debitorer manglede, og andre stod to gange. Nu
  starter listen altid fra første debitor.
- Kun visningen er rettet. Matchregler, gemte afgørelser og kundekort er uændrede.

**Slutkunder ved import af en CCW-R-tilbudsfil (#272):**
- Har alle linjer i filen samme koncern (End Customer GU), og er der mindst to slutkunder, står **"Alle slutkunder i koncernen
  <GU-navn> (N linjer)"** øverst i valglisten. Så kommer alle linjer med, og hver linje beholder sin egen slutkunde. Kundefeltet
  foreslås med GU-navnet, og Price Protection bliver den tidligste dato i filen.
- Hvert navn i valglisten viser antal linjer, fx "TESTKUNDE ALFA A/S (2 linjer)" – de linjer, der kommer med ved det valg.
- Har filen flere koncerner, eller mangler koncernen på en linje, gælder reglen fra v1.11.7 uændret (ét navn ad gangen).
- Beregning, gem, PDF/Excel/Navision, booking og kobling er uændrede. Tilbud fra gentegningskladde er uændrede.

- **Ved opdateringen:** Fornyelsesoverblikket bygges om én gang, første gang det bruges (regelversion v13, #234). Det kan tage
  lidt længere tid end normalt. Ingen tabeller eller kolonner tilføjes, og intet slettes.
- **Uændret:** import af CCW-R, PMC-arket og QS, status- og kommentartekster, bookinger, periodehistorik, rettigheder og
  eksporternes øvrige indhold.

Tests: `tests/ingen_svar_234_test.py`, `tests/kam_valuta_265_test.py`, `tests/kundematch_alle_270_ui_test.py`,
`tests/slutkunder_272_test.py` og `tests/slutkunder_272_ui_test.py` (nye).

# v1.55.0 – QS: samlede Architecture-linjer, delrækker og kundekortets navn (#253, #254 og #259, 07-11-2026)
**QS-filens opdelte rækker bliver til én samlet linje (#253 + #254), og kundekortet viser Look-Up Customer Name fra QS (#259).**
Versionsplanen er godkendt af ejeren 07-11-2026 (#255). #253 + #254 er lagt sammen med PR #268 og PR #276, #259 med PR #277.

**Samme enhed og slutdato i flere rækker (#254 og #253 PR 1):**
- Rækker med samme enhed og slutdato deles i tre slags: en **ens gentagelse** tælles som én linje (som før). En
  **Architecture-opdeling** (kun Architecture, Quantity og [Adjusted Opportunity] er forskellige) bliver til **én samlet QS-linje**
  med summen af Quantity og [Adjusted Opportunity] – regnet præcist, så 0,55 + 0,36 + 0,08 + 0,01 = 1,00. Alt andet er en
  **konflikt**, som ikke gemmes (som før).
- Forhåndsvisningen viser både rækker og grupper og et kort for hver gruppe med rækkenumrene i Excel, årsagen og kun de felter,
  der er forskellige – 25 ad gangen med "Vis 25 grupper mere".
- Et meget stort tal eller et tal med for mange decimaler gør kun sin egen gruppe til en konflikt. Resten af filen behandles.
- De oprindelige delrækker gemmes uændret (kun tilføjelse).

**QS-listen (#253 PR 2):**
- En samlet linje har mærket "Samlet af N delrækker" og "Vis delrækker" med rækkerne fra den seneste import og "Sum på QS-linjen".
- Quantity og Adjusted Opportunity viser "sum af N". Architecture viser "Opdelt på N" (i filteret "Opdelt på flere"). Ny
  tilvalgskolonne Delrækker.
- Teksten for en anden fornyelsesperiode hedder nu "Tidligere fornyelse (PYRR)" / "Senere fornyelse".

**Kundekortets navn (#259):**
- Kundekortet viser hoveddebitorens **Look-Up Customer Name** fra QS, når feltet er udfyldt. Ellers Debitor Navn som før.
- Debitor Navn gemmes som alias "Debitor Navn (QS)". Look-Up Customer Name er kun et visningsnavn: det bruges ikke i Kundematchs
  forslag, i reglen om ansvarlig på tværs af Cisco-konti (#228) eller i koncernens navnekobling.
- Et nyt navn ved en senere QS-import ændrer kun visningsnavnet og logges i aktivitetsloggen. Kortets kontakter, noter, koblinger
  og regler for serviceansvarlig (#229) røres ikke. Står der flere forskellige navne for samme debitor i filen, ændres intet.
- QS-forhåndsvisningen viser "Kundekort, der får nyt visningsnavn".

- **Anbefaling ved første rigtige QS-import efter opdateringen:** kontrollér forhåndsvisningen før Gem – især gruppen "Samme
  enhed og slutdato i flere rækker" (konflikterne) og tallet "Kundekort, der får nyt visningsnavn". En forhåndsvisning lavet før
  opdateringen kan ikke gemmes; lav den igen.
- **Uændret:** matchningen mod Cisco, nøgletallene i QS-listen, status, kommentarer, bookinger, periodehistorik, rettigheder og
  eksport. Ny tabel `qs_line_parts` og ny kolonne `cust_debitors.lookup_name` tilføjes ved opstart – intet slettes.

Tests: `tests/qs_253_test.py`, `tests/qs_253_ui_test.py`, `tests/kundekort_259_test.py` og `tests/kundekort_259_ui_test.py`
(nye). `tests/qs_214_test.py` og `tests/kundematch_230_test.py` er tilpasset.

# v1.53.1 – Tomme felter i QS og PMC ("-" og "N/A") og små rettelser (#252 og #256, 06-11-2026)
**"-", "--", "–" og "N/A" betyder nu et tomt felt i QS-filen og PMC-arket (#252), og Min uge viser den rigtige valuta i stedet
for "kr." (#256).** Version og udviklingsstart er godkendt af ejeren 06-11-2026 (#255). #252 er lagt sammen med PR #263 og #256
med PR #264.

**Tomme felter i QS-filen og PMC-arket (#252):**
- "-", "--", "–" og "N/A" (uanset store/små bogstaver og mellemrum) betyder et tomt felt i alle felter i QS-filen og PMC-arket –
  også i værdier, der allerede er gemt. Intet i databasen slettes eller omskrives.
- "-" i en dato giver ikke længere datofejl, så QS-linjerne kan matches sikkert.
- "-" i Tilbuds nr. giver ikke længere "Tilbud sendt" (I gang). Linjerne står nu som det, de faktisk er.
- "-" i Debitor Nummer bliver ikke længere til én fælles, falsk debitor. Linjerne vises i stedet efter navn i Kundematch til
  afklaring, så der kan komme flere punkter dér. Intet kobles automatisk på navn.
- Et tomt felt sletter aldrig en gemt værdi – det gælder også markørerne. Ægte ugyldige datoer giver stadig fejl. CCW-R-filerne er
  ikke omfattet.
- Første gang efter opdateringen bygges Fornyelsesoverblikket om én gang.
- Bemærk: er der allerede gemt et kundekort med debitornummeret "-" fra en tidligere QS-import, fjernes det ikke automatisk.

**Små rettelser (#256):**
- Min uge (Kritisk, Haster, Kommende udløb, Kunder at tage fat i, prognose og kvartalsmål) og PMC-arkets dashboard viser valutaen
  fra "Valuta for PMC-priser" (USD, DKK – eller ingen valuta ved "Ikke bekræftet") i stedet for "kr.". Beløbene er de samme.
- Kritisk-kortet skriver "Åbne linjer …" i stedet for "Åbne PMC-linjer …".
- Aktivitetsloggen skriver det rigtige antal rækker ved import af Subscriptions-filen.
- Subscriptions-overblikket viser den seneste import (dato, antal, kilde og filnavn), og kvitteringen efter en import bliver stående.
- Flere serviceansvarlige siger "Kontrollen kræver kundekort fra QS", når der endnu ingen kundekort er.

- **Uændret:** status, kommentarer, bookinger, periodehistorik, rettigheder og eksport. Ingen nye tabeller. Ny programfil
  `blanks.py` kommer med i opdateringen. KAM-pakkens Excel skriver stadig "kr." – det rettes i en senere version (#265).

Tests: `tests/tommarkoer_252_test.py`, `tests/smaa_256_test.py` og `tests/smaa_256_ui_test.py` (nye).
`tests/home_178_ui_test.py`, `tests/home_b1_ui_test.py` og `tests/fun_222_ui_test.py` forventer nu "USD" i stedet for "kr.".

# v1.53.0 – Serviceansvarlig: kunder med flere ansvarlige og linjer uden ansvarlig (#235 og #244, 05-11-2026)
**To nye steder at finde og rette serviceansvarlig: kassen "Flere serviceansvarlige" under Data og import (#235) og kortet
"Uden serviceansvarlig" på Min uge (#244).** Krav, design, version og udviklingsstart er godkendt af ejeren 04-11-2026.
#244 er lagt sammen med PR #250 og #235 med PR #249 (ejerens merge-godkendelse 05-11-2026). Begge retter med det samme
vindue som i Fornyelsesoverblikket (#229).

**Flere serviceansvarlige (#235)** – Indstillinger → Data og import, lige under Kundematch:
- Viser de kunder, hvor Service- og Licenslinjerne har **mindst to forskellige navngivne** serviceansvarlige. Alle kundens
  aktuelle linjer tæller med, også minor-linjer, licenser og udløb mere end 12 måneder fremme. Subscriptions og
  periodehistorik er ikke med.
- Linjer **uden ansvarlig** tæller ikke som en ekstra ansvarlig, men vises i en grå brik for sig.
- Samme kunde = samme kundekort (debitornummer, godkendt alias eller sikker kobling af Cisco-kontoen). Konti, der ikke er
  koblet sikkert, er ikke med. Navnelighed alene kobler aldrig.
- **Ret serviceansvarlig …** åbner vinduet fra #229 for hele kunden. Efter gem forsvinder kunden fra listen, og tallet tælles
  ned. **Vis i Fornyelsesoverblik** viser kundens linjer.
- Ses af alle med Se på Fornyelsesoverblik; rettelse kræver Se og rette. Kun aflæsning – listen ændrer intet selv.

**Uden serviceansvarlig (#244)** – nyt kort på Min uge, umiddelbart efter Kvartalets fremdrift:
- Tæller Service og Licenser (pr. linje) og Subscriptions (pr. aftale), hvor der ikke er fundet nogen serviceansvarlig.
- "Medtag udløbne" kan slås til og fra. Poster uden dato står altid med og vises for sig.
- Hvert tal åbner listen med præcis de poster, tallet bygger på. Rettes ansvarlig, forsvinder posten.
- Samme tal under Mine og Teamets tal. Kilder, man ikke har adgang til, vises ikke. Ingen automatisk tildeling.

**Rettet undervejs:** Cisco-visningerne kunne ved første åbning fra Datakontrol vise alle linjer, selv om Datakontrol-mærket stod
der. Nu vises altid kun kontrollens linjer.

- **Uændret:** status, kommentarer, bookinger, periodehistorik, import, eksport og rettighedsregler. Ingen nye tabeller.

Tests: `tests/flere_ansvarlige_235_test.py`, `tests/flere_ansvarlige_235_ui_test.py`, `tests/noowner_244_test.py` og
`tests/noowner_244_ui_test.py` (nye). `tests/datakontrol_208_ui_test.py` har et nyt trin (5b) for første åbning fra Datakontrol.

# v1.52.0 – Ret serviceansvarlig for hele kunden i Fornyelsesoverblikket (#229, 04-11-2026)
**Serviceansvarlig kan nu rettes direkte i Fornyelsesoverblikket, og valget gælder hele kunden – også nye linjer ved senere
import.** Krav (beslutning 7 og 8) og version er godkendt af ejeren 03-11-2026; designspec, valg A og udviklingsstart
04-11-2026. Funktionen er lagt sammen med PR #247.

- **Knappen Ret** står i Ansvarlig-cellen (**Vælg**, når der ingen ansvarlig er). Under navnet står kilden, fx "sat manuelt".
- **Vinduet "Serviceansvarlig for kunden"** viser kunden med debitornummer og antal Cisco-konti, hvem der står på linjerne nu,
  og præcis hvad der ændres pr. Cisco-konto, før man gemmer – også linjer, der ikke vises i listen lige nu.
- **Valget er en regel for kunden:** det gælder alle kundens Service- og Licenslinjer på alle Cisco-konti (også minor-linjer)
  og nye linjer ved senere import. Det går forud for PMC-arket, QS og de automatiske regler, og en import overskriver det aldrig.
- **Usikkert kundematch:** kan programmet ikke se sikkert, hvilken kunde Cisco-kontoen hører til, ændres kun den ene konto
  ("Gem for kontoen"). Konti med et lignende navn ændres aldrig. Kobles kontoen senere til et kundekort, kan kontoens valg ses
  og fjernes fra kundens vindue.
- **"Brug automatisk ansvarlig …"** fjerner kundens manuelle valg efter en bekræftelse med "Forventet bagefter".
- **Står personen allerede på alle linjer,** er Gem grå, og der gemmes intet (godkendt af ejeren 04-11-2026).
- **Har en anden rettet kunden imens,** gemmes intet, og vinduet viser den nye situation.
- **Rettigheder:** alle med "Se og rette" på Fornyelsesoverblikket – ikke kun administrator. Under "Se som …" vises ingen knap.
  Hver rettelse og fjernelse står i aktivitetsloggen med tidligere og ny ansvarlig og antal linjer.
- **Afstemning** tæller linjer med "Sat manuelt for kunden" særskilt.
- **Uændret:** status, kommentarer, bookinger, periodehistorik, PMC-arkets og QS' egne data og Subscriptions.
- **Database:** ny tabel `owner_rules` (kun tilføjelse – ændrede og fjernede valg bevares som historik) og tre nye beregnede
  kolonner i overblikket. Første gang efter opdateringen bygges Fornyelsesoverblikket om én gang.

Tests: `tests/serviceansvarlig_229_test.py` og `tests/serviceansvarlig_229_ui_test.py` (nye). `tests/kundematch_230_test.py`
ser bort fra den nye beregnede kolonne for kundekortet.

# v1.51.1 – Kundeklik fra Min uge: synlig kunde og periode (#241, 04-11-2026)
**Klikker man på en kunde i "Kunder at tage fat i · Fornyelser" på Min uge, står alt, der afgrænser listen, nu synligt i
Fornyelsesoverblikket – og perioden kan ændres uden at miste kunden.** Krav, version, designspec og udviklingsstart er
godkendt af ejeren 04-11-2026. Funktionen er lagt sammen med PR #243. Udgives samlet med v1.51.0 i én pakke (ejerens
beslutning 04-11-2026).

- **Landingen viser de samme linjer som tallet i kassen**, men med tre synlige filtre: kundemærket **Kunde: <navn> ✕**
  (samme mærke som ved klik på et firmanavn, #213), **Udløb = "Udløbet eller inden 90 dage"** og **Status** = de statusser,
  der var valgt i kassen. Den skjulte afgrænsning og teksten "(Nulstil for at fjerne)" er væk.
- **Ny værdi under Udløb:** "Udløbet eller inden 90 dage" (udløb til og med i dag + 90 dage, også alle udløbne linjer) –
  samme grænse som kassen på Min uge. Den står altid i listen med sit antal og kan også vælges manuelt.
- **Periode og status er adskilt:** "Alle", "Næste 12 mdr." eller "Senere end 12 mdr." under Udløb gælder kun perioden,
  kunden bliver, og status ændres aldrig. Bookede og fravalgte linjer kommer med, når man slår dem til under Status.
- **✕ på kundemærket** fjerner kun kunden. **Nulstil** fjerner alt som før.
- **Antal-linjen** viser perioden (når Udløb ikke er "Alle") og "fra Min uge", så længe kunden fra Min uge er valgt.
- **Uændret:** tallene på Min uge og i Fornyelsesoverblikket, fanernes regler (linjer senere end 12 mdr. ses som før i "Alle
  linjer"), Subscriptions-kassen, den gamle PMC-tilstand og landingerne fra tallene på Min uge (#222). Ingen ændring af
  database, import, eksport eller rettigheder.

Tests: `tests/kundeklik_241_test.py` og `tests/kundeklik_241_ui_test.py` (nye). `tests/home_178_ui_test.py` og
`tests/home_222_del1_ui_test.py` læser nu kunden i antal-linjen i stedet for under tabellen.

# v1.51.0 – Ansvarlig på tværs af Cisco-konti for samme kunde (#228, 04-11-2026)
**Mangler en linje en ansvarlig, kigger programmet nu også på kundens andre Cisco-konti. Konti med flere debitornumre
afklares i Kundematch.** Krav (beslutning 5, 6 og 6b) og version er godkendt af ejeren 03-11-2026, udviklingsstart
04-11-2026. Funktionen er lagt sammen med PR #240. Udgives samlet med v1.51.1 i én pakke (ejerens beslutning 04-11-2026).

- **Ny rækkefølge for ansvarlig:** PMC-arket → QS → samme Cisco-konto → **samme kunde (andre Cisco-konti)** → samme
  koncern → Kundekartotek → tilbud. Kilden vises som "Samme kunde (andre Cisco-konti)" (godkendt af ejeren 04-11-2026).
- **"Samme kunde"** kun når programmet er sikkert: kontoens linjer er sikkert koblet til QS-linjer med et debitornummer på
  et kundekort, eller kontonavnet er præcis et af kortets navne (Debitor Navn eller alias). Navne, der bare ligner
  hinanden, giver aldrig en kobling. Usikre tilfælde giver ingen kobling.
- **Hvem bliver ansvarlig:** den person, der står på flest linjer for kunden på tværs af konti. Står det lige, vinder
  personen på linjen med den nyeste startdato. Står det stadig lige, eller mangler en startdato, vælges ingen ansvarlig via
  "samme kunde" eller "samme koncern" (godkendt af ejeren 04-11-2026). En ansvarlig sat på kundekortet i Kundekartoteket
  og tilbuddets ansvarlige gælder fortsat som før; findes ingen af dem, står ansvarlig tom til manuel afklaring. Kun linjer
  uden ansvarlig udfyldes; en eksisterende ansvarlig overskrives aldrig.
- **Konto med flere debitornumre** står som én række i Kundematch med årsagen "Cisco-konto med flere debitornumre". Den
  afgøres med "✓ Knyt til <kunde>" eller "Lad stå"; afgørelsen ændrer hverken debitornumre eller aliaser. Kommer der et
  nyt debitornummer på kontoen, skal den afklares igen.
- **Efter en QS-import** bygges Fornyelsesoverblikket straks igen, så Kundematch passer. Er overblikket ældre end den
  seneste import, viser Kundematch en note med "Åbn Fornyelsesoverblikket".
- **Afstemning** viser tallet for "Samme kunde (andre Cisco-konti)".
- **Database:** ingen nye tabeller. Intet gemmes om ansvarlig; det beregnes, når overblikket bygges. Afgørelser for konti
  gemmes i den eksisterende `cust_match_decisions` (kun tilføjelse).

Tests: `tests/ansvarlig_228_test.py` og `tests/ansvarlig_228_ui_test.py` (nye).

# v1.50.0 – Kundematch: debitornummer og -navn fra QS som kundekort og aliaser (#230, 03-11-2026)
**Debitor Navn fra QS bliver kundens hovednavn i Kundekartoteket. Andre kendte navne ligger som aliaser. Debitorer, som
programmet ikke kan placere sikkert, samles i den nye sektion Kundematch under Data og import.** Krav, versionsplan,
designspec og udviklingsstart er godkendt af ejeren 03-11-2026. Funktionen er lagt sammen med PR #237. Selvstændig
version efter v1.49.0 (ejerens beslutning 04-11-2026); v1.49.0 indeholder ikke Kundematch.

- **Ved hver QS-import:** et kendt debitornummer kobles automatisk. Et helt nyt nummer uden en kunde, det kunne ligne,
  får automatisk et nyt kundekort med Debitor Navn som hovednavn. Får et kendt nummer et nyt navn, bliver det nye navn
  hovednavn, og det gamle bliver alias (skiftet står i aktivitetsloggen). Kontakter, noter og koblinger bliver på kortet.
- **Kundematch (Indstillinger → Data og import, under Datakontrol):** én række pr. debitor – ikke pr. QS-linje – med
  årsagen: Ligner en kunde · Ligner flere kunder · Nummer på en anden kunde · Forskellige navne på samme nummer · Mangler
  debitornummer. Knyt til, Vælg kunde… (dialog med søgning), Opret som ny kunde, Behold, Ikke samme kunde, Lad stå og
  Fortryd. En afgørelse gælder alle QS-linjer for debitoren og genbruges ved næste import. Et afvist forslag kommer ikke igen.
  Intet sammenlægges eller flyttes uden en afgørelse. Navnelighed giver kun forslag.
- **QS-forhåndsvisningen** har gruppen "Kunder (debitornummer)" med tal (kendte, nye kundekort, nyt hovednavn, kræver
  afklaring). Importen standses aldrig. Efter gemning linker statuslinjen til Kundematch.
- **Kundekortet** viser hovednavn fra QS, debitornumre (det første er hoveddebitor; "Brug som hovednavn" skifter), aliaser
  med kilde, et automatisk navneskift i 30 dage og antal debitorer i Kundematch, der ligner kunden. Kundelisten finder også
  debitornummer, og øverst står antallet, der kræver afklaring.
- **Rettigheder:** alle med Se på Kundekartotek kan se Kundematch (fanen Data og import vises derfor også for dem –
  importfelterne er uændret kun for administratorer). Afgørelser kræver Koncernstruktur (se og rette); serveren tjekker
  ved hver afgørelse.
- **Uændret:** QS-linjer kobles stadig kun til Ciscos linjer på instans- og serienummer – aldrig på kundenavn eller
  debitornummer. Status, kommentarer, booking, Fornyelsesoverblikkets tal og eksport er uændrede.
- **Database:** nye tabeller `cust_debitors`, `cust_name_aliases`, `cust_match_decisions` og `kundematch_meta` (kun
  tilføjelse – fjernede koblinger markeres med tid og person, intet slettes). Køen gemmes ikke; den regnes ud af dataene.

Tests: `tests/kundematch_230_test.py` og `tests/kundematch_230_ui_test.py` (nye).

# v1.49.0 – Snart fredag: valgfrit kort med ugedagen på Min uge og EA – Min side (#227, 03-11-2026)
**Et lille, humoristisk og valgfrit kort, der kun viser ugedagen: et ølglas på et kontorbord, der fyldes fra mandag til
fredag, og en lukket bærbar med sedlen "Out of office" i weekenden.** Selvstændig version efter v1.48.0. Design, krav,
version og udviklingsstart er godkendt af ejeren 03-11-2026.

- **Skjult som standard:** kortet hedder **Snart fredag** og er skjult hos alle – også hos dem, der allerede har tilpasset
  deres side. Det slås til under **Tilpas siden → Skjulte kort → Vis** på Min uge og på EA – Min side, hver for sig, og kan
  flyttes og skjules som de andre kort. Det får ikke mærket "Nyt" og ingen besked. Gendan standard skjuler det igen.
- **Dag for dag:** mandag tomt glas · tirsdag lidt i glasset · onsdag halvt · torsdag næsten fuldt · fredag fuldt med skum og
  "Så er det fredag!" · lørdag og søndag "Out of office". Dagen står altid som tekst ved siden af billedet.
- **Skift ved midnat** efter dansk tid – også når siden står åben, når man vender tilbage til fanen og ved sommer-/vintertid.
- **Billedet** er tegnet (ingen fotos) med Atea-farver. Håndskriften i billedet bruger skrifttypen Caveat, som ligger med
  programmet sammen med sin licens (OFL); al øvrig tekst er Inter. Intet hentes fra nettet.
- **Tilgængelighed:** billedet har en kort beskrivelse til skærmlæsere, ingen oplæsning ved dagsskift, ingen klik eller
  fokus. Kontrast mindst 4,5:1 for tekst og 3:1 for billedets omrids. Ved smal skærm (375 px) fuld bredde.
- **Uændret:** tal, øvrige kort, klik, statusvalg og adgang. Ingen nye tabeller; kun kortvalget gemmes på profilen som før.

Tests: `tests/home_227_test.py` og `tests/home_227_ui_test.py` (nye); `tests/home_186_test.py`, `tests/home_186_ui_test.py`
og `tests/home_222_del4_test.py` er tilpasset det nye, skjulte kort.

# v1.48.0 – Min uge med nye kort, Linjer pr. side og ny konkurrence (#222 del 1–4, 03-11-2026)
**Samlet version af #222 del 1–4. Fokus er linjer og procent – ikke beløb.** Version og indhold er godkendt af ejeren
02-11-2026; versionsklargøring og testpakke til ejerens egen afprøvning 03-11-2026. Kurven "Fremdrift gennem kvartalet"
(kort 4, E2) er **ikke** med.

- **Vis alle kunder (del 1):** "Kunder at tage fat i · Fornyelser" viser stadig højst 12 kunder. Ved flere står knappen
  **Vis alle kunder** nederst til højre; den folder kassen ud på siden og skifter til **Fold sammen**. "Viser x af y kunder"
  følger det, der vises. Filtre, rækkefølge og kundeklik er uændrede.
- **Prognosen (del 1):** "Prognose · fornyelser pr. udløbsmåned" starter med **Antal linjer**. Værdi kan stadig vælges.
- **Linjer pr. side (del 2):** alle lister med sideskift har valget **Linjer pr. side** (100 · 500 · 1.000 · Alle) over og
  under listen. Standard er 100. Valget huskes pr. bruger og liste. "Alle" henter linjerne i bidder, og antallet står altid.
  "Markér alle" markerer kun de viste linjer.
- **Konkurrencen (del 3):** rangeres efter **Booket %**, hvor Fravalgt tæller med i grundlaget – samme procent som "Status i
  kvartalet". Kortet er lille som standard (**Vis hele konkurrencen**), og der vises ingen beløb. Klik på et navn viser
  "Grundlaget for <navn>" med de linjer og aftaler, procenten bygger på.
- **Tre nye kort på Min uge (del 4):** **Kvartalets fremdrift**, **Hvad mangler jeg?** og **Mine største åbne kunder**.
  Tryk på et tal eller en procent åbner listen bag tallet med mærket "Fra Min uge" og knapperne Alle · Booket · Åbne ·
  Fravalgt. Kortene kan flyttes og skjules i **Tilpas siden**. "Mine største åbne kunder" står i fuld bredde, indtil
  kurven findes (ejerens beslutning 03-11-2026).
- **Uændret:** statusser, kommentarer, booking, import, eksport og rettigheder. Kun konkurrencens procent er ændret efter
  ejerens beslutning. Ingen nye tabeller i databasen.

Tests: `tests/home_222_del1_test.py`, `tests/home_222_del1_ui_test.py`, `tests/pagesize_222_test.py`,
`tests/pagesize_222_ui_test.py`, `tests/fun_222_test.py`, `tests/fun_222_ui_test.py`, `tests/home_222_del4_test.py`,
`tests/home_222_del4_ui_test.py` (alle nye).

# v1.47.0 – Kundeportal trin 1: "Log ind i kundeportal" som intern forhåndsvisning (#219, 02-11-2026)
**Ny knap "Log ind i kundeportal" i kundekartotekets fane Kundeportal. En medarbejder kan se, hvordan login-siden og
Overblikket i den kommende kundeportal "Atea Cisco-overblik" vil se ud for kunden – med de data, der ligger i programmet.**
Krav og udviklingsstart er godkendt af ejeren 02-11-2026 (versionsnummer v1.47.0 samme dag). Det er kun en intern
forhåndsvisning i det lokale program: intet rigtigt kundelogin, ingen adgangskode, ingen hosting og ingen kundeadgang.

- **Eneste indgang:** knappen i fanen Kundeportal (pr. koncern/GU). Kræver ret til kundeportalen (se eller rette).
- **Login-siden (tavle A1):** hvidt kort med logo-pladsholder, E-mail, Adgangskode og Log ind. Adgangskoden kontrolleres
  ikke, gemmes ikke, sendes ikke til serveren og logges ikke. Log ind åbner Overblikket som den fiktive bruger
  "Kundeadministrator (forhåndsvisning)". Ingen kundebruger og ingen tildelinger oprettes.
- **Hvilke konti:** alle nuværende Cisco-konti, der i Ciscos seneste data kun ligger under den valgte GU. Konti under flere
  GU'er er ikke med. Det er en undtagelse, der kun gælder denne forhåndsvisning – en rigtig kundebruger ser stadig kun de
  konti, en medarbejder har tildelt. Serveren afgør kontolisten; kontovalget "Viser n konti" kan kun indsnævre den.
  Koncernen vælges kun ved Log ind (som også kræver adgang til kundekartoteket); derefter bruger serveren kun den valgte
  koncern, selv om en anden sendes med.
- **Overblikket (tavle E1):** Kræver din opmærksomhed (udløber inden 30 dage, udløbet de seneste 90 dage, mangler
  serviceoplysninger – med "Vis linjerne"), fem nøgletal og én samlet liste med fanerne Alle, Collaboration, Network,
  Security, EA, Subscriptions og Øvrige, søgning, Status, Udløb og sortering efter serviceperioden.
- **Opdeling:** har linjen et Subscription Number, står den under Subscriptions; ellers står Ciscos licenslinjer under
  Licenser og Ciscos servicelinjer under Enheder og service (også hardware med serie- og instansnummer).
- **Ingen priser** og ingen interne oplysninger (DG, kostpris, PMC/QS, interne statusser) – heller ikke i serverens svar.
  Mangler en værdi hos Cisco, står der "Ikke oplyst".
- **Båndet øverst** siger "Forhåndsvisning – ikke rigtigt kundelogin" med Luk tilbage til kundekartoteket. Handlingen står i
  aktivitetsloggen (medarbejder, GU og tidspunkt).
- **Endnu ikke med:** egne sider for Enheder og service, Subscriptions, Licenser og EA-aftaler (vises som "senere" i menuen),
  Excel-eksport, delte tilbud og administration.
- Tests: `tests/portal_219_test.py` og `tests/portal_219_ui_test.py` (opdigtede data).

# v1.46.0 – Datakontrol: se, hvor dataene ser mærkelige ud (#208, 01-11-2026)
**Ny kasse Datakontrol øverst i Indstillinger → Data og import. Den viser, hvor Ciscos eksport og PMC-arket ser mærkelige ud,
og et klik åbner de konkrete linjer i den almindelige visning. Siden ændrer intet.** Krav, version og designspec (placering A)
er godkendt af ejeren 01-11-2026. Ingen ændring af databasen, importreglerne, status, kommentarer, bookinger eller tal.

- **Fem kontroller** med antal og en kort forklaring ("Hvad betyder det?" og "Hvad gør jeg?"):
  1. samme instans flere gange i Ciscos seneste eksport (fx RMA eller en ren dublet),
  2. gammelt og nyt instansnummer på samme serienummer (fx en licens midt i en fornyelse),
  3. én PMC-række koblet til flere Cisco-linjer,
  4. linjer "Ikke i seneste eksport" og PMC-rækker "Kun i PMC",
  6. den seneste komplette import var en lille fil: kunder, der helt mangler i den, er nu markeret "Ikke i seneste eksport"
     (også linjer, der sidst blev set i en ældre import). Partielle importer ændrer ikke fundet; det står, til en ny komplet
     import markerer linjer.
  Kontrol 5 (subscriptions, hvor kilderne er uenige) kommer i en senere version.
- **Tallet er altid antallet i listen.** Et klik åbner Cisco Service, Cisco Licenser, Cisco Subscriptions, PMC-arket eller
  Fornyelsesoverblikket afgrænset til kontrollens linjer, med mærket "Datakontrol: …" (✕ fjerner kun afgrænsningen) og
  "‹ Tilbage til Datakontrol". Afgrænsningen huskes ikke, når man går til et andet menupunkt.
- **Samme regler som resten af programmet:** en fornyet linje (ACTIVE + SIGNED for næste periode, #204) er ikke en dublet, og
  PMC-koblingen er den samme som i overblikket (#207). Minor-linjer er ikke med i kontrol 1 og 2.
- **Adgang:** fanen Data og import vises nu også for alle med Se-adgang til Fornyelsesoverblik eller Subscriptions – uden
  administrator kun med Datakontrollen. Importen er uændret kun for administratorer. Hver bruger ser kun kontroller og tal fra
  de moduler, de har adgang til (også under "Se som …").
- **CCW-R-forhåndsvisningen advarer** om kontrol 1 og 6, før man importerer – med de samme tal, som Datakontrollen viser
  bagefter. Advarslerne følger valget af Line Category og standser ikke importen.
- Hastighed ved 800.000 Cisco-linjer (opdigtede): første beregning ca. 10 sek., derefter husket indtil næste import; de
  afgrænsede lister ca. 0,2–1,1 sek.

# v1.46.0 – Klik på firmanavn i Fornyelsesoverblikket (#213, 01-11-2026)
**Klik på et firmanavn i Fornyelsesoverblikket, og listen viser kun det firmas linjer – uden at de øvrige filtre forsvinder.**
Ønsket, versionen og designspec'en (med tillæg 1) er godkendt af ejeren 01-11-2026. Del af v1.46.0 sammen med Datakontrol
(#208, PR #212). Ingen ændring af database, import, eksport eller rettigheder.

- **Præcist firma:** klikket sætter kolonnefilteret Kunde til præcis det viste navn – det samme som at vælge navnet i
  Kunde-overskriftens menu. "TESTKUNDE ALFA A/S" viser ikke "TESTKUNDE ALFA ApS", og produkttekst rammes ikke.
- **Navnet ser ud som i PMC-arket:** almindelig tekst, understreget ved mus over, med værktøjstip "Vis kun linjer for <navn>".
  Med tastaturet er navnet en knap med tydelig fokusramme (Enter/mellemrum).
- **Det bevares:** fane, opgavekort, periode/kvartal, filterpanelet, søgning, sortering, andre kolonnefiltre, kolonnevalg og
  "Fra Min uge". Listen går til side 1, og markeringen nulstilles (ingen skjulte valgte linjer).
- **Fjern kun firmaet:** ✕ på mærket "Kunde: <navn>" fjerner kun firmafilteret. "✕ Fjern filtre" og "Nulstil" virker som før.
  Antal-linjen siger "kun <navn>". Giver kombinationen ingen linjer: "Ingen linjer for <navn> passer til de øvrige filtre."
  med knappen **Fjern firmafilteret**.
- **Resten af rækken er uændret:** ＋ (minor-linjer), afkrydsning og tilbuds-/kladdelinks virker som før.
- **Tidligere perioder** (de skrivebeskyttede rækker øverst i et periodevindue) følger nu også kolonnefilteret Kunde.
  Periodekortenes tal er uændrede.
- Smal skærm (375 px): navn, ＋ og mærkets ✕ er mindst 44 px høje; siden ruller ikke vandret.

# v1.46.0 – QS-liste under Fornyelsesoverblik (#214, 01-11-2026)
**Nyt menupunkt QS-liste under Fornyelsesoverblik (efter Cisco Licenser). Listen viser linjerne fra QS-filen og om hver linje er
koblet sikkert til Ciscos data – med samme betjening som de andre kildelister. Siden ændrer intet.** Krav (valg A), version,
designspec og udviklingsstart er godkendt af ejeren 01-11-2026. Indgår i v1.46.0 sammen med Datakontrol (#208).

- **Matchtilstand** på hver linje med mærke og en kort forklaring: *Sikkert matchet* · *Kun i QS* · *Kræver afklaring* ·
  *Uenig med PMC* (Servicetilstand). Samme matchregler som før – aldrig kobling på kundenavn, debitornummer eller produkt
  alene. Linjer, der ikke er sikkert matchet, tæller fortsat ikke i Fornyelsesoverblikkets tal (ejerens valg A).
- **Fælles listefunktioner:** søgning, Matchtilstand, Slutdato, kolonnefiltre, sortering, aktive filtermærker, Nulstil, antal og
  sideskift (50 ad gangen, alt beregnet på serveren). Kolonner … gemmes pr. profil; 11 standardkolonner, alle QS-felter kan
  vælges til i grupper. Debitor Nummer vises, søges, filtreres og sorteres som tekst (indledende nuller bevares).
- **Klik på kundenavnet** viser kun det firmas QS-linjer (QS-listens eget filter – springer ikke til Fornyelsesoverblikket).
  **Find enheden** søger instans- eller serienummeret i toplinjens Find enhed.
- **Én QS-liste:** den lille QS-liste under Indstillinger → Data og import er erstattet af fire links med antal (Uenig med PMC ·
  Kræver afklaring · Kun i QS · Sikkert matchet), som åbner QS-listen med Matchtilstand valgt, og knappen Åbn QS-listen.
- **Adgang:** kræver Se på Fornyelsesoverblik (liste, filterværdier, antal og kolonnevalg). Min menu kan skjule punktet.
- **Skriver aldrig:** listen læser databasen skrivebeskyttet og opdaterer ikke selv Fornyelsesoverblikket. Er overblikket ikke
  opdateret efter den seneste CCW-R-import, står der en note med knappen *Åbn Fornyelsesoverblikket*.
- Hastighed med opdigtede data: 50.000 QS-linjer ca. 1,5 sek. første gang (derefter husket indtil næste import), 300.000 linjer
  (programmets loft) ca. 9 sek. første gang; søgning, filtre og sortering derefter under 0,2 sek. Fornyelsesoverblikket henter
  intet ekstra.

# v1.45.0 – Booket (Cisco): fornyelser, som Cisco allerede viser (#204, 01-11-2026)
**Når Ciscos eksport har en ny periode med status SIGNED på samme kontrakt og instans, tæller linjen automatisk som Booket –
vist som "Booket (Cisco)". Ingen medarbejder skal bekræfte.** Krav 1–8, versionen og designspec'en er godkendt af ejeren
01-11-2026. Kræver ny ombygning af overblikket (sker selv ved første start).

- **Match:** Ciscos SIGNED-række skal have samme kontrakt og instans som linjens nuværende periode og starte 1–30 dage efter
  den nuværende slutdato. Fornyelse under et nyt kontraktnummer eller på en ny instans findes ikke automatisk – så gælder
  forslaget "Kræver handling" som før.
- **Én linje i tallene:** hovedlinjen viser mærket **Booket (Cisco)** med "Fornyet til <dato> – ses i Ciscos eksport" og
  tæller én gang som Booket i overblikket, på Min side, i periodekortene og i konkurrencen. Kategorien hedder blot Booket.
- **Ciscos SIGNED-række** står altid lige under hovedlinjen, indrykket og grå ("Ny periode hos Cisco … · SIGNED · tæller ikke
  for sig selv"). Den kan ikke vælges eller rettes og tæller ikke i nogen tal – heller ikke i næste periodes kvartal.
- **Status på kunden overskrives ikke.** Booket (Cisco) er afledt (som "Tilbud sendt") og giver ingen bookinglås og intet
  "Kræver handling". Vælger man selv Booket, forsvinder "(Cisco)".
- **Fravalgt vinder:** er linjen sat til Fravalgt (eller Servicetilstand = Fravalgt), forbliver den Fravalgt med det orange
  mærke "Cisco: fornyet til <dato>" og teksten "Linjen er Fravalgt, men Cisco har en ny periode …".
- **Booket via tilbud eller manuel Booket** ændres ikke; kun SIGNED-rækken vises under linjen.
- **Periodeskift:** når Cisco viser den nye periode som den nuværende, gemmes den gamle periode i periodehistorikken som
  Booket (Cisco) "fra Ciscos eksport" (kun tilføjelse; periodens kommentar bevares) – også når den nye periode selv
  allerede har en SIGNED-række for endnu en periode. Kvartalet viser fortsat linjen som Booket
  – én gang. Den nye periode er åben (Ikke behandlet).
- **Forsvinder SIGNED-rækken** før periodeskiftet (fx hvis Cisco annullerer ordren), forsvinder Booket (Cisco) igen – intet
  var skrevet.
- Booket (Cisco) er ikke bookingomsætning. Ciscos egne visninger (Cisco Service/Licenser) viser fortsat begge rækker.

# v1.44.2 – Samlet testpakke: PMC-koblingen og minor-linjer uden Service SKU (#210, #207, #200, 01-11-2026)
**Samler de seneste rettelser i én opdatering til ejerens afprøvning.** Versionen og testpakken er godkendt af ejeren
01-11-2026. Ingen nye funktioner og ingen ændrede regler ud over dem, der allerede er godkendt i #200 og #207.

- **PMC-koblingen (#207, PR #209):** en Cisco-linje finder sin række i PMC-arket på instansnummeret. Serienummeret bruges
  kun, når PMC-rækken ikke har et instansnummer, eller når rækkens instansnummer ikke længere findes i Ciscos seneste
  Service-/Licens-eksport. Dermed "låner" en ny linje ikke en anden linjes status og kommentar, så længe begge findes hos
  Cisco. En fornyet licens (nyt instansnummer, samme PAK) finder stadig sin række, når det gamle nummer er væk.
- En status eller kommentar, du har sat på den nye linje, bevares. Når linjen senere finder PMC-rækken, følger din
  rettelse med over på rækken.
- Gælder både Fornyelsesoverblikket og Servicetilstand (E).
- **Indeholder også v1.44.1 (#200, PR #202):** minor-linjer uden Service SKU indlæses ikke fra Cisco Services (se noten
  nedenfor).
- Databasen ændres ikke ved opdateringen, og `renewals.db` overskrives ikke.

Tests: `tests/pmc_link_207_test.py` (fra PR #209); hele suiten `ci` er kørt på den samlede kode.

# v1.44.1 – Minor-linjer uden Service SKU frasorteres i Cisco Services (#200, 01-11-2026)
**Ciscos "nul-linjer" fylder ikke længere i programmet.** Kravene og sikkerhedsreglerne er besluttet af ejeren 31-10-2026.

- Ved upload af Services-eksporten fra CCW-R indlæses en linje ikke, når den er **Minor** og ikke har nogen **Service SKU**.
  Det gælder også, når linjen har et kontraktnummer eller et serviceniveau.
- Den slags linjer, som allerede ligger i programmet under Service, slettes ved næste Services-upload (også en upload for
  én kunde).
- **Forhåndsvisningen** viser antallet, før noget gemmes: hvor mange i filen der frasorteres, og hvor mange gemte der
  slettes. Tallet følger det valgte filter (Line Category). Intet ændres, før du trykker Bekræft.
- Programmet tager en **sikkerhedskopi** af databasen, før der slettes noget. Kan den ikke laves, stopper importen.
- Linjer, som en bruger har lavet noget på, slettes **aldrig**: status eller kommentar (i programmet eller i et PMC-ark),
  en tidligere periode, en gentegningskladde, et tilbud eller en booking. Forhåndsvisningen viser dem særskilt med årsag.
- Aktivitetsloggen får én hændelse med antallene (frasorteret, slettet, beholdt) – uden kundedata.
- **Uændret:** Licenser (Term Software), Subscriptions og Udækkede enheder. Hovedlinjer og minor-linjer med Service SKU
  indlæses som før.
- **Bemærk:** Under hovedenheden (＋ i Fornyelsesoverblikket) og i koblingsrapporten vises og tælles nu kun minor-linjer med
  en Service SKU.

Tests: `tests/minor_sku_200_test.py` og `tests/minor_sku_200_ui_test.py` (nye); `tests/minor_rules_test.py` er tilpasset.

# v1.44.0 – Debitornummer fra QS-filen gemmes (#185, 31-10-2026)
**Nyere QS-filer har kolonnen "Debitor Nummer". Programmet læser og gemmer nu nummeret på hver QS-linje.** Krav,
udviklingsstart og versionen er godkendt af ejeren 31-10-2026.

- Kolonnen **Debitor Nummer** genkendes på overskriften (ikke på placeringen) og gemmes som et særskilt QS-felt. Den står
  ikke længere under "Ukendte kolonner bliver ikke læst".
- Nummeret bruges **ikke** til at koble linjer eller kunder. Matchningen er den samme som før (instansnummer, ellers
  serienummer + produkt, og samme fornyelse). **Debitor Navn** læses som før.
- Gamle QS-filer uden kolonnen kan stadig importeres; forhåndsvisningen viser blot "Debitor Nummer" som manglende kolonne.
- En tom celle eller en fil uden kolonnen sletter aldrig et gemt nummer. Et ændret nummer gemmes i QS-historikken.
- Databasen får en ny kolonne ved første start. Intet slettes, og gamle QS-linjer beholder deres værdier.
- Ingen ændring i brugerfladen, eksport, status, kommentarer, bookinger eller rettigheder.

# v1.43.0 – Min side efter eget ønske og bedre tilbudsliste (#186, #187, 31-10-2026)
**Hver medarbejder kan selv ordne kortene på Min side, og tilbudslisten kan nu sorteres, filtreres og vise de kolonner, man
selv vælger.** Krav, designspecs, versionen og udviklingsstart er godkendt af ejeren 31-10-2026. Bygget i PR #197 (#186) og
PR B (#187) og leveres samlet. Kræver v1.42.0 (#54) først.

**Min side – Tilpas siden (#186)**
- Knappen **Tilpas siden** på Min uge og EA – Min side: flyt kortene (træk i håndtaget, pile eller tastatur), skjul dem og
  vis dem igen under **Skjulte kort**. Ugens postmand har fast plads, men kan skjules.
- **Færdig** gemmer, **Annullér** fortryder, **Gendan standard** giver den oprindelige side. Forlader man siden midt i en
  ændring, spørger programmet først.
- Layoutet gemmes på din profil og gælder kun dig. Nye kort lægges nederst med mærket **Nyt**.
- Kun visning: tal, klik, statusvalg og adgang er de samme. Kort, man ikke har adgang til, vises aldrig.
- Knappen "Vis konkurrence og dagens joke" er udgået.

**Tilbudslisten (#187)**
- **Sortering:** klik på en kolonneoverskrift og vælg op eller ned (fx Listepris eller Slutdato). "Fjern sortering" giver
  tilbuddets egen rækkefølge igen.
- **Kolonnefiltre:** samme menu som i Cisco-visningerne – vælg værdier eller søg ("indeholder"). Søgefeltet er bevaret.
  Valgene **"Alle servicetyper"** og **"Alle linjer / Kun aktive / Kun fravalgte"** er erstattet af filtrene på kolonnerne
  **Valgt service / Navision** og **Status**. Aktive filtre står som mærker over tabellen; **Nulstil filtre og sortering**
  fjerner dem.
- **Kolonner …:** vælg selv, hvilke kolonner der vises. Valget gemmes på din profil og gælder alle tilbud. **Rabat %** er
  skjult som standard; en linje med kunderabat viser da mærket **"Rabat 12 %"** i DG-feltet. Gendan standard findes i menuen.
- **Viser x af y linjer** og "n linjer skjult af filter" står over tabellen. Tabellens overskrifter står fast ved rulning.
- **Valgte linjer:** afkrydsningen i ✓-overskriften markerer alle viste linjer. Valget bevares, når filteret ændres.
  Handlingerne (Anvend service, Anvend DG, Anvend rabat, **Fravælg valgte**, Gendan valgte) står i en grøn bjælke, når mindst
  én linje er valgt, og rammer **kun de valgte linjer, der vises**. Er nogle valgte linjer skjult af filteret, står det i
  bjælken, før man trykker – de skjulte ændres ikke.
- **Rettelser i en sorteret eller filtreret liste:** linjen bliver stående, så den ikke flytter sig, mens man arbejder.
  **Sortér igen** ordner listen på ny.
- Søgning, filtre og sortering nulstilles, når tilbuddet lukkes (nyt tilbud, andet tilbud, ny import). Kolonnevalget bevares.
- **Kun visning:** beregninger, priser, valuta, rabat, DG, totaler, Gem/Opdater/Gem som ny version, forhåndsvisning, PDF,
  Excel og Navision omfatter altid alle linjer og er uændrede. Kolonnevalget kommer aldrig med i kundetilbuddet.

Tests: `tests/home_186_test.py`, `tests/home_186_ui_test.py`, `tests/quote_187_test.py` og `tests/quote_187_ui_test.py` (nye)
og de eksisterende tilbudstests (`tests/list_discount_test.py` slår nu Rabat % til under Kolonner …).

# v1.41.0 – Hele programmet i stil B (#190, 31-10-2026)
**Programmet har fået et samlet, roligt udseende: mørk menu til venstre, hvid toplinje og de samme byggeklodser på alle
sider.** Designspec og tillæg 1 er godkendt af ejeren 30-10-2026, version og udviklingsstart 30–31-10-2026. Bygget i PR #193
(ramme og byggeklodser) og PR B (tilbudssiderne og Indstillinger). Intet ændrer, hvad en side eller knap gør.

- **Menuen:** mørk, med Atea- og Cisco-logo øverst. Samme punkter, kategorier og rækkefølge som før. Min menu og
  Gentegningskladder virker som før. Ikonerne er fjernet; underteksten står, når musen holdes over, og under sidens overskrift.
  Indstillinger og versionen står nederst.
- **Toplinjen:** Find enhed, klokken, **Hjælp (?)** (ny kort vejledning med de vigtigste områder), Se som … (kun
  administrator), navn og Log ud.
- **Smal skærm (fx telefon):** menuen ligger bag knappen **Menu** og åbner fra venstre. Navn, Se som … og Log ud står nederst
  i menuen. Søgeikonet åbner Find enhed.
- **Knapper:** de fleste er hvide. Kun hovedhandlinger som Gem, Opret og Bekræft er grønne; farlige handlinger som Annullér
  booking er røde. Deaktiverede knapper er grå.
- **Tilbudssiderne:** "Renewal tilbud · Trin 1 af 3" står over overskriften, trinnene står i hver sin kasse, og
  TESTVERSION-beskeden står øverst på tilbudssiderne (ikke længere nederst på alle sider).
- **Indstillinger:** fanerne er understregede, og afsnittene står i hvide kasser.
- **Tastatur:** "Gå til indhold" er første tryk på Tab. Fokus er tydeligt også i den mørke menu.
- Uændret: data, tal, kolonner, filtre, rettigheder, statusregler, import, eksport og arbejdsgange.

Tests: `tests/stilb_190_ui_test.py` (ny) og de eksisterende brugerfladetests (tilpasset menuen som skuffe på smal skærm).

# v1.40.0 – Lokal login (#183, 30-10-2026)
**Programmet kræver nu login med initialer og adgangskode, før man kan se eller ændre data.** Ejerens krav på #183. Version,
design B og reglerne er godkendt af ejeren 30-10-2026. Bygget i PR #191 (server) og PR B (skærmene) og leveres samlet.

- **Første start efter opdateringen:** findes der ingen login, vælger man sig selv blandt teamets medarbejdere (eller opretter
  sig) og vælger sin adgangskode. Man bliver administrator. Der findes ingen standardadgangskode.
- **De andre i teamet:** administratoren trykker "Opret login" under Indstillinger → Brugere og adgang. Programmet viser en
  startkode én gang. Giv den personligt eller i en direkte Teams-besked. Den udløber om 7 dage, og ved første login vælger
  brugeren sin egen adgangskode.
- **Adgangskoder:** mindst 15 tegn (højst 128). En sætning på flere ord er fin, og man må indsætte fra et adgangskodeprogram.
  Koderne gemmes aldrig i klar tekst. Efter 5 forkerte forsøg skal man vente, først 1 minut og op til 15 minutter.
- **Log ud:** knappen Log ud står i toplinjen. Man logges selv ud efter 1 time uden brug (med advarsel 2 minutter før) og
  senest efter 8 timer. Genstart af programmet betyder, at man skal logge ind igen.
- **Skift adgangskode:** under Indstillinger → Min profil. Man bliver logget ud alle andre steder.
- **"Se som …" (kun administrator):** administratoren kan se programmet, som en kollega ser det. Det er kun visning, så intet
  kan ændres, mens det er aktivt, men eksport er tilladt. "Tilbage til mig" står i det blå bånd øverst.
- **Profilskifteren (testsimulering) er fjernet.** Hvem man er, afgøres nu af login.
- **Glemt adgangskode:** bed en administrator om en ny startkode. Har den eneste administrator glemt sin, køres
  `python tools/nulstil_admin.py <initialer>` på selve pc'en. Det kræver adgang til pc'ens filer.
- **Bemærk:** login beskytter ikke selve databasefilen, backups eller eksporterede filer mod en person, der kan læse pc'ens
  filer. Det kræver diskkryptering (BitLocker/FileVault).

# v1.39.12 – Hurtigere Cisco-visninger (#175, 30-10-2026)
**Cisco Service, Cisco Licenser og Cisco Subscriptions åbner, filtrerer og bladrer langt hurtigere – også med teamets
mængde data.** Del 2 af #173 er godkendt af ejeren 29-10-2026 og lagt sammen i PR #179 efter uafhængigt review og genreview.
Versionsnummeret v1.39.12 er besluttet af ejeren 30-10-2026, fordi v1.39.11 allerede er leveret som testpakke.

- **Hurtigere visninger:** at åbne siden, bladre, bruge kolonnefiltrene og deres værdier, Kunde-filteret og Kundekartotekets
  Cisco-faner går hurtigere. Med 800.000 opdigtede linjer tog den samlede måling 314 s mod 848 s før. Kunde-filteret ved
  første åbning tog 0,9 s mod 52,5 s før.
- **Samme resultater:** antal, filterværdier, sortering, søgning og sider er de samme som før. Linjer med helt ens
  sorteringsværdier står nu altid i samme rækkefølge, også ved sideskift.
- **Ekstra Cisco-kolonner:** listen over kolonner, der kun findes i Ciscos fil, beregnes i baggrunden ved opstart og efter
  import. Siden venter ikke på den, men henter selv igen, når listen er klar. Et gemt kolonnevalg bevares imens.
- **Første opstart efter opdateringen** bygger en ny genvej (et indeks) i databasen én gang. Med 880.000 linjer tog det ca.
  10 sekunder i testen, og det kan tage længere på en ældre pc. Databasen bliver ca. 0,4 GB større ved den mængde.
- **Import af Cisco-filer:** en stor import tager længere tid end før, fordi genvejen bygges med. 200.000 linjer tog 86 s
  mod 39 s før. Selve importens data og regler er uændrede.
- **Kendte grænser:** søgning tager stadig 4–7 s og sortering 2–3 s ved 800.000 linjer. Kolonner, der kun findes i Ciscos
  fil, kan stadig kun vises og ikke filtreres eller sorteres.
- **Indeholder også v1.39.11:** Min side med statusvalg og Subscriptions-kassen (#178, PR #180). Desuden er to tests gjort
  stabile: den faste kolonneoverskrift (PR #181) og datoerne omkring kvartalsskift (PR #188).
- Ingen ændring af data, eksport eller rettigheder. Opdateringen bevarer `renewals.db`. Fælles ZIP til Windows og Mac.

Tests: `tests/ccwr_index_175_test.py` og `tests/ccwr_speed_test.py` (begge i suiten `ci`).

# v1.39.11 – Min side: statusfiltre og Subscriptions (29-10-2026)
**En opdateringspakke til installationer, der allerede kørte v1.39.10.** Den er leveret som testpakke 29-10-2026. Dens
versions-PR (#182) er ikke lagt sammen; v1.39.12 indeholder det samme indhold.

- **Min side – Kunder at tage fat i (#178, PR #180):** to kasser til Fornyelser og Subscriptions. Vælg Ikke behandlet,
  I gang eller begge, uafhængigt i hver kasse. Begge er valgt fra start. Der vises åbne fornyelser, som er udløbet eller
  udløber inden for 90 dage. Subscriptions tælles én gang pr. aftale. Klik på en kunde åbner overblikket med samme kunde,
  statusvalg og datogrænse. Mærkerne viser antal Ikke behandlet / I gang; udløbne vises orange.
- Indeholdt også de rene Cisco-visninger fra v1.39.10 og testrettelsen fra PR #181. Hastighedsrettelsen (PR #179) var
  ikke med.

# v1.39.10 – Rene Cisco-visninger og alle Cisco-kolonner i kolonnevalget (#174, 29-10-2026)
**Cisco Service, Cisco Licenser og Cisco Subscriptions viser nu Ciscos data præcis som i CCW-R-eksporten – også linjer, teamet
har fravalgt.** Krav, design og udvikling er godkendt af ejeren 29-10-2026 (#174, Del 1 af #173). Lagt sammen i PR #176 efter
uafhængigt review og genreview. Versionsplaceringen v1.39.10 er godkendt af ejeren 29-10-2026.

- **Kun Ciscos data:** kolonnerne PMC og Navision, vælgeren "Skjul fravalgte i Navision" og kortet "Fravalgt i Navision
  (skjult)" er fjernet. Linjer, der er fravalgt i PMC-arket, vises nu i de tre Cisco-visninger og i Kundekartotekets faner
  Service og Licenser. Hjælpeteksten øverst siger det og har et link til Fornyelsesoverblikket (Subscriptions-overblikket).
- **Alle Cisco-kolonner i Kolonner …:** alle CCW-R-kolonner kan vælges til, også dem, der kun står i Ciscos fil. Menuen har
  et søgefelt (dansk navn og Ciscos navn) og grupper som Kunde og partner, Produkt, Kontrakt og ordre, Datoer og Pris.
  Standard er en kort liste med Start og Slut i alle tre visninger (ejerens beslutning). Valget huskes på profilen som før;
  et gammelt valg med PMC eller Navision giver ingen fejl. De ekstra kolonner, der kun står i Ciscos fil, kan vises, men
  endnu ikke filtreres eller sorteres (det kommer med hastighedsopgaven #175).
- **Find enhed:** et fravalg i PMC-arket vises som det røde mærke **Fravalgt via PMC**. Det skjuler og filtrerer intet.
- **Ny import:** kommer der nye Cisco-kolonner med en ny fil, bevares søgning, filtre og sortering i den åbne visning.
- Uændret: Fornyelsesoverblikket, booking, tilbud, gentegningskladder, periodestatus, Min side, KAM og EA bruger fortsat
  PMC-arkets fravalg som før. Ingen ændring af database, import eller eksport. Opdateringen bevarer `renewals.db`.

Tests: `tests/cisco_174_test.py` og `tests/cols_174_ui_test.py` (begge i suiten `ci`).

# v1.39.9 – Gentegningskladder i menuen, kolonnevalg på fem sider og Min menu (#166, #165, #167, 29-10-2026)
**Tre ændringer i venstremenuen og i tabellerne. Versionen er godkendt samlet af ejeren 28-10-2026.** Alle tre er lagt sammen
(PR #168, #169 og #170) efter uafhængigt review. v1.39.9 indeholder også v1.39.7 og v1.39.8 herunder, fordi deres
versions-PR'er (#160 og #163) ikke er lagt sammen, mens funktionerne ligger i `main`.

- **Gentegningskladder er flyttet (#166):** menupunktet står nu under **Renewal Tilbud**, lige efter Gemte tilbud, med 🧺 og
  underteksten "Linjer samlet før CCW-R". Siden, adressen og adgangen er de samme som før. På en smal skærm ombrydes lange
  menunavne, så menuen ikke bliver bredere end skærmen.
- **Kolonnevalg på fem sider mere (#165):** PMC-ark, Cisco Service, Cisco Licenser, Cisco Subscriptions og Subscriptions-ark
  har nu knappen **Kolonner …** som Fornyelsesoverblikket og Subscriptions. Valget huskes på din profil for hver side for sig;
  **Gendan standard** gælder kun den side, du står på. Er en skjult kolonne filtreret, står der "· filter er aktivt" i menuen –
  filteret virker stadig. Søgning, sortering, antal og eksport er uændrede. Standard er sidens hidtidige kolonner.
- **Min menu (#167):** under **Indstillinger → Min profil → Min menu** vælger hver medarbejder – også administratoren – selv,
  hvilke kategorier og menupunkter der vises i venstremenuen. Valget gemmes med det samme på profilen. Det ændrer aldrig, hvad
  man har adgang til. Indstillinger kan ikke skjules, og en kategori uden synlige punkter forsvinder. Er den åbne side skjult,
  åbnes den første synlige side med en note og "Gå til Min menu". **Gendan standard** viser hele menuen igen.
  Min menu erstatter fluebenet "Vis Dataindsamling og Kundekartotek", når en profil er valgt (ejerens beslutning
  28-10-2026); uden profil virker det gamle flueben som før. Skiftes profil i en anden fane, gemmes intet på den forkerte profil.
- Uændret: status, kommentarer, perioder, booking, rettigheder, import og eksport. Ingen nye tabeller – valgene gemmes i den
  eksisterende `user_prefs`. Opdateringen bevarer `renewals.db`.

Tests: `tests/nav_166_test.py`, `tests/nav_166_ui_test.py`, `tests/cols_165_test.py`, `tests/cols_165_ui_test.py`,
`tests/menu_167_test.py` og `tests/menu_167_ui_test.py` (alle i suiten `ci`). GitHubs testkørsel må nu tage op til 30 minutter.

# v1.39.8 – Subscriptions: kolonnevalg, datoer og udfoldede detaljer (#161, 28-10-2026)
**Subscriptions viser nu de samme 11 kolonner som teamets ark, kolonnevalget huskes på profilen, Fornyelse står altid som en
dato, og detaljerne foldes ud direkte under aftalen.** Krav, design C og udviklingsstart er godkendt af ejeren 28-10-2026 (#161).
Lagt sammen i PR #162. Testpakken v1.39.8 (versions-PR #163) indeholdt også v1.39.7. Versions-PR'en blev ikke lagt sammen;
indholdet udgives samlet med v1.39.9.

- **Standardkolonner** (i denne rækkefølge): Kunde, Subscription ID, Produkt / offer, Service ansvarlig, Status,
  Notice / kommentar, Fornyelse, Slut, Månedspris, Valuta og PO. Automatisk fornyelse, Frist for ændring/opsigelse og Kilder
  kan vælges til under **Kolonner …** ved søgefeltet. Valget huskes på din profil som i Fornyelsesoverblikket; en anden
  profil får aldrig dit valg, og **Gendan standard** viser de 11 kolonner igen. Et gammelt browservalg bruges ikke.
- **Fornyelse som dato (fx 46509 → 02-05-2027):** teamets ark kan have rigtige Excel-datoer og tekstdatoer i samme kolonne.
  Excel gemmer en dato som et tal; importen læste kun tekstdatoer, så tallet blev vist. Nu vurderes hver celle for sig, og
  datoen bruges også i sortering, datofiltre, Cisco-kvartaler og optælling. Tekstdatoer, tomme og ulæselige datoer er uændrede –
  der opfindes ingen dato. Slut og licenslinjernes datoer behandles ens, og kildevisningen Subscriptions-ark viser også datoen.
- **Allerede importerede tal** omskrives én gang ved opstart til den rigtige dato. Status, kommentar, ansvarlig, booking og
  historik bevares, og der opstår ingen ny periode (perioden følger nu den læste Fornyelse-dato i stedet for slutdatoen).
- **Detaljer under aftalen (design C):** klik på kundenavnet (▸) folder detaljerne ud lige under rækken; listen beholder hele
  bredden. Øverst fem nøgletal (Fornyelse, Frist, Slut, Automatisk fornyelse, Månedlig pris), derunder Ansvarlig, Status og
  Kommentar og en grå boks med Aftaleoplysninger. Samme handlinger og rettigheder som før. Luk med kundenavnet, *Luk detaljer*
  eller Escape. På smal skærm vises aftalerne som kort.
- Uændret: regler for status, perioder, kildeforrang, booking, rettigheder og Excel-eksport. Ingen nye tabeller.

# v1.39.7 – Kolonnevalg i Fornyelsesoverblikket (#158, 28-10-2026)
**Fornyelsesoverblikket viser nu 13 faste standardkolonner, og hver medarbejder kan selv vælge kolonner, som huskes på profilen.**
Krav og udviklingsstart er godkendt af ejeren 28-10-2026 (#158). Lagt sammen i PR #159. Versionsnummeret v1.39.7 er bestilt
af ejeren 28-10-2026 (versions-PR #160, ikke lagt sammen); indholdet udgives samlet med v1.39.9.

- **Standardkolonner** (i denne rækkefølge): Kunde, Produkt, Serienummer, Instansnummer, Service, Startdato, Slutdato,
  Ansvarlig, KAM, Status på kunden, Tilbudsbehandling, Kommentar og Tilbudsnr. De øvrige (Kategori, Cisco-status, I PMC,
  Statuskategori, Listepris (PMC), Servicetilstand (E) og Mærker) kan vælges til under **Kolonner …**.
- **Nye kolonner:** *Service* er Ciscos serviceniveau (fx SNT) – ikke Servicetilstand (E). *Startdato* er Ciscos startdato for
  netop den linje; mangler den, står der "ukendt", og for en afsluttet periode "ikke registreret" (der opfindes ingen dato).
  *KAM* kommer fra QS ved et sikkert match, ellers fra PMC-arket. *Tilbudsbehandling* er behandlingen fra tilbud og
  gentegningskladder (fx "I tilbud") – ikke Status på kunden, og den står nu kun i sin egen kolonne.
- **Valget huskes på din profil** – også i en anden browser på samme pc/installation – og ikke længere kun i browseren.
  En anden profil får aldrig dit valg. Uden valgt profil vises standardkolonnerne, og intet gemmes. **Gendan standard**
  viser standardkolonnerne igen. Et gammelt kolonnevalg fra browseren bruges ikke.
- Markeringsfeltet og Kunde kan ikke skjules (Kunde er rækkens navn og har ＋ for minor-linjer).
- Uændret: status, kommentarer, historik, periodetal, bookinglåse, rettigheder, søgning og Excel-eksporten. Databasen får
  ingen nye tabeller (valget gemmes i den eksisterende `user_prefs`).

# v1.39.6 – Periodestatus: status i et valgt Cisco-kvartal og fælles tal (#153, 27-10-2026)
**Fornyelsesoverblikket, Subscriptions og Min side viser nu status for de fornyelser, der udløber i en valgt periode.**
Krav, version og udvikling er godkendt af ejeren 27-10-2026 (#153). Del 1 (PR #156) er beregningen, del 2 er skærmene.
Intet gemmes ved visning; database, import, eksport, rettigheder, bookinglåse, annullering og historik er uændrede.

- **Vælg et Cisco-kvartal:** i filterpanelets "Udløb" (Fornyelsesoverblik) og i "Fornyelsesdato" (Subscriptions) kan man nu
  vælge **Cisco-kvartal** (ét eller flere, fx "FY27 Q2 (nov–jan)") eller **Datointerval** (Fra/Til dato er flyttet hertil fra
  "Mere"). Kvartalerne kan også vælges med knapperne ved kortene – det er det samme valg begge steder. Mindst ét kvartal er
  altid valgt. Ved hvert kvartal står antallet af fornyelser.
- **Status følger fornyelsen i perioden – ikke bookingdatoen.** Eksempel: udløb 03-01-2027, booket til 03-01-2028. Kvartalet
  med 03-01-2027 viser Booket, også efter Ciscos forlængelse. Rækken står med den oprindelige dato, "Ny dækning til
  03-01-2028" under og "Afsluttet periode" ved status. Den kan ikke markeres eller rettes. Kvartalet med 03-01-2028 vurderer
  den næste fornyelse.
- **Fire kort med samme tal tre steder:** Booket %, Færdigbehandlet % (Booket + Fravalgt), Fravalgt og Mangler booking
  (Ikke behandlet + I gang). De erstatter tallene øverst i Fornyelsesoverblikket og "Aftaler i visningen · Ikke behandlet · I
  gang · Booket" i Subscriptions. Klik på et kort viser de linjer/aftaler i listen. Kortene ændrer sig ikke, når man vælger et
  statusfilter eller "Vis fravalgte". "? Sådan regnes tallene" forklarer formlen. 100 fornyelser, 50 Booket og 50 Fravalgt =
  50 % Booket, 100 % færdigbehandlet og 0 mangler booking.
- **"Vis fravalgte" er fra som standard** i begge overblik. Fravalgte skjules kun i listen – aldrig i tallene. "Viser …"-linjen
  siger, hvor mange der er skjult ("Vis dem"). Vælger man Fravalgt (statusfilter, kort eller Dyre fravalg), vises de.
  Subscriptions' "Skjul fravalgte" er erstattet af "Vis fravalgte" i filterrækken. En søgning viser fortsat alle linjer.
- **Min side:** ny række "Status i kvartalet" med de samme fire kort for linjerne i det nuværende Cisco-kvartal (følger Mine
  tal/Teamets tal) og én linje for Subscriptions (aftaler – lægges ikke sammen med linjer). Klik åbner Fornyelsesoverblikket
  med samme kvartal og filter.
- **Ikke med:** foreløbig næste periode (#88 del 2), beløb/bookingomsætning og nye regler for fravalgsårsager (TODO 41).
  Kvartalsmål og Konkurrence på Min side er uændrede og lægger fortsat linjer og subscriptions sammen.

Tests: `tests/period_status_test.py` (beregningen) og `tests/period_status_ui_test.py` (ny, skærmene).

# v1.39.5 – Min side i nyt design B1 (#146 Del C, 27-10-2026)
**Kun Min side er ændret.** Tal, regler, beregninger, database, import, eksport og rettigheder er uændrede, og siden henter
de samme data som før (ingen nye datakald). Versionsplaceringen (v1.39.5 = Del C) og udviklingen er godkendt af ejeren
27-10-2026 (Forside 1 med fire opgavekort og to chips).

- **Sidehoved:** "Min uge" med hilsen, uge og dato i gråt. Testprofil (testsimulering – ikke et login) og "Opdater" står som
  før. Toplinjen og Ugens postmand er uændrede.
- **Faner "Mine tal · Teamets tal"** i stedet for vælgeren "Vis". Samme funktion og samme indstilling (huskes på pc'en).
  Faneskift med piletasterne.
- **"Dine opgaver" – fire opgavekort:** Udløbet uden booking (Kritisk), Udløber inden 30 dage (Haster), Mangler status
  (≤ 90 dage) (Ikke startet) og Subscriptions kræver handling. Under kortene: **Kommende udløb** med chips for 31–60 og
  61–90 dage. Hvert kort viser antal, værdi og forklaringen (før kun ved musen). Klik åbner de samme linjer som før.
- **De tidligere syv tal er alle med:** de fire kort, de to chips og antallet ved overskriften "Tilbud der afventer kunden"
  (klik åbner tilbuddene som før). "x kladder" står under tilbudslisten. Et tal på 0 vises dæmpet.
- Kunder at tage fat i, tilbud, prognose, kvartalsmål, konkurrence og dagens joke har samme indhold. Konkurrence og
  dagens joke står nu samlet nederst.
- **Tilstande:** pladsholdere, mens siden indlæses; fejl med "Prøv igen"; samme tekster ved manglende PMC-data, tom liste
  og ingen adgang.
- **Smal skærm (375 px):** ingen vandret rulning af siden; kortene står to og to, og tabellerne ruller i deres egen boks
  (før kunne kundetabellen gøre siden bredere).

Tests: `tests/home_b1_ui_test.py` (ny, tom database). `tests/home_access_test.py` og `tests/teams_ui_test.py` er tilpasset
de nye placeringer (kortene og fanen "Teamets tal").

# v1.39.4 – Subscriptions i nyt design B1 "Roligt overblik" (#146 Del B, 27-10-2026)
**Kun skærmen Subscriptions-overblik er ændret.** Regler, beregninger, status, perioder, historik, database, import,
eksport og rettigheder er uændrede. Versionsplaceringen (v1.39.4 = Del B) er godkendt af ejeren 26-10-2026 og
udviklingen 27-10-2026.

- **Sidehoved:** "Subscriptions" med forklaringen "Cisco-subscriptions og arket samlet på subscription-ID. Tallene tæller
  aftaler." Den lange forklaring ligger under "? Sådan regnes tallene".
- **Tre faner:** **Mine aftaler** (aftaler, hvor du er ansvarlig – også når du står med initialer; serveren afgør det ud
  fra profilen), **Teamets aftaler** og **Alle aftaler** (alle datoer). Faneskift med piletasterne. Den valgte fane huskes
  på pc'en. Som i Fornyelsesoverblikket gælder en søgning alle aftaler uanset fane.
- **Fire nøgletalskort:** Aftaler i visningen · Ikke behandlet · I gang · Booket. Tallene tæller aftaler. "Aftaler i
  visningen" indeholder alle statuskategorier – **også Fravalgt** – og er præcis antallet i listen. Klik på et kort sætter
  statusfilteret, klik igen fjerner det.
- **Én filterrække:** søgning (kunde, subscription-ID, produkt, kommentar og PO), fornyelsesdato (tidsvinduerne med antal),
  ansvarlig, statuskategori og "Nulstil filtre". Under rækken står den aktuelle afgrænsning i klar tekst, fx
  "Standardvindue · søgningen finder også aftaler uden for vinduet". Søgereglen fra #82 er uændret.
- **"Flere filtre og kolonner"** (foldbar): kilde (kun Cisco, kun teamets ark, begge – afgøres kun på subscription-ID),
  fornyelsesdato fra/til, "Vis EXPIRED / CANCELLED", "Skjul fravalgte" og kolonnevalg. De tidligere tal-kasser for
  Fravalgt, Cancelled, Expired og "Kræver handling · 30 dage" kan vælges i statusfilteret under "Særlige visninger".
- **Ændring i visningen:** fravalgte aftaler vises nu som standard (de indgår i "Aftaler i visningen"). Vælg "Skjul
  fravalgte" for den gamle visning.
- **Tabellen** viser som standard Kunde (subscription-ID i gråt under), Produkt, Fornyelsesdato (med "x dage"-mærke,
  frist og "Ukendt dato", når datoen mangler), Ansvarlig og Status (statusmærke og tidligere periode). Subscription-ID med
  link og historik, slutdato, automatisk fornyelse, månedlig pris, valuta, kommentar og PO vælges under Kolonner. Valget
  huskes kun i browseren. Kolonnefiltrene i overskrifterne virker som før.
- **Detaljepanel:** klik på kunden åbner et panel ved listen (på smal skærm over listen) med subscription-ID og link til
  Cisco, produkt, datoer, frist, automatisk fornyelse ("Ukendt", når den ikke kendes), pris, PO, statuskategori, kilder,
  ansvarlig, status og kommentar (rettes her med de samme handlinger som før), historik og licenslinjer. "Luk detaljer"
  eller Escape giver fokus tilbage til rækken; filtrene bevares.
  Tekst, der skrives, mens en gemning venter på svar, bliver stående og er markeret som "ikke gemt endnu" – et sent
  svar eller en ny indlæsning kan ikke fjerne den – heller ikke ved flere gemninger undervejs, hvor teksten rettes tilbage
  (review AFL-149-2 og AFL-149-4). Gemmebeskeden hører til den aftale, der blev gemt.
- **Handlingsbjælken** vises kun ved markering: "n af m valgt" · Vælg handling (sæt status eller ansvarlig) · Anvend ·
  Kopiér subscription-ID'er · Fravælg alle. Ændringerne går gennem den eksisterende handling pr. aftale (samme
  rettighedskontrol og aktivitetslog) efter én bekræftelse. "Markér alle viste" gælder kun de viste rækker, og
  markeringen nulstilles ved filter-, fane- og sideskift.
- **Kun Se:** ingen markering eller redigering; en kort tekst forklarer hvorfor. **Smal skærm (375 px):** ingen vandret
  rulning af siden; filtrene foldes sammen bag "Filtre (n)", kortene står to og to.
- **Fælles byggeklodser:** tre nye fælles klasser (filterrække, foldbare valg og detaljepanel) til genbrug; Fornyelses-
  overblikket er regressionstestet.

Tests: `tests/subs_b1_test.py` (ny, uden server) og `tests/subs_b1_ui_test.py` (ny, tom database).
`tests/subs_search_ui_test.py` (#82) er tilpasset de nye placeringer.

# v1.39.3 – Fornyelsesoverblik i nyt design B1: faner, opgavekort og filterpanel (#146 Del A, 27-10-2026)
**Kun skærmen Fornyelsesoverblik er ændret.** Regler, beregninger, status, tal, database, import, eksport og rettigheder
er uændrede. Versionsplaceringen (v1.39.3 = Del A) og udviklingen er godkendt af ejeren 26-10-2026.

- **Toplinje:** overskrift og tre nøgletal på én linje – Til fornyelse, I gang og Booket (antal, procent og en lille
  bjælke). Tallene følger den valgte fane og filtrene.
- **Fem faner** i stedet for de 30 tal-kasser: **Min arbejdsliste** (linjer, hvor du er ansvarlig – også når du står med
  initialer), **Teamets arbejdsliste**, **Skal rettes** (mangler listepris, ansvarlig eller slutdato), **Teamets dashboard**
  (måleren og forklaringen bag "? Sådan regnes tallene") og **Alle linjer**. Faneskift med piletasterne. Uden valgt profil
  åbner Teamets arbejdsliste. Den valgte fane huskes på pc'en.
- **"Dine opgaver i dag" – fire opgavekort:** Kræver handling, Dyre fravalg, **Udløber inden 90 dage** (ny: dine linjer
  uden status, der udløber inden for 90 dage) og Mangler ansvarlig. Klik = listen filtreres ("Vises nu ✓"), klik igen =
  filteret fjernes. Tallene følger fanen.
- **Filterpanel til venstre** med antal ved hvert valg: Udløb (inden 90 dage, næste 12 mdr., udløbet – kan vindes
  tilbage, senere end 12 mdr.), Status på kunden (Ikke behandlet, I gang, Booket, Fravalgt – samme regel som hidtil),
  Type (Service, Licenser), Visning (linjer under EA, minor-linjer) og **Mere** (fra/til dato, ansvarlig, kategori,
  Cisco-status, kun linjer under EA). **Intet tal er fjernet:** alle de tidligere tal-kasser kan vælges under Mere →
  Kategori med deres antal. "Næste 30 dage" vælges nu med fra/til dato.
- **Søgning** ("Søg – eller indsæt mange numre fra Excel") gælder som hidtil alle linjer – også skjulte – uanset fane.
  Linjen "Viser X linjer · …" siger, hvad listen viser.
- **Handlingsbjælken vises kun, når mindst én linje er valgt:** "n af m valgt" · Sæt status … · Anvend · Kopiér
  serienumre · Flyt til gentegningskladde · Mere ▾ (Kopiér instansnumre, Følg PMC-arket igen, Ophæv manuel Booket …) ·
  Fravælg alle. Ingen grå, døde knapper. Handlingerne virker som før. Efter en handling læses resultatet op (fx "2 linjer
  opdateret"), og fokus går tilbage til listen. Markeringen nulstilles ved skift af fane, kort eller filter.
  "Kopiér alle filtrerede instansnumre" ligger under Mere ▾ ved Eksportér, fordi den ikke kræver en markering.
- **Tabellen** viser som standard Kunde, Produkt, Slutdato (med "x dage"-mærke – orange under 60 dage), Status på kunden
  (statusmærke, tilbudsbehandling og statusvælger) og Listepris. De øvrige kolonner vælges under **"Kolonner …"**. Valget
  huskes kun i browseren på pc'en (ejerens svar 26-10-2026) – intet gemmes i databasen.
- **Smal skærm (375 px):** ingen vandret rulning af siden; filtrene foldes sammen bag "Filtre (n)", kortene står i to
  rækker, fanerne og tabellen ruller i deres egen boks.
- **Fælles byggeklodser** (faner, kort, kolonnevalg, handlingsbjælke, statusmærker, tilstande) er lavet til genbrug i
  Subscriptions (Del B, v1.39.4) og Min side (Del C, v1.39.5), som endnu ikke er bygget.

Tests: `tests/renewal_b1_test.py` (ny, uden server) og `tests/renewal_b1_ui_test.py` (ny, tom database). De eksisterende
browsertests for overblikket er tilpasset de nye placeringer af knapper og filtre.

# v1.39.2 – Navision-journal: datoer og salgsbeløb ved antal over 1 (#137, fejlrettelse, 26-10-2026)
**v1.39.2 = v1.39.1 + rettelsen af Navision-journalen (#137, PR #138).** Versionsplaceringen er godkendt af ejeren
26-10-2026. Pakken indeholder desuden alt, der er lagt sammen i `main` siden v1.39.1 – herunder **listeprisrettelsen
ved direkte CCW-R-import (#89, PR #136)**, se afsnittet om v1.39.1 nedenfor. Ingen andre ændringer.

**Fejlen (høj prioritet):** Ved import af Navision-journalen manglede Fra- og Tildato, og salgsbeløbet svarede kun til
én enhed, når en linje havde antal over 1.
- **Fra- og Tildato** eksporteres nu altid som rigtige Excel-datoer – også når CCW-R-filen har datoen som tekst
  (fx 23-Nov-2026). Tidligere blev tekstdatoer skrevet som tekst, som Navision ikke læser.
- En tom eller tvetydig dato (fx 03/04/2027 – dag og måned kan ikke skelnes) **gættes ikke**. Eksporten stoppes med en
  besked, der nævner alle berørte linjer (samme måde som ved manglende Navision-varenummer). Det gælder også fravalgte linjer.
- **Salgspris i kundens valuta (kolonne L)** er nu linjens samlede salgspris – det samme beløb som linjetotalen i
  kundetilbuddet. Eksempel: antal 2 × 23.978,42 DKK = 47.956,84 DKK. Antal 1 er uændret. Ingen øreforskelle.
- **Kostprisen (kolonne J) er bevidst uændret** (pris pr. enhed). Navisions betydning af feltet er ikke bekræftet og
  ændres ikke ud fra et gæt.
- Kundetilbud (Excel/PDF), database, import og rettigheder er uændrede. Journalen er fortsat intern og skal
  kontrolleres manuelt før import.

**Afprøvning i Navision (ejeren – kun i Navisions testmiljø, med en kopi af testdatabasen):** se
[NAVISION_TEST_137.md](NAVISION_TEST_137.md). Indtil afprøvningen er bestået, må journalen ikke importeres ukontrolleret.

**Afprøvet:** den fælles testkørsel og `python tests/journal_137_test.py` med opdigtede data på Linux. Ikke afprøvet:
faktisk import i Navision, Windows og rigtige data.

# v1.39.1 – samlet pakke (26-10-2026)
**Erstatter testkandidaten v1.39.0**, som ikke blev udleveret: den indeholdt "Medtag kostpriser", som kunne vise Ateas
kostpris på kundetilbuddet (#89). v1.39.1 = v1.39.0 + rettelsen **"Vis listepris og rabat"** (#89, PR #135).

Dette er en **intern demo af en kundeportal** (#95). Pakken bygger oven på v1.38.0 (#131). Ejeren afprøver pakken på
Windows med en **kopi af programmappen og testdatabasen**, før den eventuelt udleveres til teamet. Programmet kører
fortsat kun som testmiljø.

**Hvad det ikke er:** Kunden kan ikke logge ind. Løsningen er ikke åben mod internettet. Udseendet er ikke et godkendt
Atea-design, og logoet er en pladsholder. Ingen kunde har adgang.

| Indhold | Issue / PR |
|---|---|
| **Kundeportal i kundekartoteket:** en ny fane **"Kundeportal"** på en Cisco-koncern (GU). Den vises kun for profiler med den nye ret **"Kundeportal"**. Der er ingen nye menupunkter | #95 / #100 |
| **"Vis som kunde":** viser, hvad en kundebruger ville se. Kun læsning, og et gult bånd viser, at det er en forhåndsvisning. Visningen indeholder antal enheder, "udløber inden for 30/60/90/180 dage", søgning og filtre, enhedsopslag, EA-aftaler og den fælles kontakt | #95 / #100 |
| **Kundeportalbrugere og adgang:** opret opdigtede kundebrugere, og giv dem adgang til **udvalgte Cisco-kundekonti (selskaber)**, ét ad gangen. Adgang gives aldrig automatisk via team eller koncern (GU), og nye konti kommer ikke med af sig selv. Adgang ændres med "Vis ændringen" → årsag → "Gem adgang". Tilbagekald kræver årsag, og intet slettes | #95 / #97, #100 |
| **Afgrænsning på serveren:** serveren udleverer kun de tildelte konti og ikke andre selskaber. Interne felter som status, kommentarer, tilbud, priser og medarbejdere udleveres heller ikke. En konto, som hos Cisco ligger under en anden eller flere GU'er, giver ingen adgang ("I bero") | #95 / #97 |
| **Kundetilbud: "Vis listepris og rabat" i stedet for "Medtag kostpriser"** – kostpris, DG og rabatbeløb kommer aldrig på kundetilbuddet. Med valget viser Excel og PDF pr. linje Prorated List Price og Rabat %. Kunderabat kan sættes pr. linje (salgspris = listepris × (1 − rabat)); tom rabat = DG som hidtil | #89 / #135 |
| **Enheder og EA ud fra dokumenterede kilder:** enheder kommer kun fra Ciscos data (CCW-R, hovedlinjer for service og licenser) med "sidst set hos Cisco". EA-aftaler vises kun for rigtige aftaler, der hører til en tildelt konto via subscription-ID. Ingen bookingoplysninger | #95 / #97 |

**Før afprøvning – vigtigt**
- **Brug en kopi af testdatabasen.** Opdateringen ændrer ingen eksisterende status, tilbud, kladder, brugere, rettigheder
  eller indstillinger.
- **Ingen får den nye ret af sig selv** (undtagen administrator). Retten "Kundeportal" gives under **Brugere og adgang**.
- **"Medtag kostpriser" er væk.** Tilbud, der havde det slået til, viser intet ekstra efter opdateringen. "Vis listepris og
  rabat" skal vælges og bekræftes på ny pr. tilbud. Tilbud oprettet før v1.39.1 har ingen listepris – importér CCW-R-filen igen.
- **Brug kun opdigtede kundebrugere** (fx `kunde@example.com`). Kontakten på kundens forside er en fælles teamadresse,
  aldrig en navngiven medarbejder.

**Hvad ejeren især bør afprøve** (kort vejledning på #131)
- Kundekartoteket → en Cisco-koncern → **Kundeportal** → opret en opdigtet kundebruger → giv adgang til én konto.
- **Vis som kunde:** kun den tildelte konto vises. Ingen andre selskaber og ingen interne felter.
- Fjern adgangen, og vis igen: kontoen er væk. Tilbagekald brugeren med en årsag.
- En profil uden retten "Kundeportal" ser ikke fanen.
- **Tilbud:** importér en CCW-R-tilbudsfil, sæt rabat på en linje, slå "Vis listepris og rabat" til, gem, og hent Excel og
  PDF. Kontrollér, at listepris, rabat og salgspris passer, og at kostpris og DG ikke står nogen steder. Slå valget fra igen.

**Data og migration:** to nye tabeller, `portal_users` og `portal_grants`, og en ny kolonne `quotes.show_list` (standard fra).
De oprettes ved opstart, og intet slettes. `quotes.include_cost` bevares som historik, men bruges ikke. Kundetilbuddets
Excel/PDF er ændret (#89); ingen ændringer i import af andre filer, status eller eksisterende rettigheder. `renewals.db` røres ikke af opdateringen.

**Afprøvet:** den fælles testkørsel, de målrettede kundeportal-, adgangs- og navigationstests og en opgradering fra
v1.38.0- og v1.39.0-pakken med opdigtede data på Linux. Detaljer står på #131. Ikke afprøvet: Windows, fysisk Mac, skærmlæser og
ejerens egne testdata. Det sker i ejerens afprøvning.

## v1.39.1 – Listepris og rabat i stedet for kostpris (#89, PR #135)

**Ejerens korrektion 26-10-2026:** Ateas kostpris må aldrig stå på et kundetilbud. "Medtag kostpriser" (v1.36.1) er
erstattet af **"Vis listepris og rabat"**.
- Under Tilbud og eksport hedder fluebenet nu **"Vis listepris og rabat"** (kun Renewal-tilbud). Det er **fra som standard**.
  Sættes det, spørger programmet: "Listepris og rabat bliver synlige i tilbuddet. Vil du fortsætte?" **Annullér = fra.**
  Mens valget er til, står der **"⚠ Listepris og rabat kommer med i Excel og PDF"**.
- Med valget får kundetilbuddet i Excel og PDF pr. linje **Prorated List Price** og **Rabat %** før salgsprisen. **Aldrig**
  kostpris, Ciscos rabat, DB, DG eller rabatbeløb – heller ikke i skjulte kolonner, faner eller PDF'ens metadata.
- **Kunderabat pr. linje:** tilbudsskærmen har kolonnerne "Listepris USD" og "Rabat %". Udfyldes rabatten, er salgsprisen
  Prorated List Price × (1 − rabat). Eksempel: 498,31 med 60 % rabat = 199,32. Den interne DG regnes ud fra kostpris og
  salgspris og vises kun i programmet. Uden rabat beregnes linjen som hidtil ud fra DG – også nye linjer med listepris
  (ejerens beslutning 26-10-2026). "Anvend rabat" sætter rabatten på
  de valgte linjer, der har en listepris.
- **Rabatten** skal være 0–99,99 % med højst to decimaler. Fx 99,995 afvises og bliver aldrig til 100 % og en salgspris på 0.
- **Direkte import (rettelse efter ejerens test, AFL-I89-7 – PR #136, kommer først med i v1.39.2):** listeprisen læses også, når CCW-R-filen har tallet som tekst
  (fx "498,31", "1,498.31", "USD 498.31") eller overskriften har usynlige tegn, linjeskift eller "(USD)". Kan kolonnen ikke
  findes eller læses, siger importbeskeden det, og den siger det også, hvis programmet, der kører, er ældre end siden.
  Tidligere blev Listepris USD og Rabat % stille vist som "–".
- **Hovedårsagen (review AFL-136-2):** en almindelig CCW-R-tilbudsfil med kolonnen "End Customer GU Name" blev læst som en
  Cisco EA-fil, og så kom listeprisen ikke med. Nu er en fil kun en EA-fil, når den har EA-filens egne oplysninger øverst
  (IB Assessment / CX EA Proposal). **Ændring:** en CCW-R-tilbudsfil med GU-kolonne forhåndsvises nu som CCW-R (kunde fra
  End Customer Name; flere slutkunder kræver valg af slutkunde) og kan bruges i "Sammenhold med CCWR-eksport".
- **Listeprisen** læses fra CCW-R-tilbudsfilens kolonne **"Prorated List Price"** (fundet på overskriften). Den regnes som
  **linjens samlede listepris for perioden, inkl. antal** (ligesom Extended Net Price). Det er kontrolleret lokalt på en
  rigtig fil med antal over 1 (26-10-2026). Linjer uden listepris har tomme felter og følger DG. Tilbud oprettet før denne version har ingen listepris – importér filen igen.
- **Sikker overgang:** feltet fra "Medtag kostpriser" (`quotes.include_cost`) læses og skrives aldrig mere. Tilbud, der havde
  det slået til, viser intet ekstra efter opdateringen. Værdien bevares som historik. "Vis listepris og rabat" er et nyt felt
  (`quotes.show_list`, standard fra), der kræver et nyt, aktivt valg.
- Ny version arver valget, en kopi til et andet kladdenummer starter fra, EA-tilbud afvises på serveren. Navision-journalen
  (intern) er uændret og har fortsat kostprisen.
- Aktivitetsloggen viser "vis listepris og rabat" på tilbuddet, og eksporten får "med listepris og rabat: ja/nej".

Tests: `tests/list_price_test.py` (ny, uden server) og `tests/list_discount_test.py` (erstatter `tests/cost_price_test.py`).

## v1.39.0 – Kundeportal: fanen i kundekartoteket og "Vis som kunde" (#95, fase B2, #100)
- Fanen **Kundeportal** i kundekartoteket findes kun på en Cisco-koncern (GU) og kun med retten "Kundeportal".
  - Med **se-ret** kan man se listen over kundebrugere og bruge "Vis som kunde".
  - Med **rette-ret** kan man oprette kundebrugere, rette adgang pr. Cisco-kundekonto, tilbagekalde med årsag og sætte den
    fælles kontakt.
- **Ændring af adgang:** vælg konti → "Vis ændringen" (før/efter) → årsag → "Gem adgang". Har en anden ændret adgangen
  imens, vises en besked, og intet gemmes.
- **"Vis som kunde"** viser serverens kundesvar i en dialog med et gult forhåndsvisningsbånd. Der er ingen "Fornyelse
  booket" og ingen interne data. En planlagt søgning stoppes, når der trykkes Nulstil eller Luk, eller når dialogen åbnes
  igen.
- **Tastatur:** fokus flyttes ved åbn, luk, gem og annullér. Escape lukker dialogen.
- **Smal skærm (375 px):** tabellerne vises som kort, og der er ingen vandret rulning.
- **Logoet er en pladsholder.** Brandet er ikke valideret.

Tests: `tests/portal_ui_test.py` (ny).

## v1.39.0 – Kundeportal: model, afgrænsning og kunde-API (#95, fase B1, #97)
- **Ny ret "Kundeportal"** (`users.py`). Den er særskilt og følger ikke Renewal-rollen. Administrator har den altid.
- **Kundebrugere og tildelinger** (`portal.py`, tabellerne `portal_users` og `portal_grants`). Adgang gives pr.
  Cisco-kundekonto og vælges aktivt.
  - Koncernen (GU) giver aldrig adgang, og der er ingen navnekobling.
  - Brugere og tildelinger slettes aldrig. De markeres som fjernet eller tilbagekaldt, med årsag.
- **Kundesvaret** består kun af Ciscos service- og licenslinjer (ikke minor), rigtige EA-aftaler via subscription-ID på en
  tildelt konto og den fælles kontakt.
  - En Cisco-periode, der starter efter i dag, vises som **"Ikke startet"**.
- **Ruter** `/api/portal/*` (kun POST) med rettighedskontrol pr. rute.
  - Forældet kontrolnøgle giver 409.
  - Ukendt eller uvedkommende ID giver samme 404-svar.
- **Log:** loggen gemmer kun ID'er. "Vis som kunde" logges højst én gang pr. 10 minutter pr. medarbejder og kundebruger.

Tests: `tests/portal_scope_test.py` · med server: `tests/portal_http_test.py` (begge nye).

# v1.38.0 – samlet pakke (25-10-2026)
**Gentegningskladde 2/3: tilbud fra kladden** (#75). Bygger oven på v1.37.1 (#127). Ejeren afprøver pakken på Windows med
en **kopi af programmappen og testdatabasen**, før den udleveres til teamet. Programmet kører fortsat kun som testmiljø.

| Indhold | Issue / PR |
|---|---|
| **Renewal, NEW eller en blanding:** et tilbud kan bestå af kun fornyelseslinjer, kun ny dækning (NEW) eller begge – og kan bookes i alle tre tilfælde. NEW får ingen status eller lås i Fornyelsesoverblikket | #75 / #123 |
| **Tilbud fra gentegningskladde:** på en åben kladde kan du oprette et tilbud efter en **ny sammenholdning** med Ciscos CCW-R-eksport. Kun linjer fra den aktuelle eksport kommer med, og **låste (bookede) linjer kan ikke vælges**. Kladden viser sine tilbud, og tilbuddet viser sin kladde | #75 / #124 |
| **Tilbud oprettet direkte fra CCW-R** vises på kladden, når koblingen er entydig og sikker. Usikre koblinger springes over – tilbud og kladde ændres ikke | #75 / #126 |

**Før afprøvning – vigtigt**
- **Brug en kopi af testdatabasen.** Opdateringen ændrer ingen eksisterende status, tilbud, kladder, brugere eller indstillinger.
- **Sammenhold igen:** en sammenholdning lavet i v1.37.1 har ikke Cisco-filens linjer gemt. Vil du oprette et tilbud fra en
  kladde, beder programmet dig sammenholde med CCW-R-filen igen. Den gamle sammenholdning og dens historik bevares.

**Hvad ejeren især bør afprøve** (kort vejledning på #127)
- En gentegningskladde → **Sammenhold med CCWR-eksport…** → **Opret tilbud fra gentegningskladde…** → gem → book.
  Kontrollér, at kladden viser tilbuddet, og tilbuddet viser kladden.
- Et tilbud med kun NEW-linjer og et blandet tilbud: book og "Annullér booking…".
- En kladde, hvor en linje allerede er Booket: linjen kan ikke vælges i tilbuddet.
- Et tilbud oprettet direkte fra en CCW-R-fil med de samme linjer som en kladde: det vises på kladden.

**Data og migration:** ny tabel `basket_compare_file_lines` (kan kun tilføjes til), ny kolonne `basket_compares.members`
(kladdens tilknytninger ved sammenholdningen) og to nye kolonner på tilbud (`basket_id`, `basket_compare_id`). Ingen migration af status, intet
slettes. `renewals.db` røres ikke af opdateringen.

**Afprøvet:** den fælles testkørsel, de målrettede #75-tests og en opgradering fra v1.37.1-pakken med opdigtede data på
Linux – se #127. Ikke afprøvet: Windows, fysisk Mac og ejerens egne testdata – det sker i ejerens afprøvning.

## v1.38.0 – Kobling af tilbud uden gentegningskladde (#75, PR C, #126)
**Krav 8 i #75.** Et tilbud, der er oprettet direkte fra en CCW-R-fil uden gentegningskladde, vises nu på den kladde, som
har de samme linjer – men kun når koblingen er helt sikker.
- På kladden står et nyt afsnit "Tilbud uden gentegningskladde med de samme linjer": Navision-kladdenummer, version, kunde,
  status, hvor mange af kladdens linjer tilbuddet har (og hvor mange der er fravalgt i tilbuddet), og en knap til at åbne det.
- Koblingen sker kun på instansnummer, ellers serienummer, i samme fornyelse – **aldrig på kundenavn**. Kun nyeste version, ikke slettede,
  kun Renewal-tilbud (ikke EA) og kun hovedlinjer.
- Usikre koblinger springes over og vises som "usikre koblinger er sprunget over" med årsag (fx nummeret findes på flere linjer,
  tilbuddet hører til en tidligere eller senere fornyelse, eller **perioden ikke kan afgøres** fordi tilbuddets eller kladdelinjens periode mangler).
- **Intet ændres:** visningen er kun en aflæsning. Tilbuddet, kladden, statusser og booking er uændrede, og intet gemmes. Booking af et tilbud uden kladde gør ikke kladdens foreløbige fravalg endelige.
- Ikke med (mulig opfølgning): visning af kladden på selve tilbudsskærmen.

Tests: `tests/basket_match_test.py` · med server: `tests/basket_match_ui_test.py` (begge nye).

## v1.38.0 – Opret tilbud fra gentegningskladde (#75, PR B, #124)
**Ejerens beslutninger 23–25-10-2026 (#75).**
- På en åben gentegningskladde: **Opret tilbud fra gentegningskladde…**. Tilbuddet åbner i den almindelige tilbudsskærm med
  linjerne fra Cisco-filen i kladdens **nyeste sammenholdning** – med Ciscos priser og datoer. Udfyld Navision-kladdenummer,
  ansvarlig og kurs som altid, og tryk Opret tilbud og Gem.
- **Med kommer:** kladdens linjer, der står i filen, og filens ny dækning (NEW). Minor-linjer følger deres hovedlinje.
- **Med kommer ikke:** linjer, der er Booket (låst), kladdelinjer, der mangler i filen (også de foreløbigt fravalgte), og
  filens øvrige linjer.
- Programmet kræver en ny sammenholdning, hvis kladden er ændret siden (linjer lagt i, fjernet eller flyttet), og for
  sammenholdninger fra før v1.38.0 – de har ikke filens linjer gemt. Det kontrolleres også, når tilbuddet gemmes: er kladden
  ændret i mellemtiden, gemmes intet, og du får besked om at sammenholde igen.
- Har du allerede et tilbud åbent i tilbudsskærmen (også et, der ikke er gemt), spørger programmet, før det ryddes.
  Vælger du Annullér, er tilbuddet uændret.
- En kladde kan have **flere tilbud**. Kladden viser sine tilbud, og tilbuddet viser sin kladde. Nye versioner hører til samme kladde.
- **Booking:** kladdelinjer, der er foreløbigt fravalgt i kladdens nyeste sammenholdning, bliver endeligt fravalgt med den
  valgte årsag (fx "Anden partner") – med de samme værn som tilbuddets egne fravalg. De kommer ikke i Navision-udtrækket.
  "Annullér booking…" kan fortryde dem.
- Når alle kladdens fornyelseslinjer er Booket eller Fravalgt, foreslår programmet at afslutte kladden. Du vælger selv.
- Tilbud oprettet direkte fra en CCW-R-fil virker som hidtil. (Sikker visning af sådanne tilbud på kladden er bygget i del C, se nedenfor.)

Tests: `tests/basket_quote_test.py` · med server: `tests/basket_quote_ui_test.py` (begge nye).

## v1.38.0 – Booking med ny dækning (NEW) (#75, PR A, #123)
**Ejerens beslutning 25-10-2026 (#75).** Et Renewal-tilbud må bestå af kun fornyelseslinjer, kun ny dækning (Ciscos Line
Type NEW) eller begge.
- Et tilbud med tilvalgte **NEW-linjer** kan bookes – også når der ingen tilvalgte fornyelseslinjer er. Det behandles ikke
  som "alle fravalgt".
- NEW-linjer indgår i tilbuddet og i **Navision-udtrækket**, men får **ingen status** og ingen bookinglås i
  Fornyelsesoverblikket – heller ikke, når nummeret findes på en fornyelseslinje.
- I et **blandet tilbud** bliver de fravalgte fornyelseslinjer endeligt Fravalgt ved bookingen (som hidtil). Eksempel: 3
  fravalgte fornyelseslinjer og 1 NEW-linje → tilbuddet bookes, de 3 linjer bliver "Kunden har fravalgt".
- **Annullér booking…:** er tilbuddet booket uden fornyelseslinjer (kun NEW), vælger du "Annullér bookingen af tilbuddet".
  Tilbuddet får sin forrige status igen og kan bookes igen. Bookingens fravalg beholder Fravalgt, medmindre du vælger andet.
  Det virker også fra en nyere version af tilbuddet, og selv om linjerne er ændret efter bookingen – annulleringen gælder
  det, der faktisk blev booket.
- Tilbud, hvor alle linjer er fravalgt, afsluttes fortsat som "alle fravalgt".

Tests: `tests/new_booking_test.py` · med server: `tests/new_booking_ui_test.py` (begge nye).

# v1.37.1 – samlet pakke (25-10-2026)
**Første pakke med v1.37.0-indholdet** (v1.37.0 blev ikke udgivet for sig selv). Bygger oven på v1.36.1 (#121). Ejeren
afprøver pakken på Windows med en **kopi** af de rigtige data, før den udleveres til teamet.

| Indhold | Issue / PR |
|---|---|
| **Foreløbigt fravalg i tilbud:** et fravalg i et ubooket Renewal-tilbud skriver ingen status – linjen er I gang ("Foreløbigt fravalgt i tilbud KL-… vN"). Først **booking** eller **"alle fravalgt"** gør fravalget endeligt ("Kunden har fravalgt"). "Annullér booking…" kan også fortryde bookingens fravalg | #74 / #101 |
| **Sammenhold gentegningskladde med CCWR-eksport:** læg Ciscos tilbudsfil ind og se fire grupper (Stemmer · i kladden, men ikke i filen · i filen, men ikke i kladden · Ændret dato) før noget gemmes; valg pr. linje; foreløbigt fravalg; flere runder | #74 / #119 |
| **"Booket til <dato> – afventer Cisco":** ved en tilbudsbooking vises den bookede dæknings slutdato under Ciscos slutdato, indtil Cisco opdaterer; afvigelser markeres med knappen "Set" | #88 del 1 / #120 |
| **Direkte links og genindlæsning:** en adresse som `…/#renewalPanel` åbner nu sin egen side ved direkte åbning og genindlæsning (før endte man på Min side) | #34 / #114 |

**Før afprøvning – vigtigt**
- **Brug en kopi af databasen.** Opdateringen ændrer ingen eksisterende status, tilbud, kladder, brugere, rettigheder,
  Ugens postmand eller kostprisvalg.
- **Tal kan ændre sig:** linjer, der er fravalgt i et tilbud, som endnu ikke er booket, tæller nu som **I gang** (ikke
  Fravalgt), indtil tilbuddet bookes. Fravalg, der blev skrevet ved gem i tidligere versioner, bevares og mærkes
  "Fravalgt ved gem (før v1.37.0)".
- **"Booket til …"** vises kun for bookinger, hvor tilbuddets datoer kan aflæses sikkert. Ældre bookinger aflæses kun,
  hvis tilbuddet ikke er gemt igen efter bookingen – ellers vises ingen dato. Ciscos dato ændres aldrig.

**Hvad ejeren især bør afprøve** (kort vejledning på #121)
- Et Renewal-tilbud med en fravalgt linje: gem (linjen er I gang, foreløbigt fravalgt) → book (linjen bliver Fravalgt) →
  "Annullér booking…" (vælg Behold Fravalgt eller Tilbage til ikke behandlet).
- En gentegningskladde → **Sammenhold med CCWR-eksport…** med en rigtig CCWR-tilbudsfil: grupperne, valg pr. linje, gem
  og historik.
- En booket linje i Fornyelsesoverblikket: "Booket til <dato> – afventer Cisco" under Slutdato.
- Genindlæs siden (F5) på fx Fornyelsesoverblikket – samme side skal åbne igen.

**Data og migration:** to nye tabeller `basket_compares` og `basket_compare_lines` (kan kun tilføjes til) og to nye
kolonner `quote_line_sync.cov_start` og `cov_end` (tomme for ældre bookinger). Ingen migration af status, intet slettes.
`renewals.db` røres ikke af opdateringen.

**Afprøvet:** den fælles testkørsel og en opgradering fra v1.36.1-pakken med opdigtede data på Linux – se #121.
Ikke afprøvet: Windows, fysisk Mac, rigtige data og rigtige Cisco-filer – det sker i ejerens afprøvning.

## v1.37.1 – Booket til <dato> – afventer Cisco (#88 del 1, PR #120)
**Ejerens beslutning 24-10-2026 (#88 punkt 1).**
- Ved booking af et Renewal-tilbud gemmes tilbudslinjens dækning (start og slut) på bookingen – kun entydige datoer.
- Fornyelsesoverblikket og Find enhed viser under Ciscos slutdato **"Booket til <slut> – afventer Cisco"**, når linjen er
  låst af en tilbudsbooking, og dækningen starter 1–30 dage efter Ciscos slutdato. Ellers vises "⚠ Datoerne i tilbuddet
  passer ikke med Ciscos slutdato" uden dato. En manuel Booket viser ingen dato.
- Når Cisco opdaterer med samme dato, forsvinder visningen af sig selv. En ny fornyelse med en anden dato giver
  "⚠ Afvigelse: booket til X, Cisco viser Y" med knappen **Set** (kun en hændelse i aktivitetsloggen).
- "Annullér booking…" fjerner datoen. Excel-eksporten af overblikket får kolonnen "Booket dækning til".
- Forudbooking (#88 del 2) er ikke med.

Tests: `tests/booked_cov_test.py` · med server: `tests/booked_cov_ui_test.py` (begge nye).

## v1.37.1 – Direkte links og genindlæsning (#34, PR #114)
- Åbnes programmet direkte på en sides adresse (fx et bogmærke) eller genindlæses siden, åbner den side, adressen peger
  på – også når den gamle indstilling "Vis datamoduler" er fra. Kun sider, profilen har adgang til.

Tests: `tests/homepanel_address_ui_test.py` (ny).

## v1.37.0 – Sammenhold med CCWR-eksport (#74, del 2, PR #119)
**Ejerens beslutninger 23-10-2026 og 24-10-2026 (#74).** På en åben gentegningskladde: **Sammenhold med CCWR-eksport…**

- Læg Ciscos **CCWR-tilbudseksport** ind (samme fil, som Renewal-tilbud oprettes fra). Du ser en **forhåndsvisning** –
  intet gemmes, før du trykker **Gem sammenholdningen**.
- Linjerne matches på **instansnummer**, ellers **serienummer + produkt** – aldrig på kundenavn. Minor-linjer følger
  hovedlinjen og springes over.
- **Fire grupper:**
  - **Stemmer** – linjen er både i kladden og i filen.
  - **I gentegningskladden, men ikke i filen** – hver linje skal have et valg (intet er valgt på forhånd). Knappen
    "Sæt markerede til…" sætter samme valg på flere linjer.
    - **Fravælg (foreløbigt)** med årsag fra den faste liste. Der skrives **ingen status**: linjen er fortsat **I gang**
      og vises som "Foreløbigt fravalgt i gentegningskladde GK-… (årsag)". Det endelige fravalg kommer ved booking af
      tilbuddet fra kladden (#75, v1.38.0).
    - **Fjern fra gentegningskladden** (årsag "Ikke med i Cisco-eksporten"). Kun tilknytningen fjernes.
    - **Behold** – linjen markeres "Mangler i Cisco-eksporten".
    - En **Booket (låst)** linje kan ikke ændres og kræver intet valg.
  - **I filen, men ikke i gentegningskladden** – flueben sat på forhånd. Ligger linjen i en anden åben kladde, vælger du
    **Flyt hertil** eller **Læg også her** (fristen følger linjen som ved flytning). Bookede linjer er gråtonede; en linje,
    programmet ikke kender, viser "Ukendt i programmet – hent ny Cisco-import"; ny dækning (NEW) kan ikke vælges.
  - **Ændret dato** – linjen er i begge, men CCWR-perioden starter ikke dagen efter Ciscos nuværende slutdato (fx
    tilpasset en fælles udløbsdato). Kun en markering – intet ændres.
- Alt gemmes **samlet** med aktivitetslog. Fejler noget, gemmes intet. Er kladden eller Ciscos data ændret siden
  forhåndsvisningen, vises den nye forhåndsvisning, og du bekræfter igen.
- **Flere runder:** kladden kan sammenholdes igen. Den **nyeste** sammenholdning gælder for markeringerne; tidligere
  runder ses under "Sammenholdninger med CCWR-eksport" på kladden og i historikken.
- Ciscos data ændres ikke. Sammenholdninger kan hverken ændres eller slettes.
- Kræver ret til at rette i Fornyelsesoverblikket.

Tests: `tests/basket_compare_test.py` · med server (tom database): `tests/basket_compare_ui_test.py` (begge nye, i suiten `ci`).

## v1.37.0 – Foreløbigt fravalg i tilbud (#74, del 1, PR #101)
**Ejerens beslutninger 24-10-2026 (#74/#59/#75).** Erstatter v1.28.0-reglen "fravalgte linjer får 'Kunden har fravalgt'
ved gem" for nye gemninger.

**Når et Renewal-tilbud gemmes**
- En fravalgt linje får **ingen status**. Den er **foreløbigt fravalgt** og tæller som **I gang** med markeringen
  "Foreløbigt fravalgt i tilbud KL-… vN" (kolonnen Tilbudsbehandling, også i Excel-eksporten).
- Det gælder kun Renewal-tilbud, tilbuddets nyeste version i linjens nuværende fornyelse, et tilbud, der ikke er booket,
  med status Kladde/Sendt til kunden/Afventer svar/Godkendt, og kun indtil tilbuddets frist (#64) er udløbet.
- **EA-tilbud** giver ikke foreløbigt fravalg. Er linjen tilvalgt i et andet tilbud under behandling, vinder det.
- Sættes tilbuddets status manuelt til **Afvist, Fravalgt eller Udløbet**, forsvinder det foreløbige I gang. Fravalget
  bliver **ikke** endeligt (beslutning A), og der skrives intet.
- Beskeden efter gem viser, hvor mange linjer der er foreløbigt fravalgt.

**Booking og "alle fravalgt" er den endelige handling**
- Ved booking får tilbuddets fravalgte, sikkert koblede linjer status **"Kunden har fravalgt"** i samme handling som
  Booket. Bookingvinduet viser linjerne først.
- Samme værn som før ved gem: Navision-fravalg (Servicetilstand), Booket/låst, tilvalgt i et andet tilbud for samme
  fornyelse, allerede Fravalgt (intet skrives) og manglende ret. Usikre koblinger fravælges ikke.
- **"Alle fravalgt"** skriver nu også "Kunden har fravalgt" på linjerne. Tilbuddet får status Fravalgt. Der er ingen
  bookinglås og ingen bookingomsætning.
- **Genåbn** bevarer både Booket og de endelige fravalg. Et genvalg ruller dem ikke tilbage.

**Annullér booking…** (beslutning 2 og B)
- Viser også de linjer, bookingen (eller "alle fravalgt") fravalgte. Valget gøres pr. linje: **Behold Fravalgt**
  (standard) eller **Tilbage til ikke behandlet**.
- Det er kun muligt, når linjens status stadig er handlingens egen. Er status ændret siden (også til samme tekst),
  bevares den, og linjen vises som sprunget over.
- Knappen findes også på et tilbud, der er afsluttet som "alle fravalgt". Fortrydes alle fravalg, får tilbuddet sin
  forrige status igen.

**Eksisterende data – ingen migration, intet nulstilles**
- Fravalg, der blev skrevet ved gem før v1.37.0, bevares som de er og vises med mærket **"Fravalgt ved gem (før
  v1.37.0)"**. Vælges sådan en linje aktivt til igen, gælder den hidtidige sikre tilbagerulning uændret.
- Opdateringen ændrer ingen status. Navision-udtrækkets kolonne Q er uændret.

**Tal, der ændrer sig:** Min uge, forsiden, prognosen og konkurrencen tæller en foreløbigt fravalgt linje som åben
(I gang) indtil booking – ikke som Fravalgt. Antal Fravalgt kan derfor være lavere, indtil tilbuddene bookes.

Tests: `tests/pending_decline_test.py` (ny) · tilpasset: `quote_booking_test`, `activity_quote_test`,
`booking_lock_test`, `new_coverage_test` og brugerfladetestene for booking og annullering.

# v1.36.1 – samlet pakke (24-10-2026)
**Rettelser og ønsker efter ejerens test af v1.36.0 (#115).** Bygger oven på v1.36.0-pakken. Ejeren afprøver pakken på
Windows med en **kopi** af de rigtige data, før den udleveres til teamet.

| Indhold | Issue / PR |
|---|---|
| **Samlet brugeradministration:** Opret bruger, ret profil, deaktivér/genaktivér med visning af åbne ansvar, matrixcelle med Ingen adgang / Se / Se og rette / Følg roller, Administrator kun på profilen | #99 / #103 |
| **Toplinje og Min profil:** klokke og profilbillede i toplinjen, eget billede på Min profil; **Ugens postmand** til højre på Min side med deltagelse på brugerprofilen og rotation, der gælder fra næste mandag | #102 / #105 |
| **Kostpriser i kundetilbud (kun Renewal):** valgfri kolonner med kostpris pr. stk. og i alt (USD) i Excel og PDF, med bekræftelse | #89 / #104 |

**Før afprøvning – vigtigt**
- **Brug en kopi af databasen.** Opdateringen ændrer ingen eksisterende brugere, roller, teams, undtagelser, billeder
  eller tilbud. Den gamle sektion "Brugere / medarbejdere" er væk – alt ligger under Indstillinger → Brugere og adgang → Brugere.
- **Ugens postmand:** den nuværende rækkefølge bevares. Alle ændringer (tilføj, fjern, deaktivér, omrokér) gælder fra
  **næste mandag** – denne uges postmand ændres aldrig. Også den første postmand i en helt ny opsætning starter næste mandag.
  Stod en deaktiveret kollega i rækkefølgen fra v1.36.0, beholder ugen den postmand, v1.36.0 viste; fra næste mandag
  springes deaktiverede over (engangsoverførsel ved første start, logget i aktivitetsloggen).
- **Kostpriser:** feltet er slået fra på alle eksisterende tilbud. Det skal slås til og bekræftes pr. tilbud.
- **En ny bruger** får ingen adgang, før en administrator giver den på profilen eller i Adgang.

**Hvad ejeren især bør afprøve** (kort vejledning på #115)
- Brugere og adgang → Brugere: opret, ret, deaktivér og genaktivér en testbruger; åbne ansvar; matrixcellens dropdown.
- Toplinjen: klokken og profilbilledet; Min profil med eget billede; Ugens postmand og ændring af rækkefølgen.
- Et Renewal-tilbud med og uden kostpriser i Excel og PDF.

**Data og migration:** én ny kolonne `quotes.include_cost` (standard: fra) og nye nøgler i `postman_settings`
(`pin_week`, `pin_id`, `rev`, `migrated_1361`). Ingen nye tabeller, intet slettes. `renewals.db` røres ikke af opdateringen.

**Afprøvet:** den fælles testkørsel og opdaterings-, pakke- og opgraderingskontroller fra v1.36.0 på Linux med
opdigtede data – se #115. Ikke afprøvet: Windows, fysisk Mac og rigtige data – det sker i ejerens afprøvning.

## v1.36.1 – Valgfri kostpriser i kundetilbud (#89, PR #104)
**Ejerens beslutninger 24-10-2026 (#89).**
- Under Tilbud og eksport findes fluebenet **"Medtag kostpriser"** (kun Renewal-tilbud). Det er **fra som standard**.
- Sættes det, spørger programmet: "Kostpriser bliver synlige i tilbuddet. Vil du fortsætte?" **Annullér = fra.**
- Mens valget er slået til, står der **"⚠ Kostpriser kommer med i Excel og PDF"** ved eksportknapperne.
- Valget **gemmes på tilbuddet** (med Gem/Opdater), indtil det slås fra. En **ny version arver** valget. En **kopi** til et
  andet kladdenummer **starter fra**.
- Med valget får **kundetilbuddet i Excel og PDF** to kolonner efter salgspriserne: **"Kostpris pr. stk. (USD)"** (net_usd
  / antal) og **"Kostpris i alt (USD)"** (net_usd). Ingen omregning, ingen DG-kolonne. Salgspriser, kurs, DG og totaler er
  uændrede. Uden valget findes kostpriserne slet ikke i filerne (heller ikke i skjulte kolonner eller faner).
- Navision-journalen er uændret. **EA-tilbud** kan aldrig få kostpriser – serveren afviser det.
- Aktivitetsloggen viser ændringen af "medtag kostpriser" på tilbuddet, og eksporten får "med kostpriser: ja/nej".
- **Data:** ny kolonne `quotes.include_cost` (standard 0). Eksisterende tilbud er uændrede (fra).

Tests: `tests/cost_price_test.py` (ny).

## v1.36.1 – Toplinje, Min profil og Ugens postmand fra brugerprofilerne (#102, PR #105)
**Ejerens ønsker og beslutninger 24-10-2026 (#102).** Bygger på PR A (#99).

**Toplinje**
- **Klokken** (notifikationer, #64) er flyttet fra Min side op i toplinjen. Listen, ulæst-tælleren og læs/ulæst/slet er
  uændrede.
- **Profilbillede** (eller initialer) for den valgte profil. Klik åbner **Min profil**. Båndet siger nu
  **"TESTSIMULERING – ikke login"** – det er fortsat ikke et login.

**Min profil**
- En almindelig bruger kan **kun ændre sit eget billede** (ejerens beslutning). Serveren bruger altid den valgte profils
  eget ID – et andet ID fra browseren ignoreres. Billedet gøres lille i browseren og gemmes kun lokalt.
- Samme billede bruges i toplinjen, på brugerprofilen og i Ugens postmand (initialer, hvis der intet billede er).

**Ugens postmand**
- Kortet står nu **til højre** øverst på Min side (under hovedet på smal skærm).
- **Deltagelse sættes på brugerprofilen**: "☑ Deltager i Ugens postmand" (kun administrator) med visning af de kommende
  uger før/efter. Billedet til postmandkortet skiftes også på profilen.
- Under Brugere og adgang → Ugens postmand ændres **rækkefølgen** med træk eller ↑↓ (samme resultat). De **kommende 8
  uger før → efter** vises før Gem; Annullér ændrer intet. **+ / −** folder kun indstillingerne sammen – funktionen og
  kortet kører videre. Startugen beregnes nu af programmet.
- **Regler (ejerens beslutning):** kun aktive deltagere; **alle ændringer gælder fra næste mandag**, og **denne uges
  postmand ændres aldrig**; næste uge er personen efter denne uges postmand i den nye rækkefølge (er denne uges postmand
  selv fjernet: den første efter vedkommendes gamle plads); nye deltagere kommer nederst; deaktivering følger samme regel;
  ingen deltagere = ingen postmand, én deltager = samme person hver uge. **Første opsætning: den første postmand starter
  også næste mandag.**
- Hver ændring står i aktivitetsloggen. En forældet kladde (en anden har gemt imens) afvises (409).

**Data:** ingen ny tabel (`employee_photos`, `postman_rotation`, `postman_settings` genbruges; nye nøgler `rev`, `pin_week`,
`pin_id`). Den nuværende rotation og startuge bevares ved opdateringen.

Tests: `tests/postman_rotation_test.py` (ny) · `tests/postman_ui_test.py` (omskrevet, nu i `ci`).

## v1.36.1 – Samlet brugeradministration (#99, PR #103)
**Ejerens feedback efter test af v1.36.0 og beslutninger 24-10-2026 (#99).** Al brugeradministration ligger nu ét sted:
Indstillinger → Brugere og adgang → **Brugere**. Den gamle sektion "Brugere / medarbejdere" nederst er fjernet, når alle
dens funktioner var flyttet.

**Brugere**
- **+ Opret bruger** (navn, initialer, aliaser). Den nye bruger får ingen teams, roller eller adgang. Giv adgang bagefter på
  profilen eller i Adgang. Også før den første administrator kan en bruger oprettes i tabellen til første administrator.
- På profilen (sidepanelet):
  - **Ret navn, initialer og aliaser**;
  - **Åbne ansvar** (subscriptions, åbne fornyelseslinjer, tilbud, der ikke er booket, åbne gentegningskladder, Ugens
    postmand). De vises kun – intet omfordeles eller blokeres automatisk (#30 er ikke afklaret);
  - **Overdrag subscriptions** til en aktiv bruger (samme handling som før);
  - **Deaktivér bruger…** / **Genaktivér bruger…** med bekræftelse. Deaktivering er ikke sletning: historik og ansvar
    bevares, og profilen kan ikke længere vælges. Den sidste aktive administrator kan ikke deaktiveres.
- Filteret Aktive / Inaktive / Alle.
- **Navne fra data uden bruger** (PMC-arket, Subscriptions, tilbud): knyt navnet til en bruger som alias, eller opret en ny bruger.

**Adgang (matrix)**
- Klik på en celle for en bruger: en dropdown med **Følg roller**, **Ingen adgang**, **Se** og **Se og rette** (kun hvor
  funktionen kan rettes). Et valg bliver en **personlig undtagelse med årsag** – en rolle ændres aldrig skjult. "Følg roller"
  fjerner undtagelsen. Alt går gennem kladden → før/efter → Gem/Annullér.
- Niveauerne hedder overalt Ingen adgang / Se / Se og rette. "alt" hedder nu **Administrator**.
- **Administrator** styres kun på brugerprofilen og kræver en bekræftelse. Administratorens celler er låst.
- Import, eksport, sletning og administratorhandlinger kan fortsat ikke tildeles.

**Sikkerhed:** Opret/ret/deaktivér kræver administrator (serveren kontrollerer) og står i aktivitetsloggen. En ændring af en
profil gør en åben adgangskladde forældet, så Gem afvises (409), indtil siden er genindlæst.

**Data:** ingen ny tabel. En ny bruger registreres i den nye adgangsmodel (`access_users`) uden roller, og de gamle
kolonner sættes til ingen teams og ingen adgang (også efter genstart og i en ældre version). Åbne ansvar findes med samme
regel for store/små bogstaver (også æ/ø/å) som overdragelsen. Ingen eksisterende data ændres ved opdateringen.

Tests: `tests/user_admin_ui_test.py` (ny) · tilpasset: `tests/access_ui_test.py`.

# v1.36.0 – samlet pakke (24-10-2026)
**Testpakke til ejerens afprøvning (#96).** Bygger oven på v1.35.3-pakken og indeholder v1.35.4 og v1.36.0. Ejeren
afprøver pakken på Windows med en **kopi** af de rigtige data, før den udleveres til teamet.

| Version | Indhold | Issue / PR |
|---|---|---|
| v1.35.4 | "Fornyelseskurv" hedder nu **Gentegningskladde**; nye numre GK-, eksisterende FK- bevares; feltet "Navision-kladdenummer" | #73 / #90 |
| v1.36.0 | **Brugere og adgang:** teams, roller og personlige undtagelser – model og server (del A) og den nye side under Indstillinger (del B) | #55 / #92 og #94 |
| (kun udvikling) | Fælles testkørsel lokalt og på GitHub – kommer ikke med i pakken | #70 / #72 |

**Før afprøvning – vigtigt**
- **Brug en kopi af databasen.** Ved første start flyttes alle brugeres rettigheder til den nye model (teams, roller og
  undtagelser). Programmet kontrollerer for hver bruger, at adgangen er præcis den samme som før, før noget gemmes.
  Passer bare én ikke, ændres intet, og de gamle regler bruges videre (fejlen vises under Brugere og adgang).
- **Hvor nogen havde tilpassede flueben**, bliver de til synlige personlige undtagelser med årsagen "Overført fra
  tilpassede flueben ved v1.36.0". Listen står nederst på Indstillinger → Brugere og adgang.
- **Tilbage til en ældre version** (gendannelse eller manuel nedgradering): den ældre version læser de gamle felter, som
  den nye version holder opdateret efter hver gemning – så adgangen er den samme. Ændringer, der laves i den ældre
  version, gælder, og de afstemmes én gang ved næste start af v1.36.0. Lykkes det ikke, bruges den ældre versions adgang,
  og rettigheder kan ikke ændres, før en senere start lykkes.
- **Gentegningskladder:** nye kladder får numre med GK- (fx GK-00003). Eksisterende FK-numre ændres ikke, og rækken
  fortsætter efter det højeste nummer. Søgning finder begge.

**Hvad ejeren især bør afprøve** (kort vejledning følger med pakken i #96)
- Indstillinger → Brugere og adgang: at hver kollega har den samme adgang som før; roller, personlige undtagelser med
  årsag, før/efter, Gem, Annullér og Fortryd; teamkort med træk og knapper; adgangsmatrixen.
- Gentegningskladder: eksisterende FK-numre, en ny kladde med GK-nummer og søgning.
- Et almindeligt tilbud og en booking fra start til slut.

**Data og migration:** nye tabeller `access_teams`, `access_roles`, `access_members`, `access_user_roles`,
`access_exceptions` og `access_users` samt indstillingerne `access_model`, `access_rev` og flytningsrapporten. Intet
slettes; `employees.teams/perms` bevares og holdes opdateret. Gentegningskladder: ingen ændring af tabeller, kun af numre
for nye kladder og af tekster. `renewals.db` røres ikke af opdateringen.

**Afprøvet:** den fælles testkørsel (57 tests, også browsertests) og opdaterings-, pakke- og opgraderingskontroller på
Linux med opdigtede data – se #96. Ikke afprøvet: Windows, fysisk Mac og rigtige data – det sker i ejerens afprøvning.

## v1.36.0 – Brugere, teams, roller og adgang (#55, PR #92 og #94)
**Del B – siden Indstillinger → Brugere og adgang** (erstatter den tidligere tabel med flueben):
- **Tre faner med samme data:** *Brugere* (søgning, filter på team og status, liste med teams, roller, undtagelser og
  administrator), *Teams* (teamkort med medlemmer) og *Adgang* (matrix over brugere eller roller × funktioner, med tekst og farve).
- **Sidepanel pr. bruger:** teams, roller, personlige undtagelser (altid med årsag), effektiv adgang med forklaring
  ("rolle: …", "personlig undtagelse (årsag: …)", "ingen rolle giver adgang") og de seneste ændringer fra aktivitetsloggen.
- **Kladde → før/efter → Gem eller Annullér.** Alle ændringer samles i en kladde. Før Gem vises, hvem der får mere eller
  mindre adgang. Annullér og "Fortryd sidste" ændrer intet. Har en anden gemt imens, afvises Gem med "genindlæs".
- **Træk-og-slip og knapper giver det samme.** Træk en person til et team (tilføj medlemskab) eller en rolle til en person
  (tildel rolle). Det samme kan gøres med vælgerne. Træk til et andet team spørger "Tilføj" (standard) eller "Flyt" (med
  eller uden rolleskift). "Fjern fra team" spørger, om teamets roller skal beholdes.
- **Roller og teams:** administratoren kan oprette og rette roller ud fra de eksisterende funktioner og oprette nye teams
  (uden egne visninger). Import, eksport, sletning og administration vises med den nuværende regel og kan ikke tildeles.
- Tastatur (faner med piletaster, Enter åbner, Escape lukker) og smalle skærme (375 px). Den gamle tabel bruges kun til at
  vælge den første administrator.
- Tests: `tests/access_ui_test.py` (med server, tom database).

**Del A – model og server:**
**Issue #55, ejerens beslutninger 23-10-2026.** Del A af to (del B er den nye side "Brugere og adgang"). `VERSION` sættes
først, når begge dele er godkendt til pakning.
- **Team, rolle og undtagelse er adskilt.** At være med i et team giver ingen adgang i sig selv. Adgang kommer fra roller
  (pakker af rettigheder) og personlige undtagelser (én funktion for én person, altid med årsag). Administrator må alt.
- **Startroller** = de hidtidige forvalg: Renewal-medarbejder, EA-medarbejder og Teamansvarlig (Renewal/EA – samme
  rettigheder som medarbejderrollen, kun en markering).
- **Alle beholder præcis samme adgang.** Ved første start flyttes hver medarbejder: teams bliver medlemskaber, teamets
  rolle gives, og tilpassede flueben bliver synlige undtagelser. Programmet kontrollerer for hver medarbejder, at
  adgangen er den samme, før noget gemmes – ellers ændres intet, og de gamle regler bruges videre. En medarbejder, der
  oprettes senere, følger de gamle regler (som i dag: Renewal), indtil næste start eller ændring.
- **Den nuværende side under Indstillinger → Brugeradministration virker som før** – den skriver nu i den nye model.
- **Nyt på serveren** (bruges af del B): oversigt, forhåndsvisning (før/efter pr. bruger, gemmer intet) og gem (alt eller
  intet; "ændret af en anden – genindlæs", hvis en anden har gemt imens; undtagelse uden årsag afvises; den sidste
  administrator kan ikke fjernes; alt logges med før/efter i aktivitetsloggen).
- **Ikke tildelbart endnu:** import (kun administrator), eksport (følger "se") og sletning (ansvarlig/administrator).
  Mange lister og søgninger kontrolleres stadig kun i menuen (#27).
- **Efter en nedgradering** (gendannelse af en ældre pakke) gælder rettighederne fra seneste gemning: den effektive adgang
  skrives også i de gamle felter, så en ældre version giver præcis samme adgang. Den ældre version kender ikke nye teams uden
  moduler eller rollerne og viser en bruger, hvis rolle er rettet, som "tilpassede flueben".
- **Tilbage til den nye version igen:** ændringer, der er lavet i den ældre version, gælder. De afstemmes én gang ved
  opstart og logges. Lykkes afstemningen ikke, gælder den ældre versions adgang for alle, og rettigheder kan ikke ændres,
  før en senere opstart lykkes. Et forsøg på at gemme viser forklaringen (og oversigten `/api/access` viser fejlen).
- Tests: `tests/access_model_test.py` · med server (tom database): `tests/access_model_http_test.py`.

## v1.35.4 – Gentegningskladde i stedet for fornyelseskurv (#73, PR #90)
**Issue #73, ejerens beslutninger 23-10-2026.** Kun navne og tekster – ingen ændring af regler, data eller Navision-eksport.
`VERSION` sættes først, når versionen er godkendt til udlevering.
- **Gentegningskladde:** mellemleddet, der hed "fornyelseskurv", hedder nu **Gentegningskladde** i hele brugerfladen
  (menu, siden "Gentegningskladder", dialogen "Flyt til gentegningskladde", knapperne, fejlbeskeder, notifikationer,
  aktivitetsloggen og Excel-kolonnen). Arbejdsgangen er Gentegningskladde → Tilbud → Booking.
- **Navision-kladdenummer:** feltet "Navision Gentegningskladde nummer" på Renewal-tilbuddet hedder nu
  **Navision-kladdenummer**. Kun teksten er ændret – feltet, data og Navision-eksporten er de samme.
- **Nye numre: GK-** + fem cifre. Eksisterende FK-numre ændres aldrig. Nummerrækken er fælles: et nyt GK-nummer
  fortsætter efter det højeste eksisterende FK- eller GK-nummer, og intet nummer genbruges. Søgning finder begge.
- **Bevaret af hensyn til bagudkompatibilitet:** tekniske navne (`baskets`, `basket_lines`, `/api/baskets…`, kolonner,
  hændelsestyper som `basket_created` og behandlingen `in_basket`) og de faste beskeder i databasens beskyttelsesregler.
- Tests: `tests/gk_terms_test.py` · med server (tom database): `tests/gk_terms_ui_test.py`.

# v1.35.3 – samlet pakke (23-10-2026)
**Testpakke til ejerens afprøvning.** Bygger oven på v1.35.0-pakken og indeholder v1.35.1–v1.35.3. Ejeren afprøver
pakken på Windows med en kopi af de rigtige data, før den udleveres til teamet.

| Version | Indhold | Issue / PR |
|---|---|---|
| v1.35.0 | Samlet pakke med v1.31.0–v1.35.0 (fornyelseskurve, bookinglås, QS-import, frister, annullér booking) – se nedenfor | #79 |
| v1.35.1 | Tydeligere koblingsresultat i tilbud, "Ny dækning" (Line Type NEW) og eksport til Excel | #80 / #81 |
| v1.35.2 | Søgning i Subscriptions-overblikket finder subscriptions i alle tidsvinduer (også kun fra Cisco) | #82 / #83 |
| v1.35.3 | Forsiden (Min side) er hurtigere – samme tal, mindre unødvendigt arbejde | #84 / #86 |

**Før afprøvning – vigtigt**
- **Brug en kopi af databasen.** Har installationen ikke kørt v1.35.0 før, gemmer første start aktiveringsdatoen for
  behandlingsfristerne én gang og for altid (se v1.35.0 nedenfor).
- **Første start hver dag tager længere tid** med en stor database (målt ca. 40 sek. ved 1,7 GB på Linux), fordi
  programmet tager den daglige sikkerhedskopi, før det svarer. Det er ikke forsiden, der er langsom. Anden start samme
  dag er hurtig. (Forslag om at tage kopien i baggrunden: issue #84 – ikke en del af denne pakke.)
- **PMC-siden hentes ved første besøg** i stedet for ved hver opstart. Første besøg på PMC-siden kan derfor tage nogle
  sekunder med fuld datamængde (målt ca. 9 sek.).

**Hvad ejeren især bør afprøve**
- Forsiden: tid fra programmet er åbent, til Min side viser tal – første og anden gang. Mål: hovedindhold inden for
  2 sek. og hele siden inden for 5 sek. (et mål, ikke en garanti).
- Subscriptions-overblikket: søg på en subscription, der kun findes hos Cisco, og som fornyes om mere end 12 måneder.
- Tilbud: gem et CCW-R-tilbud med NEW-linjer og se koblingsresultatet og Excel-eksporten.

**Data og migration:** ingen nye tabeller eller kolonner siden v1.35.0. Intet slettes eller overskrives, og
`renewals.db` røres ikke af opdateringen.

**Afprøvet:** de automatiske tests i `AGENTS.md` på Linux, også browsertests, på den samlede `main`. Ikke afprøvet:
Windows, fysisk Mac og rigtige data – det sker i ejerens afprøvning.

## v1.35.3 – Forsiden hurtigere (#84)
**Issue #84, ejerens godkendelse 23-10-2026.** Med syntetiske data på størrelse med teamets (830.000 Cisco-linjer) tog
Min side 54–77 sek. i browseren; efter rettelsen 1,6–2,5 sek. (Linux – ikke ejerens pc). Samme tal før og efter.
- PMC-arkets liste hentes først, når PMC-siden eller Indstillinger åbnes – ikke ved hver opstart. Fejler hentningen,
  prøver næste besøg igen.
- Med Fornyelsesoverblikket springer forsiden PMC-gennemløbet og EA-opslaget over alle Cisco-linjer over (resultatet
  blev ikke brugt). Med PMC-grundlaget (skiftedato frem i tiden) er beregningen uændret.
- Linjer uden tilbud og uden kurv slås ikke op mod tilbud og kurve – samme resultat som før.
- Tests: `tests/home_speed_test.py` · med server: `tests/home_speed_ui_test.py`.

## v1.35.2 – Søgning i Subscriptions-overblikket (#82)
**Issue #82, ejerens beslutning 23-10-2026.** En søgning i standardvinduet "I tidsvinduet" finder nu subscriptions i
alle tidsvinduer – også dem, der kun står i Ciscos data og fornyes mere end 12 måneder frem, mangler dato eller ligger
i historikken (samme regel som Fornyelsesoverblikket). Et bevidst valgt tidsvindue respekteres. Træffere uden for
tidsvinduet får et mærke ("Senere end 12 mdr.", "Uden dato", "Historik"), og tal og statuskort følger søgningen.
- Tests: `tests/subs_search_test.py` · med server: `tests/subs_search_ui_test.py cisco` og `… ark`.

## v1.35.1 – Tydeligere koblingsresultat og eksport til Excel (#80) (23-10-2026)
**Issue #80, ejerens ønske 23-10-2026.** `VERSION` sættes først, når versionen er godkendt til pakning. Ingen installationspakke.

- **Ciscos "Line Type" læses** fra CCW-R-tilbudsfilen (kolonnen findes på overskriften "Line Type"). Linjer med
  `NEW` er ny dækning – de er ikke en fornyelse og findes derfor ikke i Fornyelsesoverblikket. De kobles ikke, giver
  ingen advarsel og blokerer ikke booking. I tilbudstabellen står der "Ny dækning" ved linjen.
  En NEW-linje giver heller ikke "I gang", ansvarlig, overlap eller lås på en linje i Fornyelsesoverblikket med samme nummer.
  Har tilbuddet både en NEW- og en fornyelseslinje med samme nummer, holdes de adskilt: kun fornyelseslinjen afgør
  tilvalg, fravalg og booking – uanset rækkefølgen i filen.
- **Nyt vindue i stedet for den gamle pop-up** efter gem og før booking: én overskrift pr. årsag med antal (Ny dækning,
  Ikke fundet i Fornyelsesoverblikket, Usikker kobling, Tidligere fornyelse, Konflikter, Allerede booket (låst), Kan ikke bookes). Hver
  sektion forklarer, hvad det betyder, og hvad man kan gøre, og viser linjerne med instansnummer, serienummer, produkt,
  beskrivelse, Line Type og detaljer. Advarsler er foldet ud; ny dækning (kun til orientering) er foldet sammen.
- **"Eksportér til Excel"** i vinduet giver en fil med én række pr. linje (årsag, forklaring, hvad man kan gøre, numre
  og Line Type), så fejlene kan behandles. Kræver se-ret til Renewal-tilbud; eksporten logges i aktivitetsloggen.
- **Tilbudshistorikken** gemmer kun antal pr. årsag – ikke linjeoplysningerne.
- **Begrænsning:** Tilbud, der er gemt før v1.35.1, har ikke Line Type. Deres NEW-linjer vises stadig som "ikke fundet",
  indtil tilbuddet gemmes som ny version fra en ny CCW-R-tilbudsfil.
- **Låste linjer** (allerede booket) vises i samme vindue under "Allerede booket (låst)" med Excel-eksport. Bookingen er
  stadig blokeret – vinduet har kun "OK".
- Tests: `tests/link_report_test.py` · `tests/new_coverage_test.py` · med server (tom database): `tests/link_report_ui_test.py`.

# v1.35.0 – samlet pakke (23-10-2026)
**Første udleveringspakke siden v1.30.0.** Indeholder v1.31.0–v1.35.0. Ejeren afprøver pakken på Windows, før den
udleveres til teamet.

| Version | Indhold | Issue |
|---|---|---|
| v1.31.0 | Fornyelseskurve: saml linjer i kurve (FK-00001…), flyt/fjern, afslut/annullér/genåbn | #59, #62 |
| v1.32.0 | Første booking låser linjen; manuel Booket kræver årsag; "Ophæv manuel Booket"; alle linjer fravalgt | #63 |
| v1.33.0 | QS-import i PMC-feltet (forhåndsvisning, sikker kobling, serviceansvarlig og KAM) – se `QS_IMPORT.md` | #66 |
| v1.34.0 | Intern behandlingsfrist (tre måneder), forlængelse med årsag og 🔔 notifikationer på Min side | #64 |
| v1.35.0 | "Annullér booking…" til fejlbookede tilbud og annullerede Cisco-ordrer | #77 |

**Før afprøvning – vigtigt**
- **Brug en kopi af databasen.** Første start med v1.35.0 gemmer aktiveringsdatoen for behandlingsfristerne én gang og
  for altid (tilbud uden kendt oprettelsesdato regnes fra den dag; allerede overskredne frister får 21 dages overgang
  derfra). Afprøves pakken på den rigtige database, bliver testdagen installationens aktiveringsdato.
- Programmet tager som altid en sikkerhedskopi ved start og før opdateringen.

**Data og migration:** kun nye tabeller og kolonner (fornyelseskurve, frister, notifikationer, QS-data og annullering af
booking). Intet slettes eller overskrives, og `renewals.db` røres ikke af opdateringen.

**Afprøvet:** alle automatiske tests i `AGENTS.md` på Linux (også browsertests). Ikke afprøvet: Windows, fysisk Mac og
rigtige data – det sker i ejerens afprøvning.

**Detaljer pr. version** står herunder.

## v1.35.0 – Annullér booking (#77)
**Issue #77, ejerens beslutninger 23-10-2026.** Bygger på bookinglåsen (#63). `VERSION` sættes først, når versionen er
færdig og godkendt til pakning. Ingen installationspakke.

- Ny handling **"Annullér booking…"** på et booket tilbud (også efter Genåbn), når tilbuddets booking stadig låser linjer
  i den nuværende fornyelse. Til fejlbookinger og annullerede Cisco-ordrer. Hele tilbuddet eller udvalgte linjer.
- **Hvem:** alle med ret til at rette i Renewal-tilbud og Fornyelsesoverblikket (de samme, der må booke). Tjekkes på serveren.
- **Årsag påkrævet:** "Fejlbooket", "Cisco-ordre annulleret" eller "Andet" (med tekst).
- **Programmet spørger, hvad der skal ske med linjerne:** *Fravælg* med en fravalgsårsag fra den faste liste
  (`statuses.py`) eller *Tilbage til ikke behandlet* (Booket fjernes; derefter afgør de almindelige regler kategorien, fx
  kan tilbuddet, en kurv eller et andet tilbud give I gang). Ét fælles valg, som kan ændres pr. linje. Intet sker automatisk.
- **Intet slettes:** bookingposten markeres som annulleret med person, tid og årsag. Bookinglåsen forsvinder kun for de
  annullerede linjer, så de kan bookes i et andet tilbud. Er alle linjer annulleret, er tilbuddet ikke længere booket,
  får mærket "Booking annulleret" (med årsag), og en status "Godkendt", som bookingen satte, rulles tilbage. Tilbuddet kan bookes igen.
- **Kun nuværende fornyelse:** en booking fra en tidligere Cisco-periode kan ikke annulleres (vises som sprunget over).
- Oversigt før bekræftelse med kontrolnøgle (ændret imens → ny oversigt). Alt i én gemning med aktivitetslog
  ("Booking annulleret" på tilbuddet + statusskift pr. linje med årsag); fejler loggen, gemmes intet. Gentaget kald ændrer intet.
- Annullerede bookinger tæller ikke som bookinger i Min uges highlights og badges.
- **Efter gennemgang af PR #78:** (1) overblikkets aktualitet kontrolleres inde i skrivelåsen – kommer der en ny Cisco- eller
  PMC-import imellem, afvises annulleringen uden ændringer; (2) i dialogen markeres de linjer, hvis booking skal annulleres
  (umarkerede forbliver Booket og låst; ingen markerede = intet sker); (3) annullering sker kun fra tilbuddets nyeste version,
  og hver linjes log og tilbagerulning af "Godkendt" følger den version, der faktisk bookede.
- **Efter anden gennemgang af PR #78:** bekræftelsen er bundet til den booking, brugeren så i dialogen (kontrolnøglen dækker
  hele bookingen, også ved valg af enkelte linjer). Har en anden annulleret eller booket igen imens, afvises bekræftelsen,
  og dialogen viser den nye oversigt, som skal bekræftes aktivt.
- Beskederne ved låste linjer peger nu på "Annullér booking…".

**Data og migration:** nye kolonner `quote_line_sync.cancel_reason` og `quotes.booking_cancelled_at/_by/booking_cancel_reason`.
Intet slettes eller overskrives.

**Test:** `tests/cancel_booking_test.py` (uden server) og `tests/cancel_booking_ui_test.py` (med server, tom database).

## v1.34.0 – Behandlingsfrist, forlængelse og notifikationer v1 (#64)
**Issue #64, startgodkendt af ejeren 22-10-2026 (PR #61) med ejerens beslutninger øverst i #64.** Bygger oven på
leverance 3 (#63, PR #68). Versionsplan godkendt af ejeren 23-10-2026: v1.32.0 = #63, v1.33.0 = #66 (QS-import),
v1.34.0 = #64. `VERSION` sættes først, når versionen er færdig og godkendt til pakning. Ingen installationspakke.

**Intern behandlingsfrist – tre kalendermåneder**
- **Fornyelseskurv:** pr. linje fra lagt-i-datoen. Findes dagen ikke i måneden, bruges månedens sidste dag
  (30-11-2026 → 28-02-2027). Fristen gælder til og med fristdagen. Lagt-i-datoen ændres aldrig.
- **Tilbud:** pr. tilbud (alle versioner) fra den dokumenterede oprettelsesdato (den tidligste af versionernes
  datoer og aktivitetsloggens "Tilbud oprettet"/"Ny tilbudsversion"). Tilbudssiden og tilbudslisten viser entydigt, hvilken dato fristen regnes fra.
- **Udløbet frist:** linjen holder op med at tælle som I gang via netop den kurv/det tilbud – ens i overblik, kurvside,
  dashboard, eksport og Min side (samme `statuses.classify`). Intet skrives som status. Booket, Fravalgt, skrevne
  statusser, tilbudsnr. i PMC-arket og andre aktive kurve/tilbud gælder som før. Linjer, tilbud og historik bevares.
  Kurvsiden viser "Behandlingsfristen er udløbet – tæller ikke længere som I gang".
- **Samme linje i samme fornyelse beholder sin frist** (ejerens beslutning 23-10-2026): ved flytning, ved fjernelse og
  genplacering og ved tilføjelse til en anden kurv – også når fristen er udløbet. Ingen af dem giver tre nye måneder; kun
  aktiv Forlæng (årsag + aktivitetslog) gør fristen senere, og forlængelsen følger linjen. **Genåbning forlænger ikke.**
  En ny Cisco-periode er en ny fornyelse og starter forfra.
- Flyttes en linje til en kurv, hvor den allerede ligger, overføres en senere, allerede registreret frist (fx en aktiv
  forlængelse) til den eksisterende tilknytning – uden dublet og aldrig kortere. Planen viser overførslen før bekræftelse,
  og den står i aktivitetsloggen som "Behandlingsfrist overført ved flytning" i samme transaktion.
- Efter booking bevares Booket og bookinglåsen, også mens Cisco i nogle dage stadig viser den gamle udløbsdato.
- Den interne frist ændrer aldrig Ciscos kontrakt-/dækningsudløb, prisbeskyttelse eller tilbuddets/Cisco-quotens gyldighed.

**Eksisterende tilbud ved aktivering (ejerens beslutninger 22-10-2026)**
- Fristfunktionen aktiveres ved første start af den nye version. Aktiveringsdatoen gemmes én gang (`app_settings`).
- **Kendt oprettelsesdato:** fristen regnes fra den.
- **Ukendt oprettelsesdato:** fristen starter på aktiveringsdatoen og er registreret som "start: aktivering af
  fristfunktionen". Oprettelsesdatoen forbliver ukendt.
- **Allerede overskredet frist:** engangs-overgangsperiode på 21 dage fra aktiveringen, gemt særskilt. Den oprindelige
  frist bevares, og overgangen ligner ikke en forlængelse. Den ansvarlige får en tydelig besked (ellers "Uden ansvarlig").
  Efter overgangen tæller tilbuddet ikke længere som I gang, medmindre fristen aktivt forlænges.
- Start, kilde og overgang gemmes én gang og kan ikke ændres (databasen afviser det). Genstart, genindlæsning og senere
  opdateringer giver aldrig nye tre måneder eller en ny overgang.

**Aktiv forlængelse ("Forlæng frist…" på kurvsiden og tilbudssiden)**
- Forslag: tre kalendermåneder oven i den nuværende frist. Den nye dato skal ligge efter den nuværende frist og i
  fremtiden; ligger forslaget i fortiden, vælger brugeren selv en dato. Kort årsag er påkrævet. Redigeringsret kræves på
  serveren (overblikket for kurve, Renewal-/EA-tilbud for tilbud).
- Kurv: gælder kurvens aktuelle, uafsluttede linjer – ikke bookede, fravalgte eller tidligere perioder. En linje med en
  senere frist beholder den (en frist gøres aldrig kortere). Afsluttede/annullerede kurve skal genåbnes først.
- Tidligere og ny frist, årsag, person (sat af serveren) og tid skrives i aktivitetsloggen (`deadline_extended`) i samme
  transaktion. Fejler loggen, gemmes intet. To samtidige forlængelser: kun den første gennemføres (kontrol af den viste frist).

**Notifikationer – kun disse i første version**
- 21 dage før den interne frist for kurve og tilbud; 14 dage før Ciscos prisbeskyttelse (tilbuddets felt – udsættes ikke
  af en intern forlængelse); én besked om overgangsperioden. Én samlet besked pr. kurv/tilbud og dato (ikke pr. linje).
- Modtager: kurvens/tilbuddets ansvarlige, når navnet/initialerne svarer til en aktiv medarbejder – ellers den fælles
  "Uden ansvarlig"-liste. Kun beskeder for funktioner, profilen må se. Den fælles liste kan kun markeres/slettes af
  profiler med redigeringsret.
- **🔔 på Min side** med antal ulæste (egne + fælles liste). Læs, markér ulæst og slet ændrer kun beskeden – aldrig status,
  frister, bookinglåse, kurve, tilbud eller aktivitetsloggen. En slettet besked genskabes ikke. Ny frist gør det gamle
  varsel forældet; afsluttede/annullerede kurve og bookede/afsluttede/slettede tilbud giver ingen behandlingsvarsler.
- Oversete varsler vises ved næste start (programmet kører ikke, når det er lukket). Ingen mail, Teams, SMS eller push.

**Data og migration:** nye tabeller `quote_deadlines` og `notifications` og ny kolonne `basket_lines.deadline` (tom =
lagt-i + tre måneder). Intet slettes eller overskrives; eksisterende kurvtilknytninger får deres frist fra lagt-i-datoen.
Tag en sikkerhedskopi før opdatering som altid (programmet gør det også ved start).

**Kendte begrænsninger**
- Arkiverede tilbud giver ingen varsler (de tæller fortsat som i dag i statusreglen).
- Notifikationer beregnes, når programmet starter, og når klokken vises – ikke løbende i baggrunden.

**Test:** `tests/deadline_test.py` (uden server) og `tests/deadline_ui_test.py` (med server, tom database – testen
genstarter selv serveren med en simuleret dato via `CRM_TEST_TODAY`, som kun bruges af testene). `tests/deadline_move_ui_test.py`
(med server, tom database) kontrollerer fristoverførslen i flyttedialogen i browseren.

## v1.32.0 – Første booking låser (#63)
**Issue #63, startgodkendt af ejeren 22-10-2026 (PR #61) med ejerens beslutninger øverst i #63.** Ejeren har
23-10-2026 godkendt versionsplanen: v1.32.0 = #63, v1.33.0 = #66 (QS-import), v1.34.0 = #64. `VERSION` sættes først,
når versionen er færdig og godkendt til pakning (1.31.0 indtil da). Ingen installationspakke.

**Bookinglås**
- **Første booking låser** linjen for dens aktuelle fornyelsesperiode. En anden booking af samme linje i et andet tilbud
  afvises på serveren – også med overlap-bekræftelse. Beskeden peger på den oprindelige booking ("Booket i KL-… v1")
  og forklarer, at linjen skal fjernes eller fravælges i det andet tilbud. Den oprindelige booking ændres ikke.
- Samtidige bookingforsøg: kun ét lykkes (skrivelås). Samme tilbud kan bookes igen efter **Genåbn** (genåbning er ikke en
  annulleret booking, og låsen består).
- En **ny fornyelsesperiode** hos Cisco (mere end 30 dage, v1.23.0) frigiver låsen; den gamle periodes Booket står i
  periodehistorikken.
- Låsen vises med 🔒 i Fornyelsesoverblikket, på kurvsiden og som gråtonet linje i tilbudsredigeringen.

**Manuel Booket**
- Manuel Booket (rullelisten, massehandling, "Bekræft Booket" og PMC-arket) **kræver en årsag**. Den gemmes med person og
  tidspunkt i aktivitetsloggen og vises som "Manuelt markeret Booket – årsag: …" – uden opfundet tilbudsreference.
- **Eksisterende** Booket-markeringer (fra programmet eller PMC-arket) låser også. Mangler årsagen, står der "Tidligere
  manuel Booket – årsag ikke registreret". Årsager og personer opfindes aldrig.
- **Ophæv manuel Booket…** (ny knap i overblikket): redigeringsret og årsag er påkrævet. Kun en manuel markering kan
  ophæves – aldrig en tilbudsbooking. Status beregnes igen ud fra øvrige kilder: har PMC-arket en anden (ikke-Booket)
  status for perioden, følges arket; ellers bliver status tom, og tilbud, kurve og Servicetilstand afgør kategorien.

**Ændret adfærd (ejerens nyeste beslutning har forrang over v1.28.0):** en låst linje kan ikke længere skifte væk fra
Booket via rullelisten, massehandlingen eller "Følg PMC-arket igen". Før stod der i v1.28.0, at en booket linje rettes i
overblikket. Nu bruges "Ophæv manuel Booket" for manuelle markeringer; en tilbudsbooking kan ikke frigives i denne
leverance (uafklaret – bygges ikke). Skift mellem Booket-statusser (fx Booket → Booket til EOS) er tilladt.

**Alle linjer fravalgt:** Booket-handlingen kan gennemføres, når alle tilbuddets linjer er aktivt fravalgt. Tilbuddet får
slutstatus **Fravalgt** (ny tilbudsstatus), og kvitteringen siger tydeligt, at ingen linjer er booket. Linjerne forbliver
Fravalgt; ingen bookinglås, ingen bookingpost og ingen bookingomsætning.

**Rettelser efter gennemgang af PR #68**
- Et tilladt skift mellem Booket-statusser (fx Booket → Booket til EOS) bevarer tilbudsbookingens oprindelse og
  reference, så længe linjen ikke har forladt Booket siden bookingen. En tilbudsbooking kan derfor ikke ophæves via
  "Ophæv manuel Booket".
- Årsag og person til en manuel Booket hentes kun fra den aktuelle registrering i linjens nuværende periode. En årsag
  fra en tidligere fornyelse vises aldrig; mangler dokumentationen, står årsagen som ikke registreret.

**Data og migration:** ingen ny tabel og ingen datamigrering. Låsen udledes af eksisterende data: linjens Booket-status i
den aktuelle periode, tilbuddets bookingpost (`quote_line_sync`) og aktivitetsloggen (årsag). Hændelser:
`manual_booked_released` og `quote_all_declined`.

**Kendte begrænsninger**
- En markering, der kun står i PMC-arket (uden programmets forrang), følger arket: viser et nyt PMC-ark en anden status,
  vinder arket som i dag (v1.22.0), og låsen forsvinder. Markeringer sat i programmet beholder deres forrang.
- Frigivelse af en tilbudsbooking (fx en annulleret Cisco-ordre) er ikke bygget.

**Test:** `tests/booking_lock_test.py` (uden server) og `tests/booking_lock_ui_test.py` (med server, tom database).

## v1.31.0 – Fornyelseskurve (#59, #62)
**Issue #59.** Versionsplaceringen og denne afgrænsede første leverance er godkendt af ejeren 22-10-2026. Resten af
v1.31.0 (se nedenfor) kommer i senere leverancer. Ingen udleveringspakke endnu.

**Nyt:**
- **Flyt til fornyelseskurv** i Fornyelsesoverblikket: markér linjer, og læg dem i en ny eller en åben kurv.
- **Nummer:** `FK-` + fem cifre, fortløbende fra `FK-00001`. Et nummer bruges aldrig igen, og en kurv kan ikke slettes.
- **Siden Fornyelseskurve** (under Fornyelsesoverblik i menuen): liste og kurv med navn, ansvarlig, note og linjer.
  Kopiér serie-/instansnumre til CCWR. "Markér kundekonto" + "Flyt til anden kurv" giver en kundekonto sin egen kurv.
- **Flytning:** fra en bestemt kurv fjernes linjen kun fra den kurv. Fra overblikket er ingen kildekurv valgt på forhånd:
  brugeren vælger aktivt og ser, hvor linjerne tilføjes, fjernes og bevares, før der bekræftes. Ligger linjen allerede
  i målet, sker der intet (heller ikke ved dobbeltklik).
- **Status:** kurven skriver ALDRIG en status. En linje i en åben kurv tæller som **I gang** ("I fornyelseskurv"),
  medmindre den har en stærkere status – den eksisterende rækkefølge i `statuses.classify` gælder (Servicetilstand
  Fravalgt, Booket og en skreven status vinder). Fjernelse og flytning er aldrig et kundefravalg.
- **Samme regel overalt:** Fornyelsesoverblikket, dashboardet, Excel-eksporten (ny kolonne "Fornyelseskurv"), Min uge,
  prognose, PMC-arket og Min side.
- **Flere kurve:** en linje må ligge i flere kurve. Så vises en gul ⚠ med kurvnumrene ved musen over.
- **Nye perioder:** en kurvtilknytning hører til linjens fornyelse. Alle linjens tilknytninger i samme fornyelse har ét
  fælles anker (det første, linjen fik) – en flytning eller ny kurv flytter aldrig ankeret. Viser Cisco en ny periode
  (> 30 dage), giver den gamle tilknytning ikke I gang, og kurven viser det tidligere resultat fra periodehistorikken
  (eller "Ukendt – ikke registreret") – aldrig den nye periodes status.
- **Mangler Ciscos dato** (rettet efter gennemgang): linjen vurderes mod den senest kendte fornyelse blandt alle dens
  tilknytninger – også fjernede og i lukkede kurve. At fjerne eller lukke den nyeste tilknytning gør derfor aldrig en
  kendt, tidligere fornyelse aktuel igen, og en tidligere fornyelse kan ikke flyttes som aktuel. Kurvsiden og listen
  viser "ukendt Cisco-dato", så usikkerheden fremgår. Kommer datoen igen ved en ny import, er det Ciscos dato, der gælder.
- **Aktivitetslog og rettigheder:** alle ændringer logges på kurven og på linjen i samme transaktion som ændringen.
  Fejler loggen, rulles alt tilbage. At ændre kræver redigeringsret til Fornyelsesoverblikket; at se kræver se-ret.

**Leverance 2 – afslut, annullér og genåbn (#62, under gennemgang):** ejeren godkendte udviklingen 22-10-2026 efter
løsningsforslaget i PR #61, afsnit 3.4a, og versionsplanen "v1.31.0 = leverance 1 + 2".
- **Afslut kurv…:** dialogen viser de faktiske antal **efter** afslutningen, beregnet med den fælles statusforrang, som om
  kurven ikke længere giver I gang. Servicetilstand Fravalgt, Booket og skrevne statusser bevares, og et tilbud eller en
  anden åben kurv giver fortsat I gang. Tidligere fornyelser og linjer, der ikke længere findes, vises for sig.
  Årsag: "Færdig" eller "Andet" med tekst. Er der linjer, der hverken er Booket eller Fravalgt (eller som ikke længere
  findes), skal man sætte et flueben.
- **Annullér (oprettet ved en fejl)…:** samme beregning. Årsagen er altid "Oprettet ved en fejl" med en valgfri note.
  Kurven slettes ikke, og nummeret bruges aldrig igen.
- **Genåbn kurv…:** kræver en kort årsag. Kun tilknytninger, der ikke er fjernet eller flyttet, giver igen I gang – med
  deres oprindelige lagt-i-dato og periode. En tidligere fornyelse forbliver historik.
- **Regler:** afslutning og annullering skriver aldrig en status og aldrig et kundefravalg; tilknytningerne røres ikke.
  En afsluttet eller annulleret kurv kan ikke ændres (tilføj, fjern, flyt og ret afvises), og afsluttet ↔ annulleret
  kræver genåbning først. Samme handling igen (dobbeltklik) ændrer intet og skriver ingen hændelse.
- **Ændret imens:** bekræftelsen sender serverens kontrolnøgle med. Er noget ændret siden optællingen – også når totalerne
  er de samme – vises den nye optælling, og intet gemmes.
- **Liste:** filtrene Åbne / Afsluttede / Annullerede / Alle kurve. "Alle kurve" viste før kun de åbne – det er rettet.
- **Aktivitetslog:** `basket_closed`, `basket_cancelled` og `basket_reopened` på kurven i samme transaktion, med årsag,
  før/efter-tilstand og optælling. Fejler loggen, rulles alt tilbage. Ingen ny tabel og ingen datamigrering.

**Kommer i senere leverancer (ikke med her):** behandlingsfrist på tre kalendermåneder (ejerens seneste beslutning,
erstatter seks), forlængelse og notifikationscenter (#64); bookinglås, manuel Booket med obligatorisk årsag og Booket-handlingen ved alle linjer fravalgt;
Cisco-quoteimport og tilbud fra kurven (del 2, foreslået v1.32.0).

**Ved opdateringen:** to nye tabeller (`baskets`, `basket_lines`). Intet eksisterende ændres eller slettes, og ingen
status skrives.

**Test:** `tests/basket_test.py` og `tests/basket_close_test.py` (uden server) samt `tests/basket_ui_test.py` og
`tests/basket_close_ui_test.py` (med server, tom database).

# v1.30.0 – Fælles aktivitetslog: hvem gjorde hvad, hvornår (22-10-2026)
**Første etape af ejerens roadmap for fornyelsesarbejdsgangen (punkt 10) og issue #28.** Loggen er grundlaget for de
næste etaper: opgaver og ejerskab, kontrolpunkter, risiko og "Mine næste handlinger". Ingen eksisterende regler ændres.
Bygger oven på v1.29.0 (Mac-version) og installeres som almindelig opdatering fra v1.28.0 eller v1.29.0.

**Det registreres nu – med person, tidspunkt, før og efter:**
- Status og kommentar i Fornyelsesoverblikket og PMC-ark-visningen, "Følg PMC-arket igen" og afviste Cisco-signaler.
  En massehandling giver én hændelse pr. linje med en fælles reference.
- Subscriptions: status, note og ansvarlig (agent) samt overdragelser.
- Tilbud: oprettet, opdateret (sammendrag: DG, valuta, total, antal til- og fravalgte linjer, ansvarlig, status), ny
  version, status, ansvarlig, arkiv og papirkurv.
- Importer (CCW-R, PMC-ark, subscription-ark, EA-fil – filnavn, antal og en kontrolsum af filen) og eksporter
  (Fornyelsesoverblik, Kundeoverblik, KAM-pakke, EA-kandidater, kundetilbud, Navision-journal).
- Kundekort, aliaser, kontaktpersoner (kun rolle – ikke navn eller e-mail), koncernstruktur, kvartalsmål, EA-vurderinger,
  indstillinger, medarbejdere, teams og rettigheder.

**Sådan virker det**
- **Personen sættes af programmet** ud fra profilskifteren. Browseren kan ikke sende et andet navn. Profilen er stadig en
  **testsimulering, ikke et login**, og står derfor som "Bo · testprofil".
- **Ændringen og hændelsen gemmes samtidig** for linjer, PMC-linjer, subscriptions, tilbud og rettigheder: enten gemmes
  begge, eller ingen af dem. Øvrige hændelser (import, eksport, kunder, mål, indstillinger) skrives lige efter, at
  ændringen er gemt.
- **Loggen kan kun tilføjes til.** Databasen afviser ændring og sletning, og hver hændelse forsegles med den forriges
  kontrolsum. "Kontrollér loggen" viser, om noget er ændret uden om programmet.
- **🕘 Historik** på hver linje i Fornyelsesoverblikket, hver subscription og hvert tilbud (alle versioner). Den kan ses af
  alle, der må se linjen, subscriptionen eller tilbuddet.
- **Indstillinger → Aktivitetslog** (kun administrator): hele loggen med søgning på kunde, nummer, person, hændelse og
  datoer.

**Ældre data:** Ændringer fra før v1.30.0 er ikke registreret med person. Statusskift fra de gamle tabeller vises som
"Ikke registreret (før v1.30.0)", og lukkede perioder vises som automatiske hændelser. Der opdigtes ingen personer eller
tidspunkter. Opdateringen ændrer ingen eksisterende data. Den tilføjer kun de to nye tabeller.

**Besluttet af ejeren 22-10-2026 (#28):** Kun administratoren ser hele loggen. Intet slettes, indtil Atea
fastsætter en opbevaringstid.

**Rettet efter gennemgang (ChatGPT, 22-10-2026):**
- Før/efter gemmes med hele teksten (kommentarer op til 3.000 tegn). Lange tekster kan foldes ud i historikken. Store
  detaljer gemmes altid som gyldige data med en markering, hvis de er forkortet.
- "Kontrollér loggen" læser fra ét øjeblik i databasen, så en samtidig gemning ikke giver falsk alarm.
- Opdatering af et tilbud logger alle ændrede felter – også prisbeskyttelse, debitornummer, kunde, kurs og sprog – og
  kun dem.
- Overdragelse af subscriptions logges som én hændelse pr. subscription (før, efter, periode, fælles reference) i samme
  transaktion som overdragelsen.

**Tilbud → Fornyelsesoverblik (v1.28.0) logges også:** opdateret med v1.28.0. Status og kommentar logges ét sted – i den
fælles skrivevej, som både fluebenet, masseændring og Renewal-tilbud bruger. Fravalg fra et tilbud ("Fravalgt i tilbuddet"),
booking ("Tilbud booket") og genvalg ("Valgt til igen i tilbuddet") står på linjerne med tilbuddets reference (fx
"KL-1001 v2"). Et genvalg logges som én hændelse, også når det både gendanner status og følger PMC-arket igen.
Booking og genåbning står også på tilbuddet ("Tilbud booket", "Tilbud genåbnet"). Personen er den, der gemmer, booker
eller genåbner – ikke tilbuddets ansvarlige. Tilbuddets egen historik fra v1.28.0 bevares.

**Ikke med endnu:** opgaver, kontrolpunkter, risiko og forsidens handlinger (næste etaper, se ROADMAP). Profilen er
stadig ikke et login (#31).

# v1.29.0 – Mac-version: samme program på Windows og Mac (22-10-2026)
Issue #52. Ét fælles program og én fælles ZIP til Windows og Mac. Ingen ændringer i forretningslogikken eller databasen.
Bygger oven på v1.28.0 og installeres som almindelig opdatering fra v1.28.0. Versionsplan godkendt af ejeren 22-10-2026.
De udleverede Mac-testpakker "v1.28.0" og "v1.28.1" (bygget fra `3728e7e`) var kun testpakker – ikke udgivelsen v1.28.0.
**Test på fysisk Mac (22-10-2026):** programmet er installeret, startet og brugt på en kollegas Mac (testpakke v1.28.0). ZIP-opdatering, backup, PDF, Safari og Intel-Mac er ikke særskilt bekræftet.
**Opdatering på Mac er derfor endnu ikke understøttet til almindelig brug** (gennemgang af PR #53): vejledningen og
Indstillinger → System og opdatering siger det tydeligt, og på Mac kræver serveren en særskilt bekræftelse af, at det er en
test med testdata. Uden den afvises opdateringen, før noget er ændret. Windows er uændret. Markeringen fjernes, når
opdatering, genstart, databevarelse og gendannelse er afprøvet på en rigtig Mac.

- **Start på Mac:**
  - `START_MAC.command` (dobbeltklik) finder Python 3.10+: først programmets eget miljø (`.venv`), derefter python.org/Homebrew.
    macOS' egen Python 3.9 afvises.
  - Viser Mac-type (Apple Silicon/Intel) og Python-version.
  - Åbner bare browseren, hvis programmet allerede kører.
  - Mangler Python, vises en dansk besked med link til python.org.
- **PDF på Mac:** `INSTALL_PDF_MAC.command` installerer reportlab i et lokalt Python-miljø i programmappen (`.venv`). Mac'ens
  Python ændres ikke. Beskeden ved manglende PDF-modul nævner den rigtige fil for styresystemet.
- **Pakke og opdatering:**
  - Mac-startfilerne pakkes som eksekverbare og med Unix-linjeskift, også hvis pakken bygges på Windows (`.gitattributes`).
  - Opdateringen bevarer rettighederne.
  - Programmet gør selv startfilerne eksekverbare ved start.
  - På Mac startes opdateringen i egen session, så den ikke stoppes, når Terminal-vinduet lukker. Programmet genstartes
    bagefter via `START_MAC.command` i et nyt Terminal-vindue.
  - `.venv` er aldrig i pakken og røres ikke af opdateringen.
  - Alle filer i pakken er markeret som Unix-filer, så Mac'ens udpakning læser rettighederne – også når pakken bygges på Windows.
  - Nødvejledningen (`OPDATERING_FEJLEDE_LÆS_MIG.txt`) og beskeden ved en låst fil følger styresystemet: Windows uændret;
    Mac nævner Terminal-vinduet, Finder, iCloud Drive og `START_MAC.command`.
- **Windows er uændret:** samme start (`START_WINDOWS.bat`), samme opdatering (ny procesgruppe) og samme valutakursmetoder.
- **Valutakurs på Mac:** Python med macOS' certifikater (truststore). Windows-metoderne curl.exe/PowerShell bruges kun på Windows.
- Ny vejledning: `MAC_INSTALLATION.md` (installation, godkendelse i macOS første gang, opdatering og testvejledning).
- Tests:
  - `tests/mac_compat_test.py` (pakke, rettigheder, opdatering, genstart, valg af Python, start via `START_MAC.command`),
  - `tests/export_test.py` med server (Excel og PDF).
  - Hele testsættet er kørt med Python 3.10 (Mac-minimum) og 3.13.

# v1.28.0 – Renewal-tilbud → Fornyelsesoverblik: I gang, Fravalgt, Booket og Genåbn (22-10-2026)
**Issue #50.** Bygger på v1.27.0 (#42: ens kategorisering) og v1.24.1 (#20: fravalgte linjer i Navision-udtrækket).
Versionsplan godkendt af ejeren 22-10-2026: v1.28.0 (denne) → v1.29.0 (Mac, PR #53) → v1.30.0 (aktivitetslog, PR #57).
De tidligere udleverede Mac-testpakker "v1.28.0" og "v1.28.1" var kun testpakker og er ikke denne udgivelse.
Installeres som almindelig opdatering fra v1.27.0. Ingen data slettes.

**Når et Renewal-tilbud gemmes**
- **Tilvalgte linjer** er **I gang** i Fornyelsesoverblikket (som i #42). Der skrives ingen status – programmet sætter
  aldrig "Tilbud sendt" på en kladde.
- ~~**Fravalgte linjer** får status **"Kunden har fravalgt"** (kategorien Fravalgt) med det samme~~ – **erstattet i
  v1.37.0 (#74):** et fravalg i et ubooket tilbud er foreløbigt og bliver først Fravalgt ved booking (se v1.37.0).
  Fravalgte linjer kommer stadig med i Navision-udtrækket med "Fravalgt" i kolonne Q.
- **Tilbudsreferencen** vises på linjerne i Fornyelsesoverblikket (også de fravalgte) og åbner tilbuddet med et klik.
  ⚠ vises, når linjen er med i flere tilbud.
- **Ansvarlig (ejerens beslutning 22-10-2026):** tilbuddets ansvarlige (ikke den, der gemmer) bruges **kun som sidste
  udvej**: når hverken PMC-arket (Service Ansvarlig), samme Cisco-konto, samme koncern eller kundekartoteket giver en
  ansvarlig. Eksisterende ansvarlige ændres aldrig. Ligger tilbuddet i papirkurven, er linjen uden ansvarlig igen.
- Brugeren får en kort besked om, hvad der skete: antal Fravalgt/I gang, og linjer, der ikke kunne kobles sikkert,
  eller som er i konflikt.

**Booket** (knap ved siden af "Åbn" i tilbudsoversigten og knap i tilbuddet – samme handling på serveren)
- Viser først, hvad der vil ske: hvilke tilvalgte linjer bliver Booket, hvilke allerede er Booket, og hvilke ikke kan
  bookes (fx ikke fundet, flere linjer med samme nummer, fravalgt i Navision, Fravalgt-status, forlænget hos Cisco).
- Findes linjerne også i et andet tilbud, skal medarbejderen aktivt bekræfte overlappet. Det andet tilbud ændres ikke.
- Kun sikkert koblede, **tilvalgte** linjer får status **Booket** for den aktuelle fornyelsesperiode. Fravalgte linjer
  forbliver Fravalgt (**v1.37.0:** fravalgte linjer *bliver* Fravalgt ved bookingen). Booket er en status – ikke dokumenteret bookingomsætning (ingen bookingdato eller -beløb opfindes).
- Tilbuddet får status **Godkendt** og registreres som booket (hvem og hvornår). Godkendt = kunden har sagt ja; Booket
  er registreringen oven på. Der er ingen ny konkurrerende status.
- Kun tilbuddets nyeste version kan bookes. Et booket tilbud kan ikke bookes igen (dobbeltklik er sikkert).
- **Booket tilbud** vises grønt i oversigten, og øverst i tilbuddet står en grøn Booket-boks. Tilbuddet kan stadig
  åbnes og eksporteres. Opdatering, ny version, statusskift og papirkurv kræver en aktiv bekræftelse og ophæver ikke
  bookingen.

**Genåbn tilbud**
- Alle med redigeringsadgang til Renewal tilbud må genåbne alle Renewal-tilbud (også andres). Kræver bekræftelse;
  hvem og hvornår gemmes, og historikken bevares.
- **Genåbning fjerner ikke Booket fra linjerne.** Skal en booket linje alligevel ikke fornys, ændres dens status i
  Fornyelsesoverblikket (som i dag, med statushistorik). Et genåbnet tilbud kan bookes igen; allerede bookede linjer
  tælles kun én gang.

**Genvalg, flere tilbud og perioder**
- Vælges en fravalgt linje til igen og gemmes, rulles netop tilbuddets eget fravalg tilbage (**v1.37.0:** gælder kun
  fravalg, der blev skrevet ved gem før v1.37.0 – bookingens fravalg fortrydes kun med "Annullér booking…"): en linje i PMC-arket følger
  igen det **aktuelle** PMC-ark (samme regel som "Følg PMC-arket igen"; kommentar og anden forrang bevares), andre linjer
  får deres status fra før fravalget. Der rulles kun tilbage, når statusloggen positivt viser, at linjens status stadig er
  tilbuddets egen ændring. Har nogen ændret status siden (også hvis teksten bagefter er den samme), har Cisco forlænget
  linjen, eller har PMC-linjen fået en ny nøgle (fx nyt kundenavn i arket), bevares status, forrang og historik. Beskeden
  efter gem viser, hvor mange genvalgte linjer der har beholdt deres status.
- Tilbud kobles til den overbliks-linje, de sikkert peger på. Samme enhed genkendes på tværs af tilbud, også når ét
  tilbud har instansnummeret og et andet kun serienummeret. Peger et nummer på flere hovedlinjer, er koblingen usikker:
  den giver hverken I gang, ansvarlig eller status, og den vises som usikker.
- Et fravalg overføres ikke, hvis linjen er tilvalgt i et andet aktivt tilbud – konflikten vises i stedet.
- Booket og andre Fravalgt-statusser ændres aldrig af et gem. Servicetilstand "Fravalgt" fra Navision har fortsat forrang
  (#42) og vises som konflikt på en tilvalgt linje.
- Hvert tilbud husker linjens fornyelsesperiode (Ciscos slutdato), da det blev gemt. Når Cisco forlænger linjen, hører
  tilbuddet til den tidligere periode: den nye periode arver hverken I gang, Booket eller ansvarlig fra det gamle tilbud.
  Den tidligere periodes Booket/Fravalgt flyttes til historikken som i v1.23.0 og tæller fortsat på sin egen dato.
- Kun hvert tilbuds nyeste version (uden for papirkurven) tæller. Arkiverede tilbud tæller med.
- Ny PMC-import ophæver ikke status fra tilbuddet (programmets forrang, v1.22.0).

**Rettigheder:** Booket kræver redigeringsadgang til både Renewal tilbud og Fornyelsesoverblik. Genåbn kræver
redigeringsadgang til Renewal tilbud. Uden adgang til Fornyelsesoverblikket gemmes tilbuddet, men fravalg overføres
ikke (det vises; **v1.37.0:** gem overfører aldrig fravalg). EA-team-tilbud er uændrede.

**Data:** nye tabeller `quote_periods`, `quote_line_sync` og `quote_events` (tilbudshistorik – kan kun tilføjes til) og
nye kolonner på tilbud (booket/genåbnet af og hvornår). Overblikket bygges én gang om efter opdateringen.
**Ved selve opdateringen** (ejerens beslutning 22-10-2026): linjer helt uden ansvarlig kan få ansvarlig fra et eksisterende,
sikkert koblet tilbud; tilbudsreferencer vises; I gang regnes kun fra hvert tilbuds nyeste version. Der skrives **ingen
status**: eksisterende tilbuds fravalg overføres først, når tilbuddet gemmes igen, og booking kræver, at nogen trykker
Booket.

Tests: `tests/quote_booking_test.py` · med server: `tests/quote_booking_ui_test.py`.

# v1.27.0 – Fornyelsesoverblik: PMC-funktioner, faste overskrifter og ens kategorisering (22-10-2026)
**Issue #42** – udvider og præciserer #18 (fire statuskategorier). #20 om Navision-udtrækket gælder fortsat.
Bygger oven på v1.26.3 (EA-test, sikrere opdatering og EA-import er med). Installeres som almindelig opdatering fra v1.26.2 eller v1.26.3.

**Fornyelsesoverblik**
- **Teamets fornyelsesdashboard** øverst: booket procent, til fornyelse, booket og mangler håndtering/booking – antal
  og kendte beløb – samt fordelingen på Ikke behandlet / I gang / Booket / Fravalgt. Følger de valgte filtre.
  Booket procent = bookede linjer / linjer til fornyelse (antal, ikke beløb), som i PMC-arkets dashboard.
  Standardvisningen tæller som Min uge: linjer, der er fravalgt i Navision, tæller med som Fravalgt (inden for 12 mdr.),
  selv om de er skjult i listen.
- **Nye filtre:** fra-/til-dato, udløber inden for 30/90/365 dage, EA (skjul/vis/kun EA) og søgning på tilbudsnr. –
  ud over kunde, produkt, serienummer, instans og ansvarlig. "Nulstil" rydder dem alle.
- **Markering og kopiering:** markér alle på siden, kopiér serienumre, kopiér instansnumre (de markerede), kopiér alle
  filtrerede instansnumre og eksportér de filtrerede linjer til Excel. Markeringen huskes på tværs af sider og holdes
  adskilt fra "alle filtrerede".
- **Faste kolonneoverskrifter:** rækken Kunde, Produkt, Serienummer … bliver stående ved lodret scroll og følger sin
  kolonne ved vandret scroll.
- **Nye kolonner:** Statuskategori, Tilbudsnr. (fra PMC) og Servicetilstand (E). "PMC" i Servicetilstand betyder, at
  linjen ikke er fundet i Navision – det er ikke en behandlingsstatus. Eksporten har de samme kolonner plus
  "Afledt status" og "Tilbudsbehandling".

**Ens kategorisering overalt (`statuses.classify`)**
1. Servicetilstand (E) = Fravalgt → altid **Fravalgt** (også selv om status er Booket eller der er et tilbudsnr.).
   Tilbudsnummeret bevares og vises.
2. Udfyldt status på kunden → den godkendte mapping fra #18.
3. Tom status + tilbudsnr. → afledt status "Tilbud sendt", kategori **I gang** (kildestatus overskrives ikke).
4. Tom status + tilbudsbehandling (gemt tilbud i programmet: i tilbud, sendt eller godkendt) → **I gang**.
5. Ellers **Ikke behandlet**.
- Bruges i Fornyelsesoverblik, PMC-dashboardet, Min side/Min uge, koncernoverblik, EA Opportunity Finder og
  PMC-assistenten. Tom eller ukendt servicetilstand behandles ikke som Fravalgt.
- **Ændret adfærd:** Booket + Fravalgt i Navision talte før som Booket. Nu tæller linjen som Fravalgt (#42, punkt 1).

# v1.26.3 – EA-import af den rigtige Account Mapping FY27-fil (22-10-2026, foreslået)
Rettelse til EA-testen efter ejerens import af den rigtige fil. Forhåndsvisningen viste 42 ukendte/manglende felter,
4 konflikter og 3 tvivlstilfælde. Intet var gemt. Kan installeres som almindelig opdatering fra v1.26.2.

- **Overskrifterne genkendes:**
  - Kontaktfelter (Service To Contact og End Customer Contact: navn, e-mail og telefon), Smart Account Name, Nyt deal ID fra
    Renewal Teaming Godkendt, End Date minus 18 måneder, Order Submitted Date, Renewal Manager Email og Exceptional Growth TF Eligible.
  - Kunde fokus, Status :: info, Status :: info2, Atea Netværk SA, EA Status og Agreement today.
  - I pipelineområderne tæller **Attack Prio** som type/fokus, så "mangler type/fokus" forsvinder, og muligheden får Attack Prio som fokus.
  - En kendt overskrift, der står to gange i samme tabel (fx "Info" og "Kommentar"), regnes ikke som ukendt. Værdien gemmes under sin overskrift.
- **Ufarlige bemærkninger skilles fra reelle problemer:**
  - Tomme skabelonrækker og afkrydsningsfelter uden kunde tælles kun ("22 tomme skabelonrækker … sprunget over – ufarligt").
  - Ukendte eller manglende kolonner i tomme tabeller (fx "Template overview") er ufarlige bemærkninger i en lukket liste.
  - Kun det, der påvirker importen, står i den røde liste "Skal ses før import" og skal bekræftes:
    - en ukendt kolonne **med indhold**,
    - et manglende nøglefelt i en tabel **med rækker**,
    - rækker med tekst uden for en tabel.
  - Hvert punkt forklares konkret (fx "Kolonnen har indhold i 12 række(r) (fx række 5) …").
  - En række med tekst, men uden kunde, nævnes stadig.
- **Flere aftaler på samme kunde bevares:**
  - Hver række i kundeoversigten (Account Mapping) gemmes som sin egen registrering med kilde: udløb, Next TF, Contract Status og
    rækkens øvrige felter.
  - Der skal ikke længere vælges én dato.
  - Felter, der varierer mellem rækker for samme kunde i samme tabel (fx Info pr. aftale), gemmes på den enkelte række og giver ingen konflikt.
  - Forskellige værdier fra forskellige faner, fx ansvarlig, er stadig en konflikt.
  - Ekstra kolonner, fx "Kommentar" ved siden af "Info", gemmes på hver række. Har kunden forskellige værdier på forskellige faner,
    vælges ingen i stilhed: alle værdier bevares med kilde.
  - En række uden aftaleoplysninger gemmes kun som egen registrering, når kunden har flere rækker i samme tabel. Ellers står
    oplysningerne på kunden som hidtil.
  - **Genimport:** en række genkendes kun på sit indhold, aldrig alene på placeringen i filen.
    - Helt ens indhold er samme registrering.
    - Har kunden en registrering med samme udløb, men andet indhold, vælger brugeren "samme" eller "ny" med begge rækkers
      oplysninger side om side, stillet op efter feltnavn (tomt, hvor en række mangler feltet).
    - De gamle oplysninger gemmes som tidligere versioner med kilde. Historikken bevares ved uændrede genimporter og gennem flere
      rettelser i træk (nyeste først) og kan ses i kundevisningen.
    - Er kunden selv i tvivl, vises spørgsmålet under valget "samme kunde".
    - Intet overskrives i stilhed.
  - **Koblingen til en aftale beregnes først ved importen**, efter kunde- og konfliktvalgene. Forhåndsvisningen viser kun et foreløbigt bud.
    - Koblingen sker via Subscription ID eller præcis én aftale for samme kunde med samme slutdato.
    - Ellers står den som "Kobling uafklaret" (med de mulige aftaler, hvis der er flere).
  - Kundevisningen viser rækkerne under "Rækker fra Account Mapping".
- **Forståelige dubletvalg:**
  - En mulig dublet viser begge rækker side om side: kunde, fokus, produktområde, ansvarlig, status, note og kilde. Forskelle er markeret.
  - Det gælder også mod en eksisterende mulighed i programmet.
  - Titlen er ikke længere blot "Mulighed".
- **Bevaret:**
  - Eksisterende data, manuelle kunder, noter, opgaver og manuelt ændrede felter.
  - Gamle kundeoplysninger om slutdato/Next TF fra tidligere importer slettes ikke.
  - Rækkerne fra Account Mapping tælles endnu ikke med i EA-forsidens tal for aftaleudløb (der tælles kun aftaler med Subscription ID),
    så intet tælles dobbelt.
- Tests: `tests/ea_fy27_import_test.py` og med server `tests/ea_fy27_ui_test.py`. Testfilen (`ea_demo.build_mapping_fy27`) har samme
  faner, sektioner og overskrifter som den rigtige fil, men kun opdigtede data.

# v1.26.2 – Sikrere ZIP-opdatering og profilskifteren kan altid nås (22-10-2026)
Samlet efter ejerens beslutning 22-10-2026: opdateringsrettelsen (#48) og profilrettelsen (#39, tidligere foreslået
som v1.25.2/v1.26.1). Leveres efter EA-testen v1.26.0. Fornyelsesoverblikket kommer separat som v1.27.0.

**Første installation af v1.26.2 er MANUEL** – den gamle opdateringskode (den, der fejlede med "Adgang nægtet")
bruges ikke. Rettelsen af opdateringen virker fra den næste opdatering *efter* v1.26.2.
1. Luk programmet (det sorte vindue). Sæt OneDrive på pause, hvis programmappen ligger i OneDrive.
2. Pak ZIP'en ud i en ny mappe (gerne uden for OneDrive, fx `C:\CiscoRenewals`).
3. Kopiér `renewals.db` (og `renewals.db-wal`/`-shm`, hvis de findes) samt mappen `backups` fra den NUVÆRENDE
   programmappe – aldrig fra en sikkerhedskopi – ind i den nye mappe. Kopiér, flyt ikke.
4. Start `START_WINDOWS.bat` i den nye mappe, og kontrollér, at der står v1.26.2, og at dine data er der.
5. Lad den gamle mappe og alle sikkerhedskopier stå, indtil alt virker.

**Opdateringen (issue #48)** – Opdateringen til v1.26.0 fejlede med "PermissionError: [WinError 5] Adgang nægtet" på
`assets\fonts`, fordi opdateringen slettede hele mapper. Det kan Windows afvise, når OneDrive, antivirus eller Stifinder
holder en fil åben. Gendannelsen fejlede på samme måde og gav op ved første fejl.

- **Mapper slettes ikke længere:** filerne overskrives én ad gangen.
- **Gentagne forsøg:** en kortvarig lås forsøges igen i ca. 10 sekunder, og en skrivebeskyttet fil gøres skrivbar først.
- **Forhåndskontrol:** alle filer, der skal udskiftes, kontrolleres, før noget ændres. Er en fil låst, stoppes opdateringen
  med en forståelig besked, og intet er ændret.
- **Sikkerhedskopi først:** de gamle programfiler (kun dem) kopieres til `<programmappe>_backup_<tid>`, før noget udskiftes. Fejler
  kopien, stoppes opdateringen uden ændringer.
- **Gendannelse:** fejler installationen, lægges de gamle filer tilbage. Gendannelsen giver aldrig op ved første fejl. Den
  forsøger alle filer, starter programmet igen og skriver, hvilke filer der evt. ikke kunne lægges tilbage. Den skriver
  også en vejledning, `OPDATERING_FEJLEDE_LÆS_MIG.txt`, i programmappen.
- **Resultatet vises i programmet:** en besked øverst ved start (med "OK, forstået") og under Indstillinger → System og
  opdatering. Databasen (`renewals.db`, -wal, -shm) og mappen `backups/` røres aldrig.
- **Programbackuppen indeholder kun programfiler** – aldrig `renewals.db`, -wal, -shm eller `backups/`. Databasens
  sikkerhedskopi laver programmet selv i `backups/` før opdateringen. Vejledningen advarer mod nogensinde at kopiere en
  database fra en sikkerhedskopi ind i programmappen, så nyere registreringer ikke kan gå tabt.
- Tests: `tests/update_runner_test.py` (fremprovokeret adgangsfejl under installation og gendannelse) og med server
  `tests/update_ui_test.py`.

**Profilskifteren (issue #39, fejl fra v1.25.0) og Ugens postmand (ejerens beslutning om #26)**

- Valgte man en testprofil uden adgang til Min side, forsvandt både Min side og profilskifteren, og man kunne ikke komme
  tilbage til administratorprofilen.
- **Rettet:** Profilskifteren står nu altid i det gule TESTSIMULERING-bånd øverst ("Skift profil") og under
  Indstillinger → Min profil – uanset hvad den valgte profil har adgang til. Skifteren på Min side virker som før.
- Det er fortsat en testsimulering, ikke et login. Rigtigt login (Entra ID) kommer før fælles drift (#31).
- **Ugens postmand vises kun på Renewal's Min side** – ikke på EA's Min side (ejerens beslutning 21-10-2026). Brugere i
  begge teams ser feltet, når de har valgt team Renewal. Dagens joke vises fortsat på begge.
- Test: `tests/teams_ui_test.py` vælger en profil uden adgang til noget og skifter tilbage via båndet og via Min profil.

# v1.26.0 – EA-test: kundeoverblik, muligheder, opfølgning og Excel-import (22-10-2026)
**Issue #32 – afgrænset test godkendt af ejeren 21-10-2026.** Faglige svar fra EA-teamet afventes; testen kan ændres, når de kommer.

- **Nyt menupunkt "EA-kunder (test)"** under CISCO EA TEAM:
  - **Forside:** "Mine" eller "Hele teamet" med fem tal – kunder, True Forward inden 90 dage, aftaleudløb inden 18 mdr.
    (foreløbigt testvindue), forfaldne opgaver og muligheder uden ansvarlig. Hvert tal viser tælleenhed, kilde og
    opdateringsdato, og et klik viser præcis posterne bag tallet. Manglende datoer og statusser vises som "ukendt", ikke som nul.
    En kunde med medansvarlige tælles én gang i teamets tal.
  - **Kundeliste** med søgning og filtre (ansvarlig, fokus, status) og næste handling.
  - **Kundevisning:** ansvarlig og medansvarlige, fokus og status, noter, daterede aktiviteter og opgaver med frist, flere
    muligheder pr. kunde, aftaler fra EA-filer (med kilder og konflikter), importerede oplysninger, Umbrella og fælles
    Cisco-/Renewal-data (kontakter, subscriptions, service-/licenslinjer med LDOS, tilbud) **kun til visning** og kun efter
    se-rettigheder.
  - **Opret kunde:** vælg et eksisterende kundekort eller opret en potentiel EA-kunde uden Cisco-aftale/debitornummer. Kunden
    får et fast internt nummer. Lignende navne vises som mulige dubletter, men intet lægges sammen automatisk.
- **Rettigheder:** ny funktion "EA-kunder og muligheder (EA-test)" under Brugeradministration. EA-teamet får "se og rette" i
  forvalget; Renewal-teamet har ingen adgang som standard (kan gives med flueben). EA-profiler kan fortsat ikke ændre
  fælles Cisco-/Renewal-data (status, fravalg, massestatus, ansvarlig, tilbud, kildedata) – serveren afviser det.
- **Excel-import under Indstillinger → Data og import → "EA-data (test)"** (kun administrator) med træk-og-slip og filvælger:
  - Begge formater: EA Account Mapping og Kunde attackliste FY27. Alle faner læses – også skjulte – og alle rækker, også
    skjulte/filtrerede. Tabeller findes ud fra overskrifterne (ikke kolonnebogstaver), flere pr. fane.
  - Forhåndsvisning før noget gemmes: faner, nye/opdaterede poster, ændringer (gammel → ny), konflikter og tvivlstilfælde,
    der skal vælges, fejl, modstrid med Cisco/Renewal-data, mulige totalrækker og bemærkninger. "Annuller" gemmer intet.
  - Én aftale pr. Subscription ID på tværs af faner med kilde (fil/fane/række). Genimport giver ingen dubletter. Manuelle
    kunder, noter, opgaver og manuelt ændrede felter bevares; poster, der mangler i en ny fil, slettes ikke.
  - Next TF som månedsnavn gemmes som original – ikke som dato. Days Until Renewal genberegnes ved visning, og "Udløb minus
    18 måneder" kontrolleres mod slutdatoen. Skjult Salg-fane gemmes kun som kontrolkilde.
  - Importen sker i én transaktion efter en sikkerhedskopi – en fejl giver ingen halv import.
  - **Efter gennemgang:**
    - EA-teamets faktiske overskrifter genkendes, fx Opportunity portfolio, Note / lead type, Cisco Segment, Attack Prio,
      Nex TF Date, Upsell Oppotunities, LicensManager, Service ContactP, Covered Line End Date FY-FQ, Service Bill to
      Partner Name og Sum af Item Quantity.
    - Sektionstitler over flere celler (fx "Pipeline" + "FY27") genkendes, så pipelineområder læses som muligheder.
    - Kolonner, der ikke genkendes, og manglende nøglefelter vises tydeligt. De gemmes som original tekst, og importen
      kræver en udtrykkelig bekræftelse.
    - Hver Umbrella-produktlinje bevares, også når to linjer har samme kunde, produkt, kvartal og partner.
    - Hver række er sin egen mulighed. Kun helt ens rækker matches automatisk (alle felter, også status og ansvarlig).
      Helt ens rækker i samme fil og ændrede muligheder ved genimport kræver et valg.
    - Kunder kobles kun automatisk på tværs af importer via en sikker reference (et Subscription ID, der allerede hører
      til kunden). Samme navn alene giver et tvivlstilfælde. Knappen "samme kunde for alle med præcis samme navn" gør
      valget hurtigt, når brugeren ved, at navnene dækker samme kunde.
    - Vælger man "samme kunde", skal modstridende ansvarlig og kundeoplysninger vælges (vises under koblingsvalget).
      Manuelt rettede felter bevares. Et koblingsvalg er aldrig i sig selv et valg af ansvarlig.
    - Inden for én fil er kun *præcis* samme navn samme kunde (antagelse, der afventer EA-teamets praksis). Lignende navne
      som "A/S" og "ApS" kræver et valg. Umbrella-linjer hører til den kunde, de kobles til, så "ny kunde" aldrig flytter
      en eksisterende kundes linjer.
    - Tabeller, programmet ikke kender, og løse rækker uden for en tabel vises tydeligt, kræver bekræftelse og gemmes
      kun til kontrol. En række inde i en tabel læses kun som sektionstitel, hvis en ny overskriftsrække følger lige efter.
    - Kundesiden viser kun de tilbudstyper (Renewal/EA), profilen må se. Kontakter vises kun med se-adgang til
      Kundekartotek.
- **Ikke med (afventer EA-teamet):** EA-pris, DG/kredit, True Forward-priser, finansiering, intern konkurrence,
  bookingomsætning, DB, kickback og win rate. Importerede økonomifelter gemmes rå med kilde og "betydning uafklaret".
  Contract Status, afkrydsningsfelter, Digital Consent, Renewal Teaming og Umbrella-kampagneregler vises som i filen.
- **Demodata:** administratoren kan indlæse et syntetisk demodatasæt (opdigtede kunder og personer) i et separat datasæt,
  tydeligt mærket DEMODATA, og rydde det igen uden at røre rigtige data.
- Tests: `tests/ea_accounts_test.py`, `tests/ea_accounts_ui_test.py`.

# v1.25.1 – Venteindikator, bedre dagens joke, Ugens postmand og læsbare faner (21-10-2026)
**Issue #7, #24, #26, #36 og #38** – samlet i én version efter ejerens beslutning 21-10-2026.

**Ugens postmand (#26)**
- Nyt felt på Min side (Renewal og EA): **Ugens postmand** – postfordeler for sager uden ejer i FocalScope – med uge,
  navn, lille profilbillede og næste uges postmand. Samme person vises for alle profiler og teams. Kan billedet ikke
  indlæses, vises initialer og navn.
- Administratoren vælger personer, rækkefølge, startuge og billeder under **Indstillinger → Brugeradministration**.
  Startugen er som aftalt mandag 19-10-2026 (uge 43). Navne og billeder gemmes **kun lokalt** i programmets database –
  aldrig i GitHub. Billeder gøres små (højst 300 × 300 px) i browseren, før de gemmes; kun JPEG, PNG og WebP.
- Skifter mandag kl. 00:00 dansk tid. Ugen regnes fra startugen, så rotationen fortsætter over årsskifte og uge 53.
- Ugemte valg (personer, rækkefølge, startuge) bevares, når der vælges billede, eller formularen tegnes igen. Der står
  "Ændringerne er ikke gemt endnu", indtil der trykkes "Gem rotation".

**Dagens joke (#24)**
- Ny samling med 132 originale danske jokes til en arbejdsplads (15 emner) i stedet for de tidligere 40. Samme joke hele
  dagen efter dansk dato; en joke kommer tidligst igen efter 132 dage. Ingen ekstern kilde (ejerens beslutning).
- Dagens joke vises nu også på EA-teamets Min side og for profiler uden adgang til Fornyelsesoverblikket.
- Dansk dato og tid regnes uden ekstra pakker (`dktime.py`), så det også virker på Windows uden tidszonedata.

**Venteindikator (#7)** – gør det tydeligt, når programmet arbejder, så det ikke opleves som frosset.

- **Fælles venteindikator** nederst til højre med en kort tekst for handlingen, fx "Importerer PMC-arket", "Læser
  CCW-R-filen", "Genererer tilbud", "Laver Navision-udtræk", "Laver Excel-udtræk", "Indlæser fornyelser" og
  "Laver backup". Den vises kun, når en handling varer mere end et øjeblik, og viser forløbet tid efter 3 sekunder. Der
  vises ingen procent, fordi programmet ikke kender den reelle fremdrift.
- **Ingen dobbeltkørsel:** Knappen eller importfeltet, der startede handlingen, markeres og kan ikke startes igen, før
  kørslen er færdig. Resten af programmet kan bruges imens.
- **Fejl:** Indikatoren forsvinder både ved succes og fejl. Ved fejl vises serverens besked med "Prøv igen" og "Luk".
- **Excel-udtræk** fra Fornyelsesoverblik, Kundekartotek og EA Opportunity Finder hentes nu på samme måde, så de også
  viser indikatoren og en forståelig fejl i stedet for en rå fejlside.
- Ved filudtræk (Excel, Navision, KAM-pakke) følger indikatoren og beskyttelsen mod dobbeltklik hele overførslen af
  filen – ikke kun serverens første svar. Afbrydes overførslen, vises "Overførslen af filen blev afbrudt" med "Prøv igen".
- Understøtter "reduceret bevægelse" (ingen rotation) og skærmlæsere (statusmeddelelse).
- **Rettet (#36):** Fanerne under Indstillinger, der ikke er valgt, havde hvid tekst på hvid baggrund. Teksten er nu
  mørk og læsbar.
- **Rettet (#38):** Banneret "Kun visning" vises ikke længere på Min side (som ikke kan rettes). Det vises fortsat på
  sider, hvor profilen kun må se en funktion, der kan rettes.
- Ingen nye forretningsfunktioner.

Tests: `tests/wait_ui_test.py`, `tests/jokes_postman_test.py`, `tests/postman_ui_test.py`; `tests/teams_ui_test.py` kontrollerer fanerne.

# v1.25.0 – Teamvisninger for Renewal og EA, flueben pr. funktion og Indstillinger i undersider (21-10-2026)
**Issue #6 og ejerens beslutninger 21-10-2026.** Mål: en sammenhængende version til præsentationen i uge 44.

- **TESTSIMULERING:** Profilen vælges med den eksisterende skifter på Min side ("Testprofil"). Det er **ikke et login** og
  giver ikke reel adgangsbeskyttelse – den, der sidder ved pc'en, kan vælge en anden profil. Øverst vises et gult bånd
  "TESTSIMULERING" med den valgte profil og team. Rigtigt login (Entra ID) kommer før fælles drift.
- **Teams:** En medarbejder kan være i Renewal, EA eller begge. Teams og administratorret er adskilt.
  Brugere i begge teams har en **teamskifter**, der husker seneste valg.
- **Flueben pr. funktion (Indstillinger → Brugeradministration, kun administrator):** For hver medarbejder sættes,
  hvilke funktioner de må **se** og **rette**. Teamet giver et forvalg, som kan tilpasses:
  - Renewal: Min side, Fornyelsesoverblik (rette), Subscription (rette), Renewal tilbud (rette), EA-team-tilbud (se),
    Kundekartotek (rette).
  - EA: Min side, EA-team-tilbud (rette), EA Opportunity Finder (rette), Renewal tilbud (se), Subscription (se),
    Kundekartotek (rette).
  - Koncernstruktur er en særskilt tilladelse uden for forvalget. Import og fælles indstillinger kræver administrator.
- **Menuen** viser kun de funktioner, profilen har adgang til. "Opret tilbud" kræver "rette". Hvor profilen kun må se,
  står "Kun visning" øverst på siden. "Tilbud" hedder nu **Renewal tilbud**.
- **Serveren kontrollerer rettighederne** i de handlinger, der ændrer data: status og kommentar (Fornyelsesoverblik,
  PMC-ark), subscriptions, tilbud (gem og status/ansvarlig/arkiv/papirkurv efter tilbuddets type), EA Finder,
  Kundekartotek, koncernstruktur, import, fælles indstillinger, brugere og opdatering. Afvisning giver en dansk besked.
- **Ikke beskyttet i denne version (demo):** visning og søgning i data (menuen skjuler, men serveren afviser ikke),
  eksport, kvartalsmål, kladde-autosave. Det skal være på plads før fælles pilot.
- **Administrator:** Den sidste aktive administrator kan ikke fjernes eller deaktiveres. **Før der er valgt en
  administrator, er programmet åbent som hidtil** – eksisterende installationer opfører sig uændret efter opdateringen,
  indtil administratoren sættes under Indstillinger → Brugeradministration. Den, der sætter den første administrator,
  får automatisk den profil.
- **Min side:** "Testprofil" (hvem du afprøver som) og "Vis" (Mine tal / Hele teamet). EA-teamet får sin egen Min side
  med EA-tilbud og et udsnit af EA Opportunity Finder (første version).
- **Min side følger fluebenene** (rettet efter gennemgang): hvert kort vises og hentes kun, når profilen må se den
  funktion – Fornyelsesoverblikkets tal, kunder, prognose, kvartalsmål og konkurrence (Fornyelsesoverblik),
  subscriptions (Subscription), tilbud efter type (Renewal tilbud / EA-team-tilbud), EA-tilbud og EA Finder-udsnit på
  EA's Min side. Serveren sender ikke data til kort uden adgang, og uden "Min side" afvises siden.
  Uden adgang til Subscription indgår subscriptions – også tidligere bookede perioder – heller ikke i prognose,
  kvartalskort og konkurrence; streak (som bygger på teamets fælles tal) vises da ikke. Teamets fælles tal ændres ikke
  af, hvilken profil der ser siden.
- **Indstillinger i undersider:** Min profil · Brugeradministration · Data og import · System og opdatering. Alle
  eksisterende indstillinger er flyttet til den relevante underside; almindelige profiler ser kun Min profil.
- Tests: `tests/users_test.py`, `tests/access_test.py`, `tests/teams_ui_test.py`, `tests/home_access_test.py`, `tests/home_subs_access_test.py`; `tests/ui_test.py` vælger nu Data og import.

# v1.24.2 – Tydelig besked, når Navision-udtrækket stoppes (21-10-2026)
- **Ejerens beslutning:** Eksporten til Navision stoppes fortsat, når en linje har en Cisco-servicekode uden verificeret
  Navision-varenummer – også på fravalgte linjer (det er endnu ikke afklaret, om Navision accepterer tom servicetype).
- **Nyt:** Beskeden nævner **alle** berørte linjer med linjenummer, varenummer, serie- og instansnummer, om linjen er
  fravalgt, og hvilken servicekode der mangler mapping. Før blev kun den første servicekode nævnt.
- Navision-knappen viser beskeden i en dialog i stedet for en rå fejlside; tippet om PDF-installation vises kun ved PDF.
- Tests: `tests/journal_optout_test.py` (afsnit 3) og `tests/journal_error_ui_test.py`.

# v1.24.1 – Fravalgte tilbudslinjer med i Navision-udtrækket (21-10-2026)
- **Issue #20 (ejerens beslutning):** En linje, der er fravalgt i et Renewal-tilbud, kommer nu med i Navision-udtrækket
  med præcis **Fravalgt** i kolonne Q (Service Tilstand). Linjens øvrige oplysninger eksporteres som normalt, og
  tilbuddets rækkefølge bevares, så minor-linjer stadig står under deres hovedlinje.
- Tilvalgte linjer – også en linje, der er valgt til igen – eksporteres som hidtil med tom kolonne Q.
- Kundens Excel-tilbud og PDF er uændrede: de viser kun tilvalgte linjer.
- Den normale regel gælder også for fravalgte linjer: har en linje en Cisco-service uden verificeret Navision-varenummer,
  stoppes eksporten med en tydelig besked.
- Tests: `tests/journal_optout_test.py`.

# v1.24.0 – Fire overordnede statuskategorier (21-10-2026)
**Godkendt af ejeren og den PMC-ansvarlige kollega (issue #18).** De detaljerede kundestatusser bevares og samles i fire
kategorier, som alle beregninger nu bruger – ét sted i koden (`statuses.py`):

| Kategori | Detaljerede statusser |
|---|---|
| **Ikke behandlet** | Ingen status valgt |
| **I gang** | Afventer kunden, Afventer salg, Cisco Case, Kvalificeret, Sendt Til Riga, Tilbud sendt, Udbud, Ingen svar fra kunden, Cisco Case Vundet |
| **Booket** | SFC/SEA, Booket, Booket til EOS |
| **Fravalgt** | Take Over, Tech refresh, Anden partner, AP’er fravalgt, Cisco Case Tabt, Kunden har fravalgt, Linje annulleret |

- **Det ændrer tallene – med det samme**, også for kvartaler, der er i gang, og for tidligere perioder (ejerens
  beslutning). Historikken ændres ikke; kategorien beregnes ud fra den gemte detaljerede status.
  - **SFC/SEA** tæller nu som **Booket** (før: åben).
  - **Take Over** og **Tech refresh** tæller nu som **Fravalgt** (før: åbne).
  - Åbne linjer vises nu som **Ikke behandlet** og **I gang** hver for sig (kvartalskort, prognose).
- **Navisions "Fravalgt"** (Servicetilstand) tæller i kategorien Fravalgt; kilden vises fortsat som Navision.
- **Subscriptions:** Booket → Booket, Fravalgt → Fravalgt, I gang → I gang, tom → Ikke behandlet. Reglerne for
  Cancelled/Expired, Booket og 30-dagesfristen er uændrede. En subscription udløbet over 30 dage uden booking tæller under
  Fravalgt med den tydelige årsag **"Udløbet uden booking"** (mærke i Subscriptions-overblikket; ejerens beslutning).
- **Skel, der bevares:** Kategorien **Booket er en status – ikke dokumenteret bookingomsætning** (se "Faktiske bookinger").
  **Fravalgt er ikke det samme som tabt omsætning.** Tekster med "tabt" om kategorien er ændret til "Fravalgt".
- **Ét sted:** Grupperingen stod før 9 steder (7 Python-filer og 2 lister i brugerfladen) og var ikke ens – nogle steder
  talte kun 3 statusser som fravalgt. Nu bruger alle `statuses.py`, og brugerfladen får listen fra serveren.
- Eksporten af Fornyelsesoverblikket har en ny kolonne **Statuskategori**.
- Testværktøj: `tests/stop_server.py` stopper nu også en server startet med `python app.py`.
- Tests: `tests/status_category_test.py` (alle 20 statusser, ét sted, Min uge, kvartaler, prognose, Navision, historik,
  subscriptions, PMC-ark, assistent) og `tests/status_category_ui_test.py`.

# v1.23.1 – PMC: status og kommentar vurderes hver for sig (21-10-2026)
- **Rettet regel (ejerens beslutning 21-10-2026):** I v1.23.0 blev status og kommentar i PMC-arket vurderet samlet. En
  ændret kommentar kunne derfor få en gammel, uændret "Booket" til at gælde den nye periode. Nu vurderes de hver for sig:
  - **Status**, der er uændret i forhold til det forrige ark, hører til sidste periode – også når kommentaren er ændret.
    Den tæller ikke som en ny booking og vises som "↺ Tidligere" på linjen.
  - **Kommentar**, der er ny eller ændret, vises som aktuel. En uændret kommentar fra sidste periode flyttes til historikken.
  - En ny booking i en ny periode sættes i programmet (eller ved at ændre status i arket).
- Programmets forrang (🔒) gælder fortsat pr. felt og pr. periode.
- **"Følg PMC-arket igen"** overtager arkets værdi sammen med arkets periode. Hører arkets status eller kommentar til en
  tidligere periode end linjens nuværende, bliver feltet tomt i den nuværende periode. En gammel "Booket" bliver altså ikke
  til en ny booking. Det gælder både én linje, mange linjer og PMC-ark-visningen.
- Historikken er uændret. Ingen data slettes, og der sker ingen automatisk oprydning.
- **Rettelse af en booking, der er registreret forkert med v1.23.0:** Sæt den rigtige status på linjen i
  Fornyelsesoverblikket (fx "Tilbud sendt" eller tom). Programmets værdi har forrang over arket, så en ny import sætter
  ikke "Booket" tilbage, og ændringen logges. Den låste historik røres ikke.
- Tests: `tests/period_test.py` afsnit 11 (gentagne importer, ændret kommentar med uændret status, ændret status, lokale
  rettelser).

# v1.23.0 – Én fornyelse ad gangen (21-10-2026)
**Status og note hører til én fornyelse (TODO 33)**
- Status ("Booket" m.fl.) og note/kommentar hører nu til én periode:
  - subscriptions: Renewal Date (mangler den: End Date)
  - service- og licenslinjer: Ciscos slutdato
  - PMC-arket: arkets egen udløbsdato
- **Ny periode:** Viser Cisco en dato, der ligger mere end 30 dage senere, er det en ny fornyelse. Den gamle status og note
  gemmes i historikken, og linjen er åben igen, så den kommer frem, når næste fornyelse nærmer sig. Små datorettelser
  (højst 30 dage) nulstiller intet. Ansvarlig følger med.
- **Intet slettes:** Tidligere perioder vises under statusfeltet som "↺ Tidligere (dato): Booket". Hold musen over for alle
  perioder med note og kilde (rettet i programmet, PMC-arket eller teamets ark). Historikken kan ikke ændres eller slettes.
- **Min uge, prognose og konkurrence:** En booket eller tabt tidligere periode tæller fortsat på sin egen dato. Kvartalets
  bookinger falder derfor ikke, når Cisco forlænger en linje. Åbne statusser fra en tidligere periode tælles ikke.
- **PMC-arket:**
  - Arkets status tæller kun, hvis arkets udløbsdato passer med Ciscos periode. Et gammelt ark genopliver ikke en gammel booking.
  - Har en linje fået en ny udløbsdato i et nyt ark, men står med præcis samme status og kommentar som før, regnes værdien
    som ført videre fra sidste periode (tæller ikke som ny booking). Det gælder også, når det samme ark indlæses flere
    gange: værdien beholder den periode, den hører til, indtil status eller kommentar ændres i arket. Importbeskeden viser antallet.
  - Programmets forrang (🔒) ophører ved en ny periode; den gamle værdi gemmes i historikken.
- **Subscriptions:** En række i teamets subscription-ark med en ældre Renewal Date end den nuværende periode ændrer
  intet på subscriptionen – hverken status, notice, ansvarlig, datoer, beløb eller Ciscos livscyklus (Cancelled/Expired
  sættes eller fjernes ikke). Dens status og notice gemmes kun i historikken. Cisco CANCELLED/EXPIRED virker som i v1.22.0 (Booket bevares ved EXPIRED i samme periode).
- **Opdatering:** Eksisterende status og noter beholdes og knyttes til den periode, linjen har i dag. Undtagelse: står en
  PMC-linje med en status fra arket, og Ciscos slutdato allerede ligger mere end 30 dage efter arkets udløbsdato, flyttes
  den status til historikken ved første opstart. Prøv derfor først på en kopi af databasen.
- Tests: `tests/period_test.py` (subscription og service-linje over to fornyelser, PMC-ark, migrering) og
  `tests/period_ui_test.py`.

# v1.22.0 – Programmet vinder over PMC-arket, valutakurs med tillæg, Subscriptions-overblik (21-10-2026)
**Status og kommentar sat i programmet vinder over PMC-arket (TODO 28)**
- Et felt (status eller kommentar), der ændres i programmet fra nu af, beholder programmets værdi, når et nyt PMC-ark
  indlæses – også hvis arket siger noget andet. Felter, der ikke er ændret i programmet, følger stadig arket.
- 🔒 ved feltet viser, at programmets værdi har forrang. Siger arket noget andet, vises "Excel: …" – hold musen over for
  begge værdier, og klik for at **følge PMC-arket igen**. Det kan også gøres for mange linjer på én gang
  ("↺ Følg PMC-arket igen"). Forrangen ophæves aldrig automatisk – heller ikke når arket senere viser det samme.
- Rettelser fra før v1.22.0 følger den gamle regel (et udfyldt felt i arket vinder). Efter import vises, hvor mange
  felter der er beholdt, og hvor mange arket er uenig i.

- **Sikker genkendelse af linjer:** En rettelse lægges kun på en linje i det nye ark, hvis den passer entydigt. Findes samme
  instans- eller serienummer på flere linjer, lægges den ikke på nogen af dem – den gemmes uændret, og importen melder
  det. En rettelse flyttes aldrig ind over en anden linjes rettelse.

**Valutakurs i tilbud (TODO 31)** – almindelige tilbud og EA-tilbud
- Kursen er ECB's dagskurs + et tillæg (standard 2 % – svarer til teamets ark, der bruger WMR-kurs × 1,02). Tillægget
  ændres under Indstillinger → Valutakurser. Tilbuddet viser fx "ECB 6,5861 + 2 % tillæg = 6,7178 DKK pr. USD".
- "✎ Ret kurs manuelt" er altid tilgængelig. Den indtastede kurs er den endelige kurs (der lægges intet tillæg på) og
  kræver en kort begrundelse. Tilbuddet gemmer hvem (tilbuddets ansvarlige), hvornår og hvorfor – også tidligere kurser.
- Serveren afviser en kurs, der ikke passer med kildekurs + tillæg (fx dobbelt tillæg). Gemte tilbud beholder deres kurs.
- **Kurshistorik skrives af serveren** (tabellen `quote_fx_events`) med serverens tidspunkt og kan ikke ændres eller slettes
  bagefter. Den gemmer ECB-kurs, kursdato, tillæg, brugt kurs, begrundelse og "angivet ansvarlig" (tilbuddets ansvarlige –
  der er endnu intet login). Historik sendt fra browseren bruges ikke.
- **Nye tilbud skal have en kurs med kilde** (dagskurs + tillæg eller manuel kurs med begrundelse). Kun tilbud fra før
  v1.22.0 må beholde deres oprindelige kurs uden kildeoplysninger – og kun uændret.

**Subscriptions-overblik (v1.22.0, TODO 5)**
- Samme tidsvindue som Fornyelsesoverblikket, efter **Renewal Date** (mangler den: End Date): næste 12 måneder og
  ubookede fra de seneste 12 måneder. Nye kort viser antal pr. vindue (også senere, historik, uden dato og alle).
- Fristen for ændring/opsigelse fra Ciscos eksport ("Subscription End of Change/Renew Date") vises under Renewal Date –
  gul inden for 30 dage, rød når den er overskredet.
- **Min uge:** subscriptions tæller med i prognose, kvartalskort og konkurrence – som antal (intet beløb, fordi
  månedsprisen er i forskellige valutaer). Opsagte tæller aldrig; udløbne tæller som tabt. Kortene øverst og "Kunder
  at tage fat i" (der åbner Fornyelsesoverblikket) er uændrede.
- **Udløbet hos Cisco (EXPIRED):** kan bookes i 30 dage efter udløb (End Date). I den periode er den en åben mulighed –
  den vises i standardvisningen, under "Kræver handling" og i Min uge med mærket "Udløbet – kan stadig bookes · N dage
  tilbage". Efter 30 dage tæller den som tabt – medmindre den er booket: en booket subscription forbliver booket, også
  efter fristen (også på statuskortene). Fravalgt tæller som tabt (ejerens beslutning 21-10-2026).
- **Cisco-import og "Booket":** Ciscos status EXPIRED overskriver ikke længere status "Booket", som teamet har sat (i
  programmet eller i teamets ark). Ciscos status ses stadig for sig. CANCELLED fra Cisco overskriver fortsat.
- Ciscos livscyklus (EXPIRED/CANCELLED) gælder ens i overblikket, tidsvinduerne og Min uge – også hvis der er sat en anden
  intern status. En subscription med indbygget support, der allerede tæller som linje i Fornyelsesoverblikket (samme
  kontrakt-/Subscription ID), tælles ikke igen i Min uge.

# v1.21.3 – Hurtigere søgning og gem, søg på mange numre (20-10-2026)
- **Fejlen "database is locked" er rettet.** Årsagen var, at hver søgning læste hele overblikket (op til 8 sek. med store
  data), og at programmet kun ventede 5 sek., før et gem gav op. Nu:
  - databasen kører i WAL-tilstand, så søgning og gem ikke blokerer hinanden (slås til automatisk ved start)
  - søgning på et helt serie- eller instansnummer slår direkte op i et indeks; anden søgning bruger én samlet søgetekst
  - en massestatus gemmes i én kort transaktion – enten gemmes alt, eller intet
  - overblikket bygges i en ny tabel og byttes ud til sidst; imens kan man søge og gemme, og ændringer gemt under
    ombygningen kommer med
  - kun den nyeste søgning vises – et sent svar fra en ældre søgning overskriver den ikke
  - ventetid ved en optaget database hævet til 30 sek. som sikkerhedsnet
- Målt på en testdatabase med 830.000 opdigtede Cisco-linjer: første side 0,3 sek. (før 2,7), et helt nummer 0,001 sek.
  (før 7,8), kundenavn 0,8 sek. (før 7,8), status på 500 linjer 0,03 sek. (før 1,5), og 30 gem under samtidig søgning
  uden fejl (før 3 fejl).
- **Søg på mange numre:** markér serie- og/eller instansnumre i Excel, kopiér og sæt ind i søgefeltet i
  Fornyelsesoverblikket (eller i Find enhed, som så åbner overblikket). Op til 1.000 numre. Dubletter fjernes, og der
  vises fundet, ikke fundet, numre på flere linjer, skjulte/historiske linjer og numre, der kun findes i Ciscos data
  (fx en del under en linje, der ikke tæller). "Vælg alle fundne linjer" giver flueben på dem alle til massestatus, og
  "Eksportér til Excel" tager de samme linjer med.
- Første gang efter opdateringen bygges overblikket om én gang (kan tage et minut med store data).
- **Sikker ombygning:** Ændringer registreres i tabellen `renewal_dirty` i samme transaktion som selve ændringen. En
  ombygning, der fejler, efterlader ingen tilstand – den gamle liste bruges, og ændringerne tages med næste gang.
- **Gamle markeringer:** Hver udgave af overblikket har et udgavenummer, og det er **obligatorisk** ved al ændring af
  status og kommentar (også "Bekræft booket" og "Ikke fornyet"). Mangler det, er det tomt, eller er listen bygget om,
  siden linjerne blev vist, afvises gem med beskeden "Intet er gemt", markeringerne ryddes, og listen hentes igen –
  status kan aldrig ramme forkerte linjer.
- **Ens regler for numre** i overblikket og i Ciscos rå data: store/små bogstaver, bindestreger, mellemrum, hårde
  mellemrum, anførselstegn, '.0' og tusindtalspunktum fra Excel. Tal, som Excel har afrundet (fx 5,82262E+09), vises for
  sig med forklaring. Mellemrum, tabulator, linjeskift, komma og semikolon adskiller numre.
- **Sikker opdatering:** Før en programopdatering laves en sikkerhedskopi (SQLites backup) og alt skrives fra WAL-filen
  ind i `renewals.db`. Lykkes det ikke, stoppes opdateringen, og intet ændres. Opdateringens kopi af databasen tager nu
  også WAL-filerne med. Den daglige backup lukker filerne, før de omdøbes (krævet på Windows).

### Før den første opgradering til v1.21.3 med rigtige data
- **Opgraderingen udføres af den gamle opdateringskode** – den, der ligger i den version, der er installeret nu. Den
  nye sikre opdatering (backup + checkpoint, ellers stop) virker først fra næste opdatering efter v1.21.3. Den gamle kode
  kopierer kun `renewals.db` (ikke WAL-filer); det er sikkert i dag, fordi ældre versioner ikke bruger WAL.
- **Tag derfor en separat sikkerhedskopi først:** luk programmet, og kopiér `renewals.db` (og evt. `renewals.db-wal` /
  `renewals.db-shm`, hvis de findes) til en mappe uden for programmappen. Eller brug "Tag backup nu" under Indstillinger
  og kopiér filen fra `backups` et sikkert sted hen.
- **Prøv først på Windows med en kopi af den rigtige database** (fx i en separat programmappe): opdatér, åbn
  Fornyelsesoverblikket (første gang tager det et minut), søg, sæt status, indsæt mange numre, og genstart programmet.
  Først derefter i den rigtige installation.

### Kendte begrænsninger (v1.21.3)
- **Kun lokal mappe:** Med WAL skal programmappen ligge på pc'ens egen disk – ikke på et netværksdrev eller i en mappe,
  der synkroniseres af OneDrive/SharePoint. Ligger den der, kan SQLite ikke dele låsene sikkert.
- **Antivirus:** Store databasefiler (1–2 GB med alle Cisco-data) kan blive scannet ved hver ændring og gøre programmet
  langsomt. Atea IT kan undtage programmappen fra løbende scanning.
- **To ekstra filer** (`renewals.db-wal`, `renewals.db-shm`) ligger ved siden af databasen. De må ikke slettes eller
  kopieres alene, mens programmet kører. Brug knappen "Tag backup nu" under Indstillinger i stedet.
- **Én pc ad gangen:** Samtidige læsninger og skrivninger er testet inden for ét program. To programmer på samme database
  (fx via et fællesdrev) understøttes ikke – det kræver den fælles database (TODO 10).
- Målingerne er lavet i Linux med opdigtede data. Versionen skal prøves på en kopi af den rigtige database på Windows,
  før den tages i brug.

# v1.21.2 – Ciscos kvartaler og fokus i konkurrencen (20-10-2026)
- Kvartaler følger nu **Ciscos regnskabsår**: Q1 = aug–okt, Q2 = nov–jan, Q3 = feb–apr, Q4 = maj–jul (fx "FY27 Q2 (nov–jan)").
  Det gælder kvartalskortene i Min uge, kvartalsmål og konkurrencen.
- **Konkurrencen** viser som standard det kvartal, vi er i. Under **Fokus** i hjørnet kan man sætte flueben ved ét eller flere
  kvartaler (sidste kvartal og de næste fire). Valget huskes på pc'en. Mål for de valgte kvartaler lægges sammen.
- Ny linje **"Mangler at booke"**: åbne linjer (og listepris) i de valgte kvartaler, som endnu ikke er booket eller tabt.
- Gamle kvartalsmål sat i kalenderkvartaler (fx "2026-Q4") vises ikke længere – der var ikke sat nogen.
- Fokusvalget har altid mindst ét kvartal (det sidste flueben kan ikke fjernes), og kun de seks viste kvartaler kan vælges.
  Gamle eller ugyldige valg gemt på pc'en ryddes op automatisk og påvirker ikke tallene.
- **To målemetoder holdes adskilt:** konkurrencen og kvartalsmålene hedder nu **fornyelsespipeline** og bygger på
  udløbsdato og status – ikke faktisk booket salg. Nyt felt **"Faktiske bookinger"** viser "Afventer verificeret
  datagrundlag", indtil vi har en kilde med bookingdato, ordrenummer og beløb (forberedt i `bookings.py`).
- Tekster under kvartalsmål, konkurrence og ugens highlights skelner nu mellem udløbsbaseret pipeline, statusskift
  registreret i programmet, kendt listepris og licenser uden beløb.
- **Rettet fejl (fra v1.20.0):** at sætte status på en linje, der endnu ikke er udløbet (FYRR), i Fornyelsesoverblikket gav
  en fejlbesked, selv om status blev gemt.

# v1.21.1 – Min uge åbner Fornyelsesoverblikket (20-10-2026)
- Klik på en kunde eller et tal i Min uge (udløbet, 30/60/90 dage, uden status) åbner nu **Fornyelsesoverblikket** med samme
  filter (kunde, udløbsperiode, kun åbne / uden status, ansvarlig) i stedet for PMC-arket. Filteret vises øverst og fjernes med
  "Nulstil". Før skiftedatoen åbnes PMC-arket som hidtil.

# v1.21.0 – Hele programmet bruger det nye Fornyelsesoverblik (20-10-2026)
- **Min uge, prognose, kvartalsmål, konkurrence, KAM-pakke, Kundekartotek og PMC-assistenten** bruger nu Fornyelsesoverblikket
  (Cisco Service + Licenser, FYRR/PYRR) i stedet for PMC-arket. Det betyder flere linjer: licenser og linjer, der ikke står i
  PMC-arket, kommer med – med ansvarlig fundet via samme Cisco-konto, koncern eller Kundekartotek. Tallene for indeværende
  kvartal ændrer sig derfor; se kvartalsmålene efter.
- Skiftedatoen kan ændres under Indstillinger. Sættes den frem i tiden, bruges PMC-arket indtil da. Intet slettes.
- **Licenser** har intet beløb og vises som **antal** i prognose og kvartalsmål; service-linjer har listepris (USD).
- **PYRR tabt:** udløbne linjer med en tabt status (fx "Kunden har fravalgt", "Anden partner") tæller ikke længere som åbne.
- **Datakvalitet:** nye kort i Fornyelsesoverblikket – mangler listepris (service), mangler ansvarlig, mangler slutdato.
- **Valuta:** PMC-priserne er bekræftet som USD og er nu standard (kan stadig sættes til "Ikke bekræftet" under Indstillinger).

# v1.20.2 – Hurtigere med store Cisco-eksporter (20-10-2026)
- Cisco Service, Licenser og Subscriptions åbner hurtigere: et nyt indeks gør, at listerne ikke skal læse alle Ciscos
  kolonner for hver linje, og tallene ved siden af listen (statusser, serviceniveauer, antal) huskes, indtil der kommer en
  ny Cisco- eller PMC-import. Testet med 830.000 linjer: fra ca. 20 sek. til ca. 2 sek. første gang og under 1 sek. derefter.
- Mindre hukommelse ved import og ved opbygning af Fornyelsesoverblikket (830.000 linjer: 1,6 → 0,9 GB og 2,1 → 1,3 GB).
- Minor-linjer (dele af en enhed eller licens – kabler, strømforsyninger, moduler, permanent "Network Stack", den
  tidsbegrænsede del af en DNA-licens …): Fornyelsesoverblikket tager kun dem med, der hører til en linje, der tæller med
  (FYRR/PYRR). Deres egne datoer bruges ikke, fordi Ciscos datoer på minor-linjer kan være ældre end enhedens. ＋ på en
  skjult linje (fx "Senere") viser stadig delene – de hentes direkte fra Ciscos data, kun til visning. Intet slettes.
- Cisco-historik: nye og forsvundne minor-linjer gemmes kun som antal pr. import (ændringer i slutdato og status
  registreres stadig for alle linjer). Allerede gemte rækker beholdes og vises for sig.
- EA Opportunity Finder tæller enheder og licenser kun på hovedlinjer (som Ciscos "Commercial View"). Før talte dele og
  DNA-licensdele med, så samme enhed eller licens kunne tælle 2–15 gange. Subscriptions er uændrede. Det giver også lavere
  (rigtigere) tal i KAM-pakken.
- Første opstart efter opdateringen kan tage lidt længere tid, mens det nye indeks bygges.

# v1.20.1 – Licens-eksport med minor-linjer og store eksporter (20-10-2026)
- Software-minor-linjer uden aftale (Item Type SOFTWARE, Minor, NEVER COVERED) i Ciscos Term Software-eksport blev gemt som
  "Udækkede enheder". Det er dele af en licens – ikke fysiske enheder uden service – så de gemmes nu som licens-linjer
  (minor, tæller ikke selv). Fysiske enheder uden service (fx CHASSIS) er stadig "Udækkede enheder".
- Store CCW-R-eksporter: grænsen er hævet fra 90 MB til 600 MB (og fra 400.000 til 2,5 mio. linjer). Filen gemmes midlertidigt
  på disken under indlæsningen i stedet for i hukommelsen. Er en fil for stor, vises en forklaring i stedet for "Failed to fetch".
- Importen skrives i bidder á 5.000 linjer, men stadig som én samlet handling: går noget galt undervejs, er databasen
  uændret, og importen kan prøves igen. En afbrudt upload stoppes, og den midlertidige fil slettes.

# v1.20.0 – Fornyelsesoverblik: FYRR/PYRR, minor-linjer, listepris og dyre fravalg (20-10-2026)
- Kun FYRR (udløber de næste 12 kalendermåneder) og PYRR (udløbet de seneste 12 kalendermåneder, ikke booket) tæller med –
  samme vindue som PMC-arket. Begge grænsedatoer er med (fx 20-10-2026 → 20-10-2025 til 20-10-2027; 29-02 → 28-02).
  Nye kort: "Senere" (udløber om mere end 12 mdr.), "Uden slutdato" og "PYRR booket". Vinduet flytter sig dagligt.
- PYRR-linjer med status "Booket" / "Booket til EOS" er ikke åbne muligheder og tæller ikke. Status fra teamet (PMC-arket
  eller programmet) afgør det; Ciscos signaler er kun forslag under "Kræver handling". FYRR-linjer bliver i FYRR, også når de er booket.
- Minor-linjer (CCW-R eksporteret med "Minor Lines") vises kun under hovedenheden (＋) og tæller ikke selv – heller ikke i afstemningen.
- Værdien hedder nu "Listepris (PMC)" (SmartNet-listepris, ikke kundens pris). Service-linjer i vinduet, som ikke står i PMC, får en
  anslået listepris: PMC-pris pr. stk. på samme produkt og serviceniveau × Ciscos antal – kun når mindst 2 PMC-linjer har næsten
  samme stykpris. Ellers står der "kan ikke anslås" med årsagen. Anslåede beløb vises med "≈" og lægges aldrig sammen med de kendte
  (egne summer og egen kolonne i eksporten). Licenser: intet beløb.
- Dyre fravalg: enheder fravalgt i Navision med kendt listepris over grænsen (standard 1.000, Indstillinger) markeres. Så længe
  valutaen for PMC-priserne ikke er bekræftet under Indstillinger, vises de kun som "Mulig dyr enhed fravalgt", og kunden markeres ikke.
- Ciscos "Reason for ineligibility" vises ved linjen. "Renewed To Instance" bruges allerede i "Kræver handling".
- Afstemningen PMC ↔ Cisco henter nu sine tal fra Fornyelsesoverblikket, så overblik, afstemning og eksport altid bruger samme regler.

# v1.19.0 – Nyt samlet Fornyelsesoverblik (20-10-2026)
- Fornyelsesoverblik viser nu ALLE linjer fra Cisco Service og Cisco Licenser, krydstjekket med PMC-arket, plus PMC-rækker,
  der ikke findes i Ciscos eksport ("Kun i PMC"). Ciscos slutdato og status gælder.
- Klikbare tal øverst filtrerer listen: Tæller med · Udløbet ≤ 12 mdr. · Aktiv · Mangler i PMC · I PMC · Kræver handling ·
  Ikke tildelt · Service · Licenser – og skjulte: Under EA · Fravalgt · Opsagt · LDoS (tech refresh) · Historik · Kun i PMC · Alle.
- Ansvarlig: fra PMC; ellers den med flest PMC-linjer på samme Cisco-konto → koncern → kundekartotek (vises "via …").
- Status på kunden og kommentar kan rettes i listen og med flueben på mange linjer ad gangen. Linjer i PMC opdateres på
  PMC-rækken (samme som PMC-ark); andre linjer gemmes i programmet.
- "Kræver handling": Cisco viser linjen som fornyet (slutdato flyttet frem, SIGNED/RENEWED, Renewed To), men status er ikke booket.
  "✓ Bekræft booket" eller "Ikke fornyet". Virker fra anden Cisco-upload efter v1.18.0.
- Excel-filtre og sortering på kolonnerne, søgning (finder også skjulte linjer), minor-linjer kan foldes ud (＋), eksport til Excel
  (fx LDoS-kortet → tech refresh-udtræk). Afstemningen PMC ↔ Cisco ligger nederst.
- PMC-upload (beslutning 8): et udfyldt felt i Excel vinder; en TOM celle overskriver aldrig status/kommentar fra programmet.
- Menu: Fornyelsesoverblik og Subscriptions-overblik kan foldes ind/ud (▾/▸). Nye kildevisninger: Subscriptions-ark (teamets Excel,
  gemmes fra første upload efter v1.19.0) og Cisco Subscriptions (CCW-R).
- CCW-R-import: filteret forvælges ud fra filnavnet (Licenser / Service / Subscriptions).
- Min uge, konkurrence, KAM-pakke m.m. bruger endnu PMC-arket – flyttes i v1.20.0.

# v1.18.0 – Fundament for det nye Fornyelsesoverblik (19-10-2026)
- Ny menu: FORNYELSER → Fornyelsesoverblik · PMC-ark · Cisco Service · Cisco Licenser (kilderne). Subscriptions og EA Finder under ØVRIGE DATA.
  Den tidligere "Fornyelsesoverblik"-side hedder nu "PMC-ark" – indholdet er uændret.
- Fornyelsesoverblik indeholder i denne version Afstemning PMC ↔ Cisco (kun læsning, kun tal – ingen kundenavne):
  hvordan Cisco-linjerne fordeler sig efter de aftalte regler (EA, fravalgt, opsagt, LDoS, historik > 12 mdr., udløbet ≤ 12 mdr., aktiv),
  hvor mange der findes i PMC-arket (instans- eller serienummer), hvor mange der mangler, og om en ansvarlig kan findes
  (samme Cisco-konto → koncern → kundekartotek). "Kopiér tal" giver en tekst, der kan deles.
- Historik ved Cisco-import: hver CCW-R-upload gemmer nu ændringer pr. enhed (slutdato, status, kontrakt, Renewed To/Replacement Instance,
  nye og forsvundne enheder). Det er grundlaget for "Cisco viser fornyet"-forslag i næste version.
  Historikken starter ved første upload efter installationen – ældre ændringer kan ikke genskabes.
- Ingen eksisterende data eller beregninger er ændret.

# v1.17.0 – Cisco EA Team: forenklet tilbudsgenerering (19-10-2026)
- Ny menu "CISCO EA TEAM" med Opret EA-tilbud · EA-linjer · Gemte EA-tilbud. Samme tilbudsmotor som Renewal-tilbud
  (DG, valuta, sprog, kurs, Price Protection, ansvarlig, status, Excel- og PDF-kundetilbud, versioner).
- Forenklet: ingen Debitor nr. (Navision), intet Navision Gentegningskladde nummer og ingen Navision-journal.
  Tilbuddet får automatisk referencen EA-<CX EA Proposal Number> fra Cisco-filen.
- Læser Cisco CX EA-eksporten (IB Assessment): overskrifter findes ud fra navn, kunden aflæses fra End Customer GU Name,
  og alle selskaber i koncernen kommer med. Cisco EA Proposal og IB Assessment-nummer vises ved import.
- EA-tilbud og Renewal-tilbud holdes adskilt: Gemte tilbud viser kun tilbud af den valgte type. Eksisterende tilbud er Renewal.

# v1.16.0 – Udækkede enheder fra CCW-R → Assets (19-10-2026)
- Enheder uden servicekontrakt (status NEVER COVERED) findes kun under fanen Assets i CCW-R. De kan nu indlæses:
  CCW-R → søg (fx End Customer Name) → fanen Assets → vælg linjer → Export (Standard Report, XLSX) → træk filen ind under Indstillinger.
- De gemmes som en ny kategori, "Udækkede enheder", og blandes aldrig ind i Service – uanset hvilket filter der vælges.
- Find enhed finder dem og forklarer: "Udækket enhed – installeret uden servicekontrakt. Mulighed for at tilbyde service".
- Sikkerhed for delvise eksporter: en Assets-eksport dækker kun de kunder, man har søgt på.
  Udækkede enheder opdateres kun for kunderne i filen. Dækkede linjer i en delvis fil tilføjes/opdateres, men intet andet
  markeres som "ikke i seneste eksport". Dine fulde Service-, Licens- og Subscriptions-data røres ikke.
- Importbeskeden viser nu kun "ikke i seneste eksport" for de kategorier, der faktisk blev importeret.

# v1.15.2 – Rettelse: design og logo manglede efter v1.15.1 (19-10-2026)
- Opdateringspakken til v1.15.1 manglede mappen assets (Atea-farver, skrift og logo), fordi pakkeværktøjet kun tog filer i hovedmappen med.
  Hvis programmet ikke allerede havde mappen fra v1.15.0, mistede siden al opsætning. v1.15.2 indeholder alle 41 filer inkl. assets.
- Ingen andre ændringer i forhold til v1.15.1.

# v1.15.1 – Find enhed (serie-/instansnummer på tværs af alt) (19-10-2026)
- Nyt søgefelt øverst: "🔎 Find serie- eller instansnummer". Søger i ALLE CCW-R-linjer (Service, Licenser og Subscriptions –
  også linjer, der ikke er med i seneste eksport, og linjer fravalgt i Navision), i PMC og i gemte tilbud.
- Resultatet viser hvor enheden ligger og hvorfor den evt. er skjult i de normale visninger
  (fx "Ligger under Subscriptions i CCW-R (Meraki-hardware)", "Ikke i seneste eksport", "Fravalgt i Navision", "Under EA").
  "Vis" åbner den rigtige visning med de nødvendige filtre slået til; tilbud kan åbnes direkte.
- Årsag til fejlen med Meraki-serienumre: Meraki-hardware (fx MS250) ligger i CCW-R under Subscriptions. Den vises ikke i Service,
  og Subscriptions-visningen søgte ikke på serienummer. Nu findes de via Find enhed.
- Søgning på serie- og instansnummer ignorerer bindestreger og mellemrum i Service, Licenser, Fornyelsesoverblik og Find enhed
  (Q2MW-GJUN-RXLB = Q2MWGJUNRXLB).

# v1.15.0 – Kundekartotek: samlet kundeoverblik (19-10-2026)
- Kundekortet har nu fanerne Overblik · Service · Licenser · Subscriptions, så alt på kunden kan ses ét sted.
- Konto-vælger: Cisco samler kunden under én koncern (End Customer GU) med flere konti (End Customer ID).
  Vælg "Hele koncernen" eller én konto – Service, Licenser og Subscriptions følger valget, og fanerne viser antal.
- Service og Licenser: samme visning som under Service/Licenser (CCW-R), men kun kundens linjer – med de samme filtre,
  søgning, nøgletal og Excel-lignende kolonnefiltre/sortering (klik på en kolonneoverskrift).
- Subscriptions: samme visning som under Subscriptions – klik på kundenavnet for at se licenslinjerne. Status, Service Agent og
  Notice/kommentar kan rettes direkte og ses også under Subscriptions. Statuskort og "Kræver handling" virker på kundens subscriptions.
- Subscriptions kobles til kunde og konto via Subscription ID i CCW-R; ellers via det koblede kundenavn (samme regler som i v1.13.0).
- På datafanerne skjules kundelisten til venstre automatisk for at give plads til tabellerne. "☰ Kundeliste" viser den igen.
- Overblik: tallene for Service-, Licens- og Subscription-linjer har et "vis"-link direkte til fanen.
- Teknisk: afgrænsningen sættes på serveren (koncern.scope) og kan ikke styres fra URL'en. Ingen ændringer i data.

# v1.14.1 – Atea-design, del 2: Excel og PDF (18-10-2026)
- PDF-kundetilbud: Ateas skrift Inter er nu indlejret (følger med programmet i assets/fonts – kræver ikke at Inter er installeret).
  Overskrifter i Atea grey-800, tekst i grey-600, tabeller med grey-50-overskrift og diskrete grey-25-striber. Grøn bruges som accent
  (slogan, linje i sidefoden og totalbjælke). Skarpere logo lavet ud fra Ateas officielle SVG. Webadresse skrives "atea.dk" (uden www).
- Excel-kundetilbud: samme farver; Arial som før (Ateas regel for Office-filer – findes på alle pc'er). Skarpere logo.
- KAM-pakke og EA-kandidater (Excel): Arial og Atea-farver. Grafen "Udløb pr. måned" bruger Ateas sekundærfarver.
  "INTERNT"-markeringen er stadig rød.
- Kundeoverblik og "Eksportér filtrerede til Excel" (PMC): fik før ingen formatering. Nu: fed overskriftsrække på lysegrå baggrund,
  låst overskrift, filtre på alle kolonner og fornuftige kolonnebredder.
- Uændret med vilje: Navision-journalen (skal indlæses i Navision med præcis samme opbygning).
- Teknisk: nyt modul atea_style.py med fælles farver/skrift til eksporter. Inter TTF-filer tilføjet i assets/fonts (SIL OFL-licens).

# v1.14.0 – Atea-design, del 1: fundament og statusmærker (18-10-2026)
- Programmet følger nu Ateas designsystem (design.atea.com). Kun udseendet er ændret – ingen funktioner, beregninger eller data.
- Farver: alle 234 tidligere farvekoder er erstattet af Ateas palet (grøn, grå, teal, rød, gul, blå, orange) via fælles
  farvevariabler i assets/atea-tokens.css. Grøn bruges som accent (primærknapper, aktiv menu, markering) – ikke til overskrifter.
- Kontrast: al tekst opfylder WCAG AA (mindst 4,5:1). Lysegrå hjælpetekst er gjort mørkere, gul tekst på lys gul ligeså.
- Skrifttype: Inter (Ateas skrift) ligger nu lokalt i programmappen (assets/fonts) og virker uden internet. Licens: SIL OFL.
- Logo: Ateas officielle grå SVG-logo i topbjælken og menuen.
- Statusmærker: fælles farver for Booket (grøn), Fravalgt/tabt (rød), Udestående (gul), Under EA (blå), Info/PMC (teal),
  Udløbet/neutral (grå) og Risiko/overdue (orange). Statusvalget i Fornyelsesoverblik og Subscriptions farves efter gruppe
  (samme grupper som Min uge). Teksten bærer stadig betydningen – farven er en hjælp.
- Min uge: "Fravalgt / tabt" i grafen er nu rød (før grå), så grafen følger statusfarverne.
- Hjørner, skygger, fokusmarkering (2,5 px sort ramme ved tastaturbrug) og modal-baggrund følger Atea. Mindre "hop" ved hover.
- Teknisk: nye filer i mappen assets/ (serveres kun fra en fast liste). Excel/PDF-eksporter er uændrede.
- Næste del (v1.15): tabeller og filtre, knapper/formularer, modaler og Atea-ikoner i stedet for tegn i menuen.

# v1.13.0 – Kundekartotek på koncernniveau (18-10-2026)
- Kundekartoteket er bygget om: Koncern (Cisco End Customer GU) → selskaber (End Customer ID) – samme opbygning som EA Finder.
- Kundenavne fra PMC, Subscriptions og tilbud kobles automatisk via instans-, serie- og subscription-nummer (ikke gæt på navne);
  eksakte navne og godkendte aliaser bruges som reserve. Navne, der ikke kan kobles sikkert, står under fanen "Ikke koblet",
  hvor de kan knyttes til en koncern eller oprettes som egen kunde.
- Koncernkortet viser: åbne/udløbne/bookede fornyelser (uden linjer under EA og fravalgte), service- og licenslinjer, subscriptions,
  tilbud (klik for at åbne), EA-status, selskaber og hvilke kundenavne der er koblet. Genveje: "Vis fornyelser" og "Vis i EA Finder".
- Ansvarlig og noter på koncernniveau. Kontaktpersoner ligger på koncernen som standard og kan knyttes til et bestemt selskab ("Gælder for").
- Selskaber kan flyttes til en anden koncern (fx ved opkøb), hvis Ciscos GU ikke passer.
- Eksisterende kundekort (ansvarlig, noter) og kontaktpersoner flyttes automatisk med til den rigtige koncern, når de kan kobles.
  Intet slettes; de gamle data ligger fortsat i databasen. Forberedt til Navision-debitornummer pr. selskab senere.

# v1.12.1 – Sikrere genbrug af egne rettelser ved ny PMC-import (18-10-2026)
- Egne rettelser i "Status på kunden" (AE) og "Kommentar" (AD) genkendes nu på instansnummer og derefter serienummer + produkt,
  hvis kunde/produkt-nøglen ikke matcher – fx når Debitor Navn er ændret i den nye fil. Tidligere gik rettelsen tabt i det tilfælde.
- Efter import vises en kvittering: antal genbrugte rettelser, hvor mange der blev fundet via instans/serie, og hvor mange der hører til linjer,
  som ikke er i den nye fil (de gemmes og bruges igen, hvis linjerne kommer tilbage).

# v1.12.0 – Konkurrence og Dagens joke på Min uge (18-10-2026)
- Nyt afsnit "🎉 Konkurrence" på Min uge (kan skjules med "Skjul" – huskes i browseren):
  🏆 Top 3 – booket % af egne linjer med udløb i kvartalet (min. 3 linjer; viser top 3 + din placering),
  🧹 Oprydningspokalen – flest linjer fra tom status til rigtig status i denne uge,
  🔥 Streak – uger i træk uden udløbne linjer uden booking,
  🌡️ Teamets termometer – booket værdi mod teamets kvartalsmål (konfetti når målet nås, én gang pr. kvartal),
  ⭐ Ugens highlights – største booking, ugens redning (booket en udløbet linje) og flest bookinger.
- Badges: Rent bord, I flammer, Oprydder, 25/100 booket, Tidlig fugl, Redningsmand, Mål nået, EA-jæger.
- 😄 Dagens joke (ny hver dag).
- Nyt: programmet registrerer statusskift i PMC – når status ændres i programmet, og når en ny PMC-fil har en anden status end den forrige.
  Det er grundlaget for ugens tal. Linjer under EA tæller ikke med.

# v1.11.11 – Linjer under EA vises ikke som almindelig fornyelse (18-10-2026)
- Nyt: programmet genkender linjer under en Cisco Enterprise Agreement ud fra seneste CCW-R-import:
  1) linjen er selv en EA-subscription (fx E3-N-…), 2) Related Subscription ID peger på en EA-subscription,
  3) Service Level = EAEMB (også PMC's D Service Level), 4) Next True Forward er udfyldt. Match på instans-, ellers serienummer.
- Fornyelsesoverblik (PMC): ny vælger "Skjul linjer under EA" (standard) / "Vis også linjer under EA" / "Kun linjer under EA",
  et "EA"-mærke i Service-kolonnen (hold musen over for EA-type og subscription) og kortet "Under EA (skjult)".
  Dashboard, Excel-eksport og kopiering følger vælgeren.
- Min uge og "Spørg Renewal-data" tæller ikke linjer under EA med; Min uge skriver hvor mange der er udeladt.

# v1.11.10 – KAM-pakke: sortering pr. EA-type (18-10-2026)
- Ny første kolonne "EA-type" i fanen Data: Networking EA, Security EA, Collaboration EA, Data Center EA (licenser/subscriptions efter arkitektur) eller Services EA (servicekontrakter).
- Én fane pr. EA-type med kun de linjer (uden linjer fravalgt i Navision), sorteret efter slutdato – med filtre.
- Overblik: ny tabel "EA-typer i koncernen" øverst – score, har EA, antal linjer, licens- og servicelinjer, kontrakter, næste udløb, PMC-værdi og hvilken fane.

# v1.11.9 – Fravalg fra Navision følger serie-/instansnummer på tværs (18-10-2026)
- PMC-kolonne E "Servicetilstand" bruges nu overalt: Fravalgt (fravalgt i Navision), Tilvalgt, PMC (= set hos Cisco, men ikke fundet i Navision – vises som "Ikke i Navision").
- Match på instansnummer, ellers serienummer (samme regel som PMC-kolonnen i Service).
- Service og Licenser: ny kolonne "Navision" (kan filtreres), ny vælger "Skjul fravalgte i Navision" (standard) / "Vis også fravalgte" / "Kun fravalgte", og et kort med antal fravalgte.
- EA Finder: linjer fravalgt i Navision tæller ikke med i scorerne; kortet viser "X linjer er fravalgt i Navision og tæller ikke med".
- KAM-pakke: fanen Data har kolonnen "Navision (Servicetilstand)"; udløbskalenderen udelader fravalgte.
- Min uge og PMC-dashboardet: Servicetilstand "Fravalgt" tæller som fravalgt/tabt – aldrig som udestående. Klik fra Min uge giver samme tal i Fornyelsesoverblik.
- Rettelse: PMC-datofiltre (Fra/Til, Næste 30/90/365 dage) og "Spørg Renewal-data" forstår nu også tekstdatoer som 16-Nov-2026 – tidligere blev de tolket forkert.

# v1.11.8 – Min uge + KAM-pakke i EA Finder (18-10-2026)

## KAM-pakke i EA Opportunity Finder
- Nye knapper på hvert kundekort: "📊 KAM-pakke (Excel)" og "✉ Mail til KAM".
- Excel-arket (mærket INTERNT – må ikke videresendes til kunden) har fire faner:
  Overblik (koncern, selskaber, bedste EA-muligheder, argumenter, næste skridt, tabel pr. EA-område),
  Udløbskalender (antal linjer pr. måned og område + diagram + PMC-værdi), Data (alle CCW-R-linjer for koncernen
  med PMC-match, ansvarlig, status og Adjusted Opportunity – med filtre og frosne overskrifter) og Forbehold.
- "Mail til KAM": færdig mailtekst (emne, hvorfor nu, forslag til næste skridt), Kopiér tekst, Åbn i Outlook,
  Hent KAM-pakke og "Markér Sendt til KAM" (sætter EA-status på kortet).
- Afsender hentes fra "Vis for" på Min uge.

## Min uge: personlig startside med prognose og kvartalsmål
- Nyt menupunkt øverst: "Min uge" (Overblik). Siden åbner automatisk, når Dataindsamling er slået til.
- "Vis for": vælg dig selv eller Hele teamet (huskes i browseren).
- Nøgletal (klikbare – åbner den filtrerede visning): Udløbet uden booking, Udløber inden 30 / 31–60 / 61–90 dage, Mangler status (≤ 90 dage), Subscriptions der kræver handling, Tilbud der afventer kunden.
- "Kunder at tage fat i": kunder med åbne linjer, der er udløbet eller udløber inden 90 dage (klik = kundens linjer i Fornyelsesoverblik).
- "Tilbud der afventer kunden": seneste version af tilbud med status Sendt til kunden / Afventer svar, ældste først (klik = åbn tilbuddet).
- Prognose: booket / udestående / fravalgt pr. udløbsmåned (2 måneder tilbage, 12 frem), værdi eller antal, tooltip og tabelvisning.
- Kvartalsmål for indeværende og næste kvartal pr. medarbejder eller team: booket mod mål, mangler til mål, udestående i kvartalet.
- Advarsel, hvis en importeret datakilde er mere end 8 dage gammel, eller PMC mangler.
- Fravalgt/tabt = Kunden har fravalgt, Linje annulleret, AP’er fravalgt, Anden partner, Cisco Case Tabt. Ingen ændringer i tilbud, beregninger eller import.

# v1.11.7 – slutkunde, Price Protection, valuta, backup og fejllog (17-10-2026)
- Flere slutkunder i samme CCW-R-fil: kun den valgte slutkundes servicelinjer importeres. Programmet afviser importen, hvis filen har flere slutkunder, og der ikke er valgt én.
- Nyt felt "Cisco Price Protection udløber" på tilbuddet. Tilbud er gyldige i 30 dage, dog højst til 5 dage før Price Protection udløber. PDF og Excel-kundetilbud bruger samme regel, og Excel viser nu også "Gyldigt til".
- Feltet udfyldes automatisk, hvis CCW-R-filen har et felt/kolonne med "Price Protection" i navnet og en entydig dato. Ellers indtastes datoen manuelt. Tvetydige datoer (fx 03/04/2027) gættes aldrig.
- Er Price Protection for tæt på tilbudsdatoen, kan tilbuddet ikke oprettes/gemmes/eksporteres, før datoen er rettet.
- Valutakurser: programmet prøver Python med Windows-certifikater (truststore), Windows curl og PowerShell med Windows-login/proxy. Certifikatkontrol er altid slået til. Den metode, der virker, huskes.
- Indstillinger → Valutakurser: "Test forbindelse" viser trin for trin, hvad der virker (proxy, DNS, forbindelse, hver metode). Valgfrit proxyfelt (http://server:port).
- Automatisk backup: databasen kopieres hver dag til mappen backups (seneste 30 gemmes). Knap "Tag backup nu" i Indstillinger.
- Fejlloggen skriver nu fejlbesked og hvor i koden fejlen skete – stadig uden kunde- og tilbudsdata.
- Stavningen af et medarbejdernavn er rettet; den gamle stavemåde tilføjes som alias, så data med den stavemåde stadig matches.

# v1.11.6 – sikkerhed: kun programmets egen side kan styre programmet (17-10-2026)
- Programmet laver en ny hemmelig sikkerhedsnøgle ved hver opstart. Alle ændringer (gem, import, opdatering m.m.) kræver nøglen.
- Andre hjemmesider, der er åbne i browseren, kan ikke længere sende kommandoer eller opdateringer til programmet.
- Forespørgsler med fremmed adresse (Host/Origin) afvises, så programmets data heller ikke kan læses fra andre sider.
- Programmet kan ikke vises inde i en anden hjemmeside (beskyttelse mod skjulte klik).
- Afviste forsøg skrives i Systemloggen som "Security: blocked …" (uden kunde- eller tilbudsdata).
- Hvis programmet er genstartet, mens siden var åben, beder programmet om at siden genindlæses (F5).
- Versionsnummeret står nu ét sted i app.py; diagnosefilen har korrekt versionsnavn.
- Ingen ændringer i tilbud, beregninger, filtre, import eller eksport.

# v1.11.5 – Excel-filtre i alle datatabeller (17-10-2026)
- Samme Excel-lignende kolonnefiltre som i Fornyelsesoverblik er nu også i Subscriptions, Licenser og Service: sortér, søg, afkryds værdier, (Tomme).
- Filtrene gælder alle linjer (ikke kun den viste side), kan kombineres med søgefelt, dropdowns og kort, og værdilisterne tager højde for de andre filtre.
- Rød knap "✕ Fjern filtre" til venstre over tabellen, når der er filter på; Nulstil fjerner også kolonnefiltre.
- Service: der kan filtreres på PMC-kolonnen (✓ instans / ✓ serie / Ikke i PMC). Datoer sorteres som datoer, Antal og Monthly Charge som tal.
- Fælles filterkomponent (colfilter.py + makeColFilter) bruges af alle fire tabeller.

# v1.11.4 – Excel-filtre i Fornyelsesoverblik (17-10-2026)
- Alle kolonneoverskrifter i PMC-tabellen har nu et filter som i Excel (klik på overskriften eller ▾): sortér A→Å / Å→A (datoer ældste/nyeste), søg i værdier, afkryds værdier, (Tomme).
- Filtrene virker på alle linjer (ikke kun den viste side) og kan kombineres; værdilisterne tager højde for de andre aktive filtre.
- Aktive filtre vises som grønne overskrifter og som chips over tabellen. Rød knap "✕ Filter" i Vælg-kolonnen fjerner alle filtre; Nulstil gør det samme.
- Eksport, kopiering og dashboard følger kolonnefiltrene.
- Excel-datotal (fx 46200) vises som dd-mm-åååå.

# v1.11.3 – Fuld skærmbredde (17-10-2026)

- Programmet bruger nu hele skærmbredden (tidligere maks. 1800 px for hele siden og 1320 px for indholdet).
  Tabeller med mange kolonner (PMC, Service, Licenser, Subscriptions, EA) får mere plads; tekstceller må være op til 420 px brede.
- Indstillinger → "Brug hele skærmbredden" kan slås fra for den tidligere visning (gemmes i browseren).
- På meget brede skærme (1900 px+) vises import-felterne i Indstillinger i tre kolonner.

# v1.11.2 – EA Finder: hjælpeguide (17-10-2026)

- Nyt "?"-ikon ved Excel-knappen i EA Opportunity Finder åbner en kort guide til kollegaer:
  arbejdsgang, hvordan et kort læses, scorer og farver, genveje, EA-statusser og vigtige forbehold.

# v1.11.1 – EA Finder: klikbare tal (17-10-2026)

- Kasserne øverst i EA Opportunity Finder er nu hurtigfiltre:
  Networking / Security / Collaboration / Data Center / Services EA viser kun den type, sorteret efter dens score;
  "Har allerede EA" viser koncerner med eksisterende EA; "Kandidater"/"Koncerner analyseret" viser alle. Klik igen for at nulstille.
- Tallene i typekasserne er nu uafhængige af de valgte EA-typer, så alle kasser altid vises.

# v1.11.0 – EA Opportunity Finder v2 (17-10-2026)

Ny EA Finder, der kigger på tværs af CCW-R (Service, Licenser, Subscriptions), Subscriptions-listen og PMC.

- Kunder samles på koncernniveau (Cisco End Customer GU). Hver koncern kan foldes ud pr. selskab (End Customer ID).
- Fire EA-typer vurderes hver for sig: Networking, Security, Collaboration og Services EA (Data Center vises også).
- Arkitektur bestemmes ud fra produkt, produktgruppe (Product Sub Type), beskrivelse og serviceniveau
  (testet mod 241 rigtige produktgrupper: 210 placeres; generiske koder som SSTC/SW placeres via produktnavnet).
- Eksisterende EA genkendes: E3-…, EA 3.0, ELA, EAEMB m.fl. Har en koncern allerede EA i en arkitektur, er den ikke kandidat dér,
  men kan findes med filteret "Har EA (fornyelse/udvidelse)". Services EA regnes som eksisterende, når mindst halvdelen af enhederne har EAEMB.
- Score 0–100 pr. type med forklaring på dansk:
  Software EA: licensvolumen (40), antal slutdatoer (25), antal kontrakter (15), subscriptions uden for EA (10), udløb inden 12 mdr. (10).
  Services EA: antal enheder med service (40), antal kontrakter (25), antal slutdatoer (20), mindst 10 % udløber inden 12 mdr. (15).
- Advarsler: høj andel med Last Date of Support passeret (tech refresh først), Cisco Networking Subscriptions, eksisterende EAEMB.
- Ansvarlig vises fra Subscriptions (agent) og PMC (Service Ansvarlig/KAM, via instans-/serienummer). PMC-match og bookede linjer vises.
- Filtre: søgning (koncern eller selskab), EA-typer, min. licenser (standard 25), min. enheder (standard 50), med/uden EA,
  næste fornyelse inden 90/180/365 dage, ansvarlig og EA-status.
- EA-status og note gemmes pr. koncern. Excel-eksport af den filtrerede liste med begrundelser og en forklaringsfane.
- Analysen mellemlagres og regnes kun igen, når data ændres (ca. 4 sek. ved 125.000 linjer, derefter øjeblikkeligt).
- Scorerne er indikatorer, ikke en afgørelse om Cisco EA-kvalifikation. Minimumsbeløb og programregler skal bekræftes med Cisco.
- Den tidligere EA Finder-logik (ea_finder.py) er bevaret til kundeopsummeringen i Fornyelsesoverblik.

# v1.10.5 – Subscriptions bygger på CCW-R (17-10-2026)

- Nyt: Subscriptions-visningen bruger Ciscos subscriptions fra CCW-R som grundliste (én række pr. Subscription ID).
  Import af CCW-R med filteret Subscriptions opdaterer listen automatisk. Tidligere importerede CCW-R-subscriptions tilføjes ved første opstart.
- Det interne Subscriptions-ark tilføjer fortsat Service Agent, status og noter (match på Subscription ID). CCW-R ændrer aldrig agent, status eller noter;
  Cisco EXPIRED/CANCELLED sætter dog livscyklusstatus som før. Workbench-filen kan stadig bruges og tilføjer Renewal Date, pris og linjedetaljer.
- Rettet: Item Type "Software"/"SOFTWARE" behandles ens (Excels filterliste viser kun én stavemåde). Software uden CON-servicekode = Licens.
- Diagnosetabellen viser nu alle linjer uden for filens hovedkategori.
- Datakilder: Workbench og internt ark registreres hver for sig (CCW-R tælles ikke som Workbench).

# v1.10.4 – CCW-R: hver kategori er sit eget øjebliksbillede (17-10-2026)

- Diagnose fra den rigtige Services-eksport viste: (a) 452 "ukendte" linjer er softwaresupport knyttet til en licens/enhed
  (numerisk kontrakt + serviceniveau som SSB, SSTCB, SWC, L1SWP, SW, ISV1 eller en parent). De genkendes nu automatisk som Service.
  (b) ca. 1.600 linjer er subscriptions med indbygget support (Sub…/SR… med EA 3.0, Cisco Networking Solution, ELA2, EAEMB, L0SPT).
  Cisco viser dem både under Services og Subscriptions.
- Rettet: En linje, der findes i både Services- og Subscriptions-eksporten, blev "flyttet" af den sidst importerede fil.
  Nu er kategorien en del af linjenøglen, så hver kategori afspejler sin egen CCW-R-liste. Eksisterende linjer omskrives automatisk.

# v1.10.3 – CCW-R-import: vælg Ciscos kategori (17-10-2026)

- Første test med den rigtige Services-eksport gav 88.881 Service, 1.618 Subscriptions og 452 Ukendt. Den automatiske fordeling pr. linje
  er derfor ikke sikker nok alene.
- Nyt: I forhåndsvisningen vælger man, hvilket filter (Line Category) der blev brugt i CCW-R: Services, Term Software eller Subscriptions.
  Så gemmes alle linjer i filen i den kategori (Ciscos egen kategori). "Automatisk pr. linje" kan stadig vælges ved blandede filer.
  Valget er forvalgt, når mindst 80 % af linjerne peger på én kategori.
- Nyt: Forhåndsvisningen viser en diagnosetabel over de linjer, der ikke automatisk blev Service/Licens (Item Type, status, serviceniveau,
  SKU-præfiks, Major/Minor, kontraktpræfiks, parent). Ingen kundedata.
- Teknisk: Linjenøglen indeholder ikke længere kategorien. Eksisterende nøgler omskrives automatisk ved opstart.

# v1.10.2 – Rettelser i brugerfladen (17-10-2026)

- Rettet: Teksten "\n" blev vist under "Trin 2 · Tilbudsoplysninger" på Opret tilbud.
- Rettet: Samme fejl i stylingen gjorde, at boksen "Trin 1 · Importér" på Opret tilbud ikke fik sit design.
- Ingen ændringer i data, import, beregninger eller tilbud.

# v1.10.1 – Venstremenu kan scrolles (17-10-2026)

- Rettet: Venstremenuen kunne ikke scrolles, når alle moduler var slået til, så nederste punkter kunne forsvinde på mindre skærme.
- Menupunkterne fylder lidt mindre i højden.

# v1.10.0 – Datagrundlag: Cisco CCW-R Service og Licenser (17-10-2026)

Nyt
- Ny import under Indstillinger: "Cisco CCW-R · Service, Licenser og Subscriptions".
  Brug CCW-R → Subscriptions & Services → Assets → Select All on All Pages → Export → Custom Report (alle kolonner gemt med Save) → XLSX.
- Forhåndsvisning før import: antal linjer pr. kategori, statusser og advarsler. Intet gemmes, før der trykkes "Importér".
- Kategorier pr. linje: Service SKU "CON-…" eller Item Type CABLE/CARD/CHASSIS/SOFTWARE = Service; Item Type "Software" = Licens;
  tom Item Type + Subscription ID "Sub…/SR…" = Subscription; øvrige = "Ukendt kategori" (gættes aldrig).
- Linjer slettes aldrig. Linjer, der mangler i en ny eksport af samme kategori, markeres "Ikke i seneste eksport".
- Alle CCW-R-kolonner gemmes (nøglefelter som kolonner, resten som rådata), inkl. Cisco End Customer ID og koncern (GU).
- Nye menupunkter under Dataindsamling: Licenser og Service – med søgning, filtre (status, serviceniveau/licenstype,
  produktgruppe, slutdato, Last Date of Support, ikke i seneste eksport) og sideinddeling.
- Service viser, om linjen også findes i seneste PMC-import (match på instansnummer, ellers serienummer).
- Indstillinger: "Datakilder · sidst opdateret" for CCW-R (3 kategorier), Workbench, internt Subscriptions-ark og PMC. Ældre end 8 dage markeres.
- Upload-grænse for CCW-R-filer: 90 MB. Store filer læses løbende (testet med 90.000 linjer: ca. 1 minut).

Rettet
- Subscriptions: Når Workbench-filen blev importeret før det interne Subscriptions-ark, blev Status og Notice fra det interne ark ignoreret
  (kun agenten blev overført). Nu overføres de også. Manuelle ændringer i værktøjet går fortsat forud.
- Navigation: funktionen history() overskrev browserens history-objekt, så adresselinjen ikke blev opdateret ved klik i menuen.
  Funktionen er omdøbt; F5 bliver nu i den valgte visning.
- Diagnostikfil viste versionsnummer 1.9.58; viser nu den aktuelle version.
- renewals-system.log er fjernet fra installationspakken (logfilen på pc'en bevares).

Uændret
- Tilbudsmodulet, PMC-import, Subscriptions-import, EA Finder og Kundekartotek fungerer som i v1.9.59.
- renewals.db overskrives ikke. Nye tabeller (ccwr_lines, ccwr_stage, ccwr_imports) oprettes automatisk.

Testet (med syntetiske data, ikke rigtige kundedata)
- 35 automatiske tests: eksisterende importer, forhåndsvisning, kategorier, genimport, filtre, PMC-match, datakilder, fejlhåndtering, 90.000 linjer.
- Browser-test af nye og eksisterende visninger; opdatering fra v1.9.59 med eksisterende database.
- Skal testes af brugeren på Windows med de rigtige CCW-R-filer: tal pr. kategori skal stemme med CCW-R (fx Services 86.684, Term Software 34.217, Subscriptions 2.839).

Version 1.9.51 – PDF: forbedret afstand i tilbudshovedet, Dato som separat felt.
Version 1.9.50 – rettet placering af Cisco-logo og Preferred Partner i PDF-footer.
Version 1.9.48 – rettet opdateringskompatibilitet med bibliotek i undermappe.

# v1.9.47 – PDF og Excel ensartet, Debitor nr. og faste felter (TEST)

- Kundetilbud PDF og Excel har samme Atea-grønne farve (#008000), slogan og layoutstruktur.
- Debitor nr. (Navision) gemmes med tilbuddet og medtages i PDF/Excel.
- Opret tilbud-felter har fast gitter og ens højde.
- Fjernet generisk afsenderhilsen fra PDF.
- Navision Journal-eksportens eksisterende kolonner er bevaret.
- TEST: Ingen eksport må sendes til kunder eller importeres i Navision uden kontrol.
- Opdater via Indstillinger > Opdatér programmet. renewals.db må ikke overskrives.

# v1.9.45 – samlet tilbudsside og scroll (15-10-2026)

- Opret tilbud, Servicelinjer og Gemte tilbud vises på samme sammenhængende side.
- Venstremenuens tre tilbudspunkter scroller til sektionen; klik på Opret tilbud nulstiller ikke længere data.
- En særskilt 'Start nyt tilbud'-knap nulstiller efter bekræftelse.
- Alle filtrerede servicelinjer vises i en selvstændig tabel med lodret/vandret scrolling og fast tabeloverskrift.
- Fjerner tidligere visning med kun fem linjer; markering, filtre og redigering bibeholdes.
- Roadmap leveres som separat dokument; fase 2 af 360° er planlagt, ikke implementeret i denne udgave.
- Testversion. Eksport, Cisco-mapping og priser skal kontrolleres før kundeafsendelse.

# v1.9.44 – testopdatering (15-10-2026)

- Fjernet Tilføj medarbejder fra Opret tilbud; medarbejdere vedligeholdes kun under Indstillinger.
- Standardmedarbejdere oprettes kun hvis de ikke allerede findes. Eksisterende medarbejdere ændres ikke. (Fra v1.19.0: kun et fiktivt eksempelhold i en helt ny installation.)
- Design C PDF: enhedspris og linjetotal i separate kolonner, samt varenummer, beskrivelse, serienummer, instans og Subscription ID når disse findes i tilbudslinjen.
- Priser ekskl. moms og forbehold om fejl og prisændringer.
- Tilbud, kundenummer, CVR og faktureringsadresse kan endnu ikke vises, hvis data ikke findes i programmets tilbudsmodel. Disse kræver særskilt datamodel/import og er ikke opfundet.
- Price Protection-regel virker kun, når datoen er gemt på tilbuddet; CCW-R import skal fortsat verificeres.
- Stadig lokal testversion, ikke godkendt til kundeafsendelse.

VERSION 1.9.43 – Design C (Premium) PDF-test
- Nyt premium-layout med landskabsillustration.
- Instance vises på separat linje under S/N.
- Fjernet fire dekorative bokse.
- Gyldighed 30 kalenderdage, eller Price Protection minus 5 dage når feltet findes.
- PDF er testudgave og skal gennemgås før kundebrug.

## v1.9.33 – fejlrettelser og tydelig medarbejderoversigt (15-10-2026)
- Rettet fejl i Kundekartotek: manglende HTML-elementer til visning og oprettelse af kundealiaser.
- Medarbejderregister viser nu tydelige rækker med navn, initialer, aliaser, status, Redigér og Deaktivér.
- Viser antal registrerede medarbejdere og ukendte importerede navne.
- Forsøg på at gemme eksisterende visningsnavn opdaterer eksisterende medarbejder frem for at oprette dublet.
- Ukendte navne kan godkendes som alias eller oprettes som nye medarbejdere.
- Eksisterende renewals.db skal genbruges, men tag backup før test.
- Ingen ændringer i Navision Journal eller databasens eksisterende poster.

# Cisco Renewals Manager v1.9.32

## Ændringer i v1.9.32
- CCW-R drag-and-drop læser **End Customer Name** fra kolonne AE (ikke Atea Bill to Name) og udfylder Kunde-feltet, når filen har én entydig slutkunde.
- Kundenavne sammenholdes med kundekartoteket. Godkendte aliaser og sikre tegnvarianter som Orsted a/s / Ørsted a/s genkendes.
- Kundekartoteket kan gemme manuelt godkendte aliaser. Forskellige juridiske selskaber sammenlægges ikke automatisk.
- Flere slutkunder i samme eksport kræver manuelt valg. Det oprindelige Cisco-kundenavn vises ved import.
- Eksisterende database og data bevares. Testversion; Navision/PDF stadig ikke produktionsgodkendt.

## v1.9.31 – Kundekartotek (testversion)
- Fælles kundeliste fra Subscriptions, tilbud og manuelt oprettede kunder.
- Kundeansvarlig, interne noter, flere kontaktpersoner, produktområder og valgfrit Subscription ID.
- Kundeoplysninger gemmes separat og overskrives ikke ved import.
- Viser relaterede subscriptions og tilbud. Ingen automatisk kundesammenfletning; forskellige stavemåder kræver senere afklaring.
- DG-forslag, kontaktvalg ved tilbudsafsendelse og integration med PMC er ikke implementeret endnu.
- Lokal testversion; ikke godkendt til fælles drift.

# Cisco Renewals Manager v1.9.30

## Nyt i v1.9.30 – medarbejderstyring
- Registrerer navne fra seneste PMC-import, Subscriptions og gemte tilbud, med datakilde og antal. Ingen automatisk sammenblanding.
- Ukendte navne kan oprettes som nye medarbejdere eller knyttes som alias til en eksisterende medarbejder.
- Navn, initialer, aliaser og aktiv/deaktiveret administreres i Indstillinger.
- Overdragelse af nuværende subscriptions til en aktiv medarbejder; manuelt valg bevares ved Cisco-genimport og logges i employee_transfer_log.
- Deaktivering sletter ikke historik. Nye medarbejdere kan oprettes før import.
- Ingen standard-/demo-medarbejdere indsættes længere automatisk i nye installationer.

### Begrænsninger
- PMC-overdragelse er endnu ikke implementeret; PMC-kildedata og historiske tilbud ændres ikke ved overdragelse.
- Alias-sammenkædning ændrer visning og filtrering, men ikke originalværdier i importerede filer.
- Lokal testversion: ingen adgangskontrol. Central drift kræver Atea IT-godkendelse.
- Tag backup af renewals.db før opdatering. Eksport til Navision/kunder er stadig testfunktion.

---

# Cisco Renewals Manager – samlet README

## v1.9.29 – 14. oktober 2026

- **Servicelinjer:** Viser nu tydelig overskrift `Kunde – Navision Gentegningskladde nummer`, automatisk opdateret ved import, redigering og åbning af gemte tilbud.
- **Automatisk kladde:** Ændringer gemmes med kort forsinkelse i den lokale SQLite-database (`quote_autosave`). Ingen nye officielle tilbudsversioner oprettes automatisk. Ved genstart tilbydes gendannelse af kladden. Status viser afventende/gemmer/gemt/fejl. `Gem og opdater (ny version)` opretter fortsat en officiel version og rydder kladden efter vellykket gemning.
- **Navision Journal:** Sammenlignet mod `Tilbud 1015351_Y1 Orsted as 25-09-26.xlsb`, fanen `Journal`, og CCW-R `252332707 (3).xlsx`: 52 servicelinjer matcher på produkt, serie, instans, antal, servicelevel og salgspris efter rettelse af **Atea Basic**-mapping fra Cisco PSRT til `AS BASIC EU 8X5XNBD`. Cisco nettopris 8.432,11 USD, beregnet salg 62.844,86 DKK med kurs 6,707724 og 10 % DG. Den gamle Excel-total er 62.844,74 DKK (12 øres afrundingsforskel, fordi vi afrunder per linje).
- **Sikkerhed:** Journal-eksport med Premium stoppes med en tydelig fejl, indtil Premium-servicelevel er verificeret. Journal forbliver TEST og må ikke importeres i Navision uden manuel kontrol.
- **Teknisk test:** Python-kompilering, JavaScript-syntaks, lokal HTTP-test af kladde-API, sammenligning af 52 Journal-linjer. Praktisk browsertest, genstartsgendannelse i Windows, og Navision-import er ikke testet.

## Installation og opdatering

1. Luk den gamle programversion og tag backup af `renewals.db`.
2. Pak den nye ZIP ud i en ny mappe.
3. Kopiér `renewals.db` fra den gamle mappe til den nye.
4. Start `START_WINDOWS.bat`.
5. Kontroller automatisk gemning ved at ændre DG, vente på teksten `Alle ændringer gemt automatisk (kladde)` og genstarte programmet.

## Kendte begrænsninger

- PDF, kunde-Excel og Journal er fortsat TEST-eksporter.
- Premium-mapping til Navision er endnu ikke verificeret.
- Journalens enhedspris kan have flere decimaler end Navision accepterer; test i Navision mangler.
- Kladde-gendannelse gemmer kun ét aktuelt arbejdsudkast ad gangen (ikke flere parallelle udkast).

---

## v1.9.28
- Overdue på Subscriptions efter End Date: 1–30 dage gul, over 30 dage rød. Datoen alene skjuler ikke en subscription.
- Auto Renewal-kolonne fra Cisco Auto Renewal Term: 0 = Nej, 12/36 = måneder.
- Eksisterende Service Agents, noter og arbejdsstatus bevares ved import.
- Importér Cisco-filen igen for at udfylde de nye datafelter.

## v1.9.27
- PMC Fornyelsesoverblik viser Servicetilstand (kolonne E) og TableName/datamarkering (kolonne A) pr. linje, også i Excel-eksport.
- Kolonne A er kun kildens markering; programmet kan ikke bekræfte, om en linje mangler i Navision uden et Navision-udtræk.
- Genimportér PMC-filen for at udfylde de nye kolonner. Eksisterende brugerrettelser bevares.

## v1.9.26 – PMC datoer fra kolonne L og M

- Fornyelsesoverblik viser nu både `[D Item End Date]` (kolonne L) og `[N Item End Date]` (kolonne M) som særskilte kolonner ved siden af Udløber.
- Begge felter importeres fra PMC-arkets `Data`-fane og medtages i PMC Excel-eksporten.
- Eksisterende databaser opgraderes automatisk; genimportér PMC-filen for at udfylde de nye datoer.
- Interne kommentarer, statusser og tilbud bevares ved opdatering.

## v1.9.25 – Cisco-status og udløbsfiltrering

- Standardvisning skjuler kun subscriptions med Ciscos eksplicitte status EXPIRED eller CANCELLED/CANCELED. Gamle datoer alene skjuler **aldrig** en subscription. ACTIVE/OVERDUE med overskredet fornyelsesdato forbliver synlige.
- Søgefeltet kan fortsat vise EXPIRED/CANCELLED, og afkrydsningen gendannes, når søgningen ryddes.
- Cisco CSV-værdier, som er kodet som JSON-lister (fx `["UMBRELLA-SUB"]`), vises som normale værdier.
- Interne Service Agents, statusser og noter bevares ved import. Ændringer er ikke testet med en ny fuld Cisco CSV fra brugeren.
- Eksporter er stadig TEST og skal kontrolleres inden brug i Navision/kundekommunikation.

## v1.9.24 – CSV-import til Subscriptions

- Under Indstillinger → Subscriptions kan du nu uploade eller trække og slippe både `.xlsx` og `.csv`. PMC-import er fortsat `.xlsx`.
- CSV genkendes ud fra kolonneoverskrifter: Cisco line-level, Cisco header eller Atea header (med kolonnen Service Agent).
- Understøtter UTF-8 (og BOM), Windows-1252, komma, semikolon og tabulator.
- Cisco-medarbejdere tildeles ikke som Atea Service Agent. Eksisterende interne noter, statusser og manuelle agentvalg bevares ved import.
- Header-only CSV opdaterer ikke eksisterende licenslinjer; linjevis CSV opdaterer licenslinjer for de inkluderede subscriptions.
- **Vigtigt:** Tag backup af `renewals.db` og kopier den fra den tidligere installation. CSV-eksporters kolonner kan variere, så test med en konkret Cisco CSV-fil anbefales.

---

# Cisco Renewals Manager – v1.9.23

## Nyheder v1.9.23 – medarbejdere, initialer og aliaser
- Indstillinger > Brugere / medarbejdere: opret, redigér og deaktivér medarbejdere.
- Frit visningsnavn, initialer og kommaseparerede aliaser, fx Anna / ANDA / Anna Andersen.
- Medarbejderregister gemmes i renewals.db, så det følger med ved versionsskift.
- Kendte aliaser vises under samme visningsnavn i PMC og Subscriptions, også ved filtrering. Originale kildeværdier bevares i databasen.
- Alias-kollisioner mellem aktive medarbejdere afvises.
- Eksisterende historik, noter og manuelt tildelte serviceagenter ændres ikke ved oprettelse af aliaser.
- Ukendte navne fra lokalt medarbejdervalg og gemte tilbud listes i Indstillinger til manuel afklaring. Automatisk genkendelse af alle ukendte PMC/Cisco-navne i brugerfladen er endnu ikke fuldt implementeret.
- Eksisterende medarbejderliste i browserens localStorage kan stadig forekomme i dropdowns; opret de korrekte medarbejdere i Indstillinger og knyt gamle værdier via aliaser.

## Test
- Python-kompilering, JavaScript-syntaks og medarbejder-API / alias-match testet med midlertidig SQLite-database.
- Browser-UI og større PMC-import skal fortsat brugertestes.

## Opdatering
1. Luk programmet.
2. Tag backup af renewals.db.
3. Pak ZIP-filen ud i en ny mappe og kopiér renewals.db til den nye mappe.
4. Start START_WINDOWS.bat.

---

# Cisco Renewals Manager

## Seneste version: v1.9.22 (14. oktober 2026)

- Adskilt navigation: Fornyelsesoverblik, Subscriptions, EA, Indstillinger og hvert tilbudspunkt vises separat.
- Fornyelsesoverblik er startside. Navigationsskift bevarer formularens data i browserens aktive session.
- Tydelig kundeoverskrift ved åbning og redigering af tilbud.
- Tydelig knap **Gem og opdater (ny version)** samt status under gemning.
- **Ikke færdigt:** Automatisk servergemning, medarbejder-aliaser og deaktivering af medarbejdere. Disse kræver særskilt implementering og test.
- **Testversion:** Navision-eksport og kundetilbud kræver fortsat manuel kontrol.

## Opdatering

1. Luk den tidligere version.
2. Pak ZIP ud i en ny mappe.
3. Tag backup af og kopiér `renewals.db` fra den gamle mappe til den nye.
4. Start `START_WINDOWS.bat`.

## Tidligere README-tekster og versionsnoter

## README.txt

CISCO RENEWALS MANAGER v0.4 – LOKAL TESTPROTOTYPE

START:
1. Udpak hele ZIP-filen til en mappe på din Windows-computer.
2. Dobbeltklik START_WINDOWS.bat (kræver Python installeret).
3. Åbn http://127.0.0.1:8765 hvis browseren ikke åbner automatisk.
4. Før første PDF-eksport: kør INSTALL_PDF.bat (installerer reportlab fra PyPI).
   Excel-import og Excel-eksport virker uden ekstra Python-pakker.

NYT I v0.4:
- DG på hver linje. Basic følger overordnet DG medmindre linjen er manuelt ændret.
- Premium foreslår DG 40%; kan ændres manuelt.
- Søg og filtrér på produkt, beskrivelse, serie, service, Basic/Premium og fravalgte linjer.
- Markér alle filtrerede linjer og masseændr DG eller Atea-service.
- Kun fem servicelinjer vises i standardvisning; fold ud efter behov.
- Tilbudsansvarlig, status, arkiv og papirkurv (blød sletning).
- PDF-testtilbud og Excel-testtilbud; minor lines skjules i kundeeksport.
- Eksisterende import, Journal-testeksport og versionshistorik videreført.

VIGTIGE BEGRÆNSNINGER:
- TEST: Journal og kundetilbud er IKKE valideret til produktion.
- Atea-logo er kun typografisk ATEA-tekst. Officielt logo/brandguide skal godkendes.
- PDF kræver reportlab; installation kræver eventuelt IT-rettigheder/netværksadgang.
- 'Service level' i CCW-R er en separat Cisco-kolonne; Atea Basic/Premium er et nyt tilbudsvalg.
- Programmet kan ikke skrive til Navision, Cisco, P:-drev eller Microsoft 365.
- Status og arkivering er per gemt VERSION. De er ikke samlet på tværs af versioner.
- Ingen automatisk import af ansvarlig fra Cisco/PMC/Navision endnu.
- Ingen automatisk beskyttelse mod gentagen import af tidligere fravalgte produkter endnu.
- Ingen automatisk genkendelse af kundens kontraktvilkår eller Cisco-best-practice.
- Kun én lokal bruger; database gemmes i renewals.db ved siden af app.py.
- Lokal server er bundet til 127.0.0.1 og er ikke tilgængelig på netværket.

OBS: Start med en frisk mappe. Der følger ikke en renewals.db med.

---

## README_v0.5.txt

CISCO RENEWALS MANAGER v0.5 — LOKAL TESTVERSION

Start: dobbeltklik START_WINDOWS.bat og åbn http://127.0.0.1:8765.
Luk en tidligere version først (samme port 8765).

NYT:
- Ansvarlig medarbejder vælges i dropdown i tilbudsindstillinger.
- Tilføj egne medarbejdere (gemmes lokalt i browserens localStorage).
- Tildel og overdrag tilbud direkte i oversigten, uden ny prisversion.
- Ansvarshistorik for hvert tilbud (klik på ↺).
- Filtrer tilbud på ansvarlig medarbejder.
- Kundetilbud flyttet til punkt 5, vises kun ved klik på Vis kundetilbud.
- Store grafiske eksportknapper.

VIGTIGT:
- Eksisterende v0.4-database kan kopieres til denne mappe som renewals.db.
- Uden database starter programmet med tomt arkiv.
- Medarbejderlisten er lokal i den enkelte browser; den er IKKE fælles på tværs af computere.
- Cisco/PMC/Navision automatisk ansvarlig-identifikation er IKKE implementeret endnu.
- PDF/Excel/Journal er TEST-eksporter og må ikke bruges uden validering.
- Programmet er kun beregnet til lokal afprøvning; ingen brugerautentifikation.

---

## README_v0.6.txt

CISCO RENEWALS MANAGER v0.6 — LOKAL TESTVERSION

Start: dobbeltklik START_WINDOWS.bat, åbn http://127.0.0.1:8765.
Luk tidligere version før start (port 8765).

NYT I v0.6
- Punkt 1 hedder "Opret tilbud" med underoverskriften "Importér Cisco CCW-R".
- Vælg .xlsx ved klik i dropzone, eller træk og slip filen.
- Først når filen er valgt, aktiveres knappen "Opret tilbud".
- Importfejl vises under uploadfeltet; det aktuelle tilbud overskrives ikke ved mislykket import.
- Ved ny import oven i et åbent tilbud spørger programmet om bekræftelse.
- Eksportknapperne (Vis tilbud, PDF, Excel, Navision) er flyttet til punkt 3 og gjort kompakte.
- Punkt 5 er fjernet; punkt 4 er fortsat "Gemte tilbud og ansvarlige".
- Eksport kræver gemt tilbudsversion; ændringer i servicelinjer kræver ny gemning.

INSTALLATION
- Pak ZIP ud i ny mappe, og kør START_WINDOWS.bat.
- Ønsker du at bevare tidligere tilbud, kopier renewals.db fra den gamle mappe.
- PDF kræver muligvis INSTALL_PDF.bat én gang.

BEGRÆNSNINGER
- PDF, Excel og Navision Journal er TEST-eksporter, ikke godkendt til kundebrug eller Navision.
- Cisco/PMC/Navision automatisk medarbejderidentifikation mangler.
- Lokal prototype uden brugerlogin og uden ekstern hosting.

---

## README_v0.7.txt

Cisco Renewals Manager v0.7 – Atea/Cisco designopdatering

Nyt: Brugerleverede Atea- og Cisco-logoer, lyst design, grønne Atea-accenter, sidemenu og kompakte eksportkontroller.
Alle beregnings- og eksportfunktioner fra v0.6 er bevaret.

Start: START_WINDOWS.bat (Python kræves).
Testversion: Kundetilbud og Navision Journal er ikke valideret.
Hvis du vil beholde gamle tilbud, kopier renewals.db fra forrige programmappe.

---

## README_v0.8.txt

Cisco Renewals Manager v0.8 – lokal testversion

NYT
- Punkt 1 samler alle tilbudsindstillinger med CCW-R drag-and-drop.
- Obligatoriske felter: Kunde, Navision Gentegningskladde nummer, Ansvarlig, DG, valutakurs/kursdato og CCW-R fil.
- Tilbudsstatus starter som Kladde.
- Opret tilbud kan først vælges når formularen er udfyldt.
- Ved genbrug af gentegningskladdenummer advares brugeren om eksisterende versioner.
- 3 hovedsektioner: Opret tilbud, Servicelinjer og eksport, Gemte tilbud.
- Ingen automatisk ændring af valutakurs.

INSTALLATION
Pak ZIP ud og start START_WINDOWS.bat. Python skal være installeret.
Eksisterende tilbud kan beholdes ved at kopiere renewals.db fra gammel mappe.

ADVARSEL
Kunde- og Navision-eksporter er TEST og må ikke bruges produktivt før validering.

---

## README_v0.9.txt

Cisco Renewals Manager v0.9 – automatisk CCW-R forhåndsanalyse ved filvalg og drag & drop.
Cisco Quote Number, antal linjer og Quote Created By (fx anna.andersen@example.com) aflæses. Ansvarlig foreslås kun ved entydigt match i medarbejderlisten. Kunde og Navision Gentegningskladde nummer kræver manuel indtastning, hvis ikke dokumenteret i eksporten. Eksisterende manuelle værdier overskrives ikke. Opret tilbud er først aktiv efter vellykket filkontrol og obligatoriske felter.
PDF, Excel og Journal er fortsat TEST og ikke valideret til produktion.

---

## README_v1.0.1.txt

Rettelse: GET /api/pmc manglede i v1.0. PMC import lykkedes, men tabellen kunne ikke hente linjerne. v1.0.1 retter dette.

---

## README_v1.0.txt

Cisco Renewals Manager v1.0 – lokal testversion

NYT: Fornyelsesoverblik med import af PMC Excel, fanen Data.
- Importér Renewal 02-09-2026_test.xlsx eller senere PMC-filer med tilsvarende kolonneoverskrifter.
- Søg efter kunde, produkt, serienummer, instance-nummer, beskrivelse eller tilbudsnummer.
- Filtrér på Service Ansvarlig og udløb inden for 30/90/365 dage.
- Vis 50 linjer pr. side og klik på en kunde for at filtrere på kunden.
- Import af nyere PMC erstatter kun den lokale PMC-kopi; gemte tilbud berøres ikke.
- Kolonner matches ved overskrift, ikke position. Importen kræver en fane med navnet Data.

VIGTIGT: Testfilens Data-fane har 17.073 formaterede rækker, men kun 58 datalinjer med produkt/serienummer/instance. Derfor viser importen 58 reelle fornyelseslinjer. Den samme import understøtter større PMC-filer.

Programmet kører kun på 127.0.0.1:8765 og bruger ingen cloud- eller Atea-integration.
Start med START_WINDOWS.bat. Python skal være installeret.

Dette er en prototype. PDF/Excel/Journal er fortsat TEST-eksporter; valider dem før brug.
PMC er planlægningsdata og erstatter ikke verifikation i Cisco CCW-R og Navision.

---

## README_v1.1.txt

v1.1: Separate Fornyelsesoverblik og Tilbud via venstremenu. PMC: rækkevalg, kopier serienumre/instansnumre, kopier alle filtrerede instansnumre og Excel XLSX eksport. Ved ingen markering bruges alle filtrerede rækker. Markering bevares ved sideskift; ved eksport anvendes kun markerede rækker som også matcher de aktive filtre.

---

## README_v1.2.txt

Cisco Renewals Manager v1.2 – PMC-status, kommentarer og dashboard

- 'Status på kunden' (kolonne AE) kan redigeres på hver linje via dropdown.
- 'Kommentar' (kolonne AD) kan redigeres direkte. Gemmes, når feltet forlades.
- Dashboard følger de aktive filtre, herunder ansvarlig medarbejder.
- Status/kommentarer bevares ved næste PMC-import via en nøgle baseret på kunde, produkt, serienummer og instansnummer.
- Dashboardets beløb kommer fra [Adjusted Opportunity]. Valutaen er ikke verificeret.
- 'Booket' og 'Booket til EOS' tæller som booket. Fravalgte og annullerede linjer tæller ikke som udestående.

OBS: Hvis kunde, produkt, serienummer eller instansnummer ændrer sig i kildedata, kan en tidligere note ikke automatisk kobles til den nye linje.
Programmet er en lokal testversion; test venligst på en kopi af data.

---

## README_v1.3.txt

Cisco Renewals Manager v1.3 – Spørg Renewal-data

NYT: Lokalt dansk søgefelt øverst i Fornyelsesoverblik.
Eksempler: "Hvilke kunder har størst fornyelsesværdi?", "Hvilke ISE-fornyelser mangler booking de næste 90 dage?", "Hvad mangler at blive booket resten af året?".
Svar viser antal linjer, kunder, summeret Adjusted Opportunity og op til 10 kunder.

VIGTIGT: Dette er en lokal regelbaseret forespørgselsassistent, IKKE en generativ AI-model. Den kan kun fortolke understøttede nøgleord, produktnavne, statusser og perioder. Den sender ingen data til eksterne tjenester. Opportunity-valutaen er ikke verificeret.

Installation: Pak ud i ny mappe og kør START_WINDOWS.bat. Bevar tidligere data ved at kopiere renewals.db fra din eksisterende mappe, mens programmet er lukket.

---

## README_v1.4.txt

Cisco Renewals Manager v1.4 (lokal testversion)

Nyt:
- EA Opportunity Finder i venstremenuen: separate heuristiske scores for Software EA og Services EA.
- Filtrer EA-kandidater på medarbejder og kundenavn, registrer status og EA-note. Status/noter bevares ved PMC-genimport, hvis kundenavnet er uændret.
- 'Kundeoverblik på 10 sekunder' i EA Finder: statusfordeling, antal linjer, produkter, bookinger, ansvarlig, KAM, udløb og produktnoter.
- Dobbeltklik på kundenavn i PMC for at åbne samme kundeoverblik.
- Eget fra-/til-datofilter i PMC. Tom fra-dato betyder alle tidligere datoer; begge datoer er inklusive.

VIGTIGT:
- EA-scoring er lokal, regelbaseret og kun en screening. Ingen eksterne AI-kald og ingen Cisco-validering.
- Der er ingen bekræftelse af Cisco EA-berettigelse eller minimumsbeløb. Adjusted Opportunity må IKKE behandles som verificeret ACV/TCV.
- Kundeoverblik er en datadrevet opsummering, ikke generativ AI.
- Test på en kopi af databasen. Gem gerne en sikkerhedskopi af renewals.db før opgradering.
- Installer: pak ZIP ud, start START_WINDOWS.bat, importer PMC-data og vælg EA Opportunity Finder.

---

## README_v1.5.txt

Cisco Renewals Manager v1.5 – Kundeoverblik på 10 sekunder

NYT:
- Automatisk, lokalt resumé af kundens fornyelseslinjer, kommende udløb inden for 90 dage, bookingstatus og opfølgning.
- Regelbaseret opsummering af emner i produktkommentarer (tilbud, afventer svar, KAM-dialog, fravalg og EA).
- Konkrete forslag til næste handling baseret på kundens PMC-data.
- Indikation af mulig co-term/konsolidering ved mindst tre forskellige udløbsdatoer.
- Kundeoverblikket åbnes ved dobbeltklik på kundenavnet i PMC eller fra EA Finder.

Bemærk: Dette er IKKE generativ AI. Ingen eksterne AI-kald foretages. Reglerne er kun beslutningsstøtte og kan ikke bekræfte EA-berettigelse eller faktisk tilbudsstatus uden verificerede data.

Start START_WINDOWS.bat og behold eventuelt renewals.db fra tidligere version.

---

## README_v1.6.txt

v1.6: Automatisk kobling af PMC-linjer til gemte tilbud via Cisco instance/serienummer. Farvemarkeringer: gul kladde, blå sendt/afventer, grøn godkendt, grå afsluttet. Kun aktive tilbudslinjer tæller; slettede tilbud ignoreres. Status på kunden ændres ikke. Bemærk: hvis samme serienummer bruges på flere enheder, anbefales entydigt instance-nummer.

---

## README_v1.7.txt

v1.7: Separat Subscriptions-område under Fornyelsesoverblik. Import fra Subscription Details-Header, søgning, agent/status/dato-filtre, KPI, status og noter. Gemte redigeringer bevares ved genimport. Start START_WINDOWS.bat.

---

## README_v1.8.txt

v1.8: EA Opportunity Finder analyserer både seneste PMC-snapshot og Subscriptions. Software EA-score inddrager softwarelignende subscriptions. Services EA bygger fortsat på PMC-servicelinjer. Konservativ navnematching (store/små bogstaver og tegn); ingen automatisk sammenlægning af forskellige firmanavne. Visning af subscription-beviser på kundekort. Ingen ekstern AI eller Cisco eligibility-verifikation.\n

---

## README_v1.9.10.txt

v1.9.10 – Sprogvalg på kundetilbud

Vælg Dansk (standard) eller English under Opret tilbud. Valget gemmes pr. tilbudsversion og styrer kunde-PDF, kunde-Excel og tilbudsvisning. Navision Journal ændres ikke. Eksporter er fortsat TEST.

Ved opgradering: kopiér din eksisterende renewals.db til den nye programmappe, inden du starter.

---

## README_v1.9.11.txt

Cisco Renewals Manager v1.9.11 — 14 October 2026

Changes:
- Round selling amounts per line to two decimals using Decimal ROUND_HALF_EVEN.
- Customer Excel and PDF totals sum the displayed rounded line prices.
- Navision Journal unit selling prices retain enough decimal places to reconcile quantity x unit price to each rounded DKK line amount.
- Journal stays TEST pending actual Navision import validation, especially permitted unit-price precision.
- Navision Journal always uses DKK; foreign-currency customer quotes use selected currency.

Upgrading: copy renewals.db from the previous app directory into this directory before starting.

---

## README_v1.9.12.txt

v1.9.12: Servicelinjer i punkt 2 har kolonnerne fra den fremsendte skabelon. Kundens Excel-tilbud indeholder samme kundeegnede kolonner, men aldrig kostpris eller DG. PDF indeholder fortsat ingen kostpriser. Manglende felter (adresse, by, last support) vises tomme indtil datakilde foreligger. Navision TEST.

---

## README_v1.9.13.txt

v1.9.13: PMC fritekstsøgning er Unicode-case-insensitiv, herunder Ø/ø, Æ/æ og Å/å. Søgning omfatter kunde, produkt, serienummer, instans, beskrivelse og tilbud.

---

## README_v1.9.14.txt

v1.9.14 – Cisco CCW-R import
- Henter adresse fra AF/AG og by fra AH pr. servicelinje.
- Henter Last Date of Support fra C når feltet er udfyldt.
- Eksisterende gemte tilbud ændres ikke automatisk; genimportér CCW-R for at udfylde felterne.
- Kundetilbud eksporterer aldrig kostpriser eller DG.

---

## README_v1.9.15.txt

Cisco Renewals Manager v1.9.15
- Subscription import genkender Cisco 'Subscription Details-Line Level' og Atea 'Subscription Details-Header'.
- Import opdaterer via Subscription ID uden at slette andre subscriptions eller lokale noter/statusser.
- Cisco-licenslinjer vises ved klik på kunden; klik igen skjuler dem.
- Subscription ID åbner direkte i Cisco Commerce Workspace.
- EXPIRED/CANCELLED skjules som standard og kan vises via filter.
- Importstatus viser genkendt filtype og antal licenslinjer.
- Kopiér din renewals.db til den nye mappe inden opstart. Tag backup først.
Bemærk: Testversion. Større eksportfiler og direkte Cisco-login er ikke testet i kundemiljø.

---

## README_v1.9.16.txt

Cisco Renewals Manager v1.9.16
- Service Agent kan tildeles eller ændres direkte i Subscriptions-oversigten.
- Dropdown viser både lokale medarbejdere fra Indstillinger og agenter fra importeret Cisco-data.
- Lokale agentvalg gemmes separat og overskrives ikke af efterfølgende Cisco-/Atea-importer.
- Eksisterende renewals.db opgraderes automatisk med en ny kolonne i sub_edits.

---

## README_v1.9.17.txt

v1.9.17: Eksisterende Service Agent i tool bevares altid ved genimport fra Cisco eller Atea. Kun nye subscriptions får importeret agent. Agent kan ændres manuelt.

---

## README_v1.9.18.txt

Cisco Renewals Manager v1.9.18
- Subscription status choices now include Cancelled and Expired.
- Cisco CANCELLED/CANCELED/EXPIRED values update local status on reimport.
- When Cisco becomes active again, previous lifecycle status is cleared (or manual status restored).
- Service Agent and internal notes are preserved.
- Choosing Cancelled/Expired in status filter automatically shows inactive subscriptions.
Remember to copy your existing renewals.db into the new version folder.

---

## README_v1.9.19.txt

v1.9.19: Ved søgning i Subscriptions vises EXPIRED/CANCELLED automatisk. Tidligere visningsvalg gendannes når søgningen tømmes.

---

## README_v1.9.2.txt

Fokusvisning i Subscriptions: viser ikke-fravalgte og ikke-bookede subscriptions, som er udløbet eller udløber inden for 30 dage. Renewal Date bruges, ellers End Date. Agent- og søgefiltre virker samtidig. Knap kan slås fra igen.

---

## README_v1.9.20.txt

Cisco Renewals Manager v1.9.20
- Service Agent i Subscriptions kommer fra Atea Header-Excel eller manuel tildeling, ikke Cisco Line Level.
- Prioritet: manuel tildeling (også tomt valg) > seneste Atea Header > Ikke tildelt.
- Agentfilter har nu 'Ikke tildelt'.
- Ved Cisco-genimport bevares Atea-tildelinger og manuelle valg.
- VIGTIGT: Importér seneste Atea Header-fil igen for at fastslå korrekte agenter i en eksisterende database, særligt hvis tidligere versioner har importeret Cisco-medarbejdere.
- Tag altid backup af renewals.db før opdatering. Databasen er ikke inkluderet.

---

## README_v1.9.21.txt

v1.9.21: Subscription ID linker til Cisco i ny fane. Klik på kunden for at vise/skjule licenslinjer. Linjer viser antal, Unit Net Price, Monthly Charge og valuta når de findes i Cisco-udtrækket. Genimportér Cisco Line Level-filen for at udfylde prisfelter. Interne noter og agenter bevares.

---

## README_v1.9.3.txt

v1.9.3: Klikbar sjette dashboard-boks i Subscriptions: Kræver handling (udløbet eller næste 30 dage), ekskluderer Booket/Fravalgt. Boksen viser antal udløbne og kommende og reagerer på agent/søgefilter. Klik slår fokusfilter til/fra. Dato: Renewal Date, alternativt End Date.

---

## README_v1.9.4.txt

Dashboard-bokse i Subscriptions er klikbare og filtrerer tabellen til de præcise linjer bag tallet. Klik igen for at nulstille. Dashboardtællere baseres på søgning, agent og datoperiode og påvirkes ikke af aktivt kortfilter. Kritiske subscriptions sorteres ældst først.

---

## README_v1.9.5.txt

Subscriptions: Fravalgte skjules som standard fra tabellen. Checkbox Vis fravalgte inkluderer dem. Klik på dashboard-boksen Fravalgt viser dem automatisk. Dashboard-tal viser hele filtrerede datagrundlag, også når fravalgte er skjult i tabellen. Nulstil skjuler fravalgte igen.

---

## README_v1.9.6.txt

v1.9.6: PMC og Subscriptions import er flyttet til Indstillinger. Drag-and-drop og filvælger bruger eksisterende importendpoints. Serviceagenter kan tilføjes og fjernes fra den lokale medarbejderliste (browserens localStorage). Historiske data ændres ikke.

---

## README_v1.9.7.txt

Rettet manglende Vis fravalgte-afkrydsningsfelt, som fik Subscriptions-visningen til at fejle efter import.

---

## README_v1.9.8.txt

v1.9.8 – Tilbudsvaluta: DKK (standard), USD, NOK, SEK og EUR.
- Cisco-netto forbliver USD. Kundens salgspriser beregnes direkte fra USD og DG.
- DKK-kurs fastholdes separat til Navision, og kundens kurs registreres manuelt for NOK/SEK/EUR. Ingen automatiske eller opdigtede kurser.
- Valuta og kurs gemmes på hver tilbudsversion. Kunde-PDF, kunde-Excel, forhåndsvisning og servicelinjer viser den valgte valuta.
- Navision Journal beholder DKK-salgspriser; dette er fortsat en TEST-eksport.
- TEST: Prisberegninger og dokumenter er endnu ikke godkendt til kundeafsendelse.

---

## README_v1.9.9.txt

v1.9.9 – beregningskontrol (opgave 1.1)
- Rettet: genåbning af gemt tilbud nulstillede tidligere gemt tilbuds-ID og deaktiverede eksport.
- Rettet: skift mellem NOK/SEK/EUR kunne genbruge en forkert valutakurs fra tidligere valgt valuta.
- Rettet: tom valutakurs bliver nu afvist før gemning.
- Strammere kontrol af ugyldige/ikke-endelige værdier for kurser, DG, antal og kostpris.
- Cisco CCW-R Extended Net Price (kolonne Z) anvendes som samlet USD-kostpris pr. linje.
- TEST: Navision Journal er ikke produktionsvalideret.

---

## README_v1.9.txt

v1.9: Nyt professionelt PDF-design med Atea- og Cisco-logo, ensartet typografi, farver, tilbudsreference, serviceperioder, DKK-priser og total. TEST-stempel bevares indtil beregninger og vilkår er godkendt. Ingen kostpriser/DG i PDF.


## v1.9.35 – service og manuel ZIP-opdatering (TEST)
- CCW-R PSRT: eksplicit Basic/Premium-valg og visning på servicelinjer, tilbudsvisning, kunde-Excel og PDF.
- Navision Service Level Type: Basic `AS BASIC EU 8X5XNBD`, Premium `AS PREM DK 8X5XNBD` (varenummer bekræftet af bruger, Premium import skal testes).
- Andre Cisco-servicekoder vises uændret i tilbuddet. Journal eksport afviser ikke-validerede Cisco-servicekoder fremfor at gætte et Navision-varenummer.
- Indstillinger: manuel ZIP-opdatering via drag-and-drop, med versions- og checksumkontrol. Ingen automatisk søgning efter opdateringer.
- Samme ZIP kan udpakkes og startes med START_WINDOWS.bat som en ny tom installation. `renewals.db` medsendes ikke.
- Sikkerhed: kun localhost, 25 MB uploadgrænse, versionsmanifest, backup og genstart. Test opdatering på kopi af database før produktion.


## v1.9.37 – Adskilte tilbud og servicelinjer
- Klik på Opret tilbud i sidemenuen for at starte en tom kladde (bekræft ved ikke-gemte ændringer).
- Ny kladde rydder tidligere kundedata, servicelinjer, servicevalg, søgning og filimport; gemte tilbud berøres ikke.
- Åbn tidligere versioner under Gemte tilbud; hele tilbuddet inkl. servicelinjer indlæses samlet.
- Gem tilbud / Opdater opretter en ny version med ændringerne.
- Eksporter er deaktiveret indtil ændringerne er gemt, så eksport ikke bruger forrige version.
- Test med en kopi af renewals.db før produktionsbrug.


## v1.9.37 – Opdater eksisterende tilbud
Under Servicelinjer opdaterer **Opdater tilbud** den åbne gemte version uden at oprette flere rækker i Gemte tilbud. **Gem som ny version** opretter eksplicit en ekstra version. For et nyt tilbud opretter Opdater tilbud version 1. Eksisterende database bevares.


## v1.9.38 – Knapper til tilbud
Ved nyt tilbud vises kun grøn **Gem tilbud**. Efter første gem vises grøn **Opdater tilbud** og sekundær **Gem som ny version**. En kopi oprettes kun ved bevidst valg.


## v1.9.39
Service level-beskrivelser vises for Cisco Smartnet, licenser, CX og Meraki i servicelinjer og kundeeksporter. Cisco-kode bevares. Navision Service Level Type vælges fra mappingen. Ukendte koder stopper Navision-eksport.


## v1.9.40 – LDOS og CX-service
- Last Date of Support fra CCW-R Excel-serienumre konverteres til dd-mm-åååå ved import. Eksisterende gemte numeriske datoer vises også som datoer i servicelinjerne og ved kunde-Excel-eksport.
- Cisco L1SW er mappet til Navision CX STD SW og beskrivelsen Cisco Smartnet Standard Software Licens.
- Eksporter er fortsat testfunktioner og skal valideres før anvendelse.


## v1.9.41 – 360° kundeoverblik, fase 1
Under Kundekartotek vises nu PMC og Subscriptions som to separate skrivebeskyttede faner, med markering af gemte tilbud, filtrering på Ikke tilbudt, kopiering af serienumre/instansnumre og Excel-eksport. Tilbudskoblinger kræver både kundematch og instans-/serienummer (PMC) eller eksplicit Subscription ID (Subscriptions). Manglende match er ikke bevis for manglende tilbud. Tilbud kan åbnes via deres links.


## v1.9.42 – Tilbud PDF Design B (test)
Moderniseret PDF med mørk Atea-inspireret header, servicekort, prisoversigt, grøn total, næste skridt og kort serviceinformation ved relevante koder. Layouttest, ingen ændring af database.

## v1.9.47
Kunde-PDF og Excel uden TEST-tekst, korrekt tilbudsnummer, 0-kr-regel med serie/instance, blå Cisco Preferred Partner tekst. Kunde-Excel genereres med medfølgende XlsxWriter. Navision Journal-format uændret.

## v1.9.52
Rettet: Prisførende Minor-linjer medtages nu i kundetilbud (visning, PDF og Excel). Nulprisl injer vises kun ved serie- eller instansnummer. Kontrollér altid faktiske beløb inden kundesendelse.


v1.9.53: Atea corporate identity update. Primary colours #008A00, #4D575D, #EDEEEE; customer Excel now uses original grey Atea logo image and Arial; PDF uses Inter when available locally, otherwise Helvetica. No font files distributed. No changes to quote calculations or database.


v1.9.54: Customer Excel translations follow quote language (DA/EN); customer Excel shows currency in unit/line headers and total, plus a currency label; PDF logo slogan is centered and closer to logo; customer name larger.


v1.9.55: ECB reference exchange rate fetched for new quotes (online required); existing quotes retain their rates; explicit refresh on service lines requires saving as new version; Danish/English slogan in PDF and Excel; collection menu hidden by default (existing browser preference preserved); employee name spelling corrected; collapsible employee settings; downloadable technical diagnostics. ECB reference rates are indicative and may differ from Navision rates.
\n\nv1.9.56: CCW-R drag-and-drop is now the first step of Opret tilbud. Removed old sample exchange-rate/date defaults, added retry button and clear error messaging. ECB fetch parses daily XML robustly and falls back to official 90-day XML; no invented fallback rate. Existing saved quote exchange rates remain unchanged.\n

v1.9.57: New quotes default to 20% DG, while existing quotes retain saved DG. Multi-end-customer selection appears directly beneath CCW-R drag-and-drop, with prominent mandatory warning and a selection gate before quote creation.\n

v1.9.58: FX connection diagnostic detail (URLError reason, proxy presence, no credentials). Fix broken JavaScript newline in v1.9.57. On ECB outage, manual verified USD/DKK reference rate and date can be entered; no stale default is ever used. New offers require both values and manual confirmation. Existing saved offers remain unchanged.


v1.9.59: Exchange rate fetch tries ECB daily, ECB 90-day, then Frankfurter ECB-derived rates; each attempts native Windows PowerShell networking after Python HTTPS failure. Rates are date-checked and never fabricated. UI shows actual source.

v1.10.0: CCW-R import (Service, Licenser, Subscriptions) med forhåndsvisning, nye visninger Licenser og Service, PMC-match, datakilder sidst opdateret. Rettet: internt Subscriptions-ark status/noter efter Workbench, browser-history-navigation. Se toppen af filen.

v1.10.1: Venstremenuen kan scrolles; mere kompakte menupunkter.
v1.10.2: Fjernet synligt "\n" på Opret tilbud og rettet styling af Trin 1-boksen.

v1.10.3: Valg af CCW-R Line Category ved import samt diagnosetabel.

v1.10.4: Kategori del af linjenøgle; softwaresupport med parent genkendes som Service.

v1.10.5: Subscriptions bygger på CCW-R; internt ark tilføjer agent/status/noter; Software-regel rettet.

v1.11.0: EA Opportunity Finder v2 på koncernniveau med Networking/Security/Collaboration/Services EA, forklaringer og Excel-eksport.

v1.11.1: Klikbare hurtigfiltre i EA Finder.

v1.11.2: Hjælpeguide i EA Finder.

v1.11.3: Fuld skærmbredde med mulighed for klassisk visning.
v1.11.4: Excel-lignende kolonnefiltre i Fornyelsesoverblik.
v1.11.5: Kolonnefiltre i Subscriptions, Licenser og Service.
