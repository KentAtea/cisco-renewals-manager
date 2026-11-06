# Testkørsel – lokalt og i GitHub (#70)

Én kommando kører testene på samme måde på din egen maskine og i GitHub:

```
python tools/run_tests.py
```

Den kører suiten **ci** – den samme, som GitHub kører på en PR før merge (når mærket `klar-til-merge` sættes – se
"GitHub Actions" nederst). Kør den altid lokalt før en PR; GitHub-kørslen erstatter ikke den lokale.

## Før første kørsel (kun udviklere)

Programmet selv kræver ingen ekstra pakker. Testene kræver to (faste versioner med kontrolsummer i `requirements-dev.txt`):

```
python -m pip install --require-hashes -r requirements-dev.txt
python -m playwright install chromium          (Linux/CI: python -m playwright install --with-deps chromium)
```

Testkørslen skal ske fra en git-checkout af repoet (runneren bruger `git ls-files` til at vælge sikre filer).
En ny testfil kommer først med, når den er tilføjet med `git add` (lokale filer, git ikke kender, kopieres aldrig).

## Hvad runneren gør – og ikke gør

- **Egen, midlertidig testmappe.** Kun **versionsstyrede** filer kopieres. En lokal fil, git ikke kender (fx en eksport,
  et regneark eller en JSON-fil, der ligger i mappen), kommer aldrig med – heller ikke hvis den mangler i `.gitignore`.
  Links og stier uden for repoet afvises (også versionsstyrede links). Databaser (`renewals.db`), backups, logs, eksporter
  og hemmeligheder kopieres aldrig, og runneren kontrollerer kopien en ekstra gang. Kun de opdigtede testfiler i
  `testdata/` kommer med. Mappen slettes til sidst (behold den med `--keep`).
- **Eget program.** Runneren starter programmet og hver test i sin egen procesgruppe og stopper **kun** den gruppe – også
  ved fejl, timeout og afbrydelse, og også når testen selv er afsluttet, men har efterladt en underproces. En proces, der
  ignorerer et almindeligt stop, stoppes hårdt efter 5 sek. `tests/stop_server.py` bruges ikke, fordi den stopper alle
  `app.py`-processer på maskinen.
  **Windows:** her stoppes processen med alle sine underprocesser (`taskkill /T`), så længe den selv kører. Er den allerede
  afsluttet, kan Windows ikke finde dens efterladte underprocesser, og runneren leder ikke efter dem blandt andre
  programmer. Port 8765 kontrolleres efter kørslen og meldes, hvis den stadig er optaget. Oprydningen er afprøvet på
  Linux (`tests/run_tests_tool_test.py`), ikke på Windows.
- **Port 8765 optaget?** (fx kører det rigtige program) → runneren stopper straks med exitkode 2 og rører ingenting.
  Hurtige tests uden server kan stadig køres: `python tools/run_tests.py --suite core`.
- **Tom database, når en test kræver det.** Runneren stopper sit program, sletter testmappens database og starter igen.
- **Ingen stille udeladelser.** Mangler Playwright, markeres browsertests som *fejlet*. Afhænger en test af en anden, der
  ikke bestod, står den som *ikke kørt* – og det giver også en fejlet kørsel. Skriver en test `FEJL`, tæller den som fejlet,
  også hvis den afslutter med exitkode 0.
- **Timeout pr. test** (standard 300 sek., `--timeout`). En test, der hænger, stoppes og tæller som fejlet.
- **Exitkoder:** 0 = alt bestået · 1 = mindst én fejlet eller ikke kørt · 2 = kunne ikke starte.

Nyttige valg: `--list` (vis indhold og rækkefølge), `--only a,b` (udvalgte tests; afhængigheder tages med),
`--report fil.md` (kort rapport), `--logs mappe` (logs fra fejlede tests), `--keep`.
Bevis for at fejl opdages: `--inject-fail` (bevidst fejlende test) og `--inject-hang --timeout 10` (test der hænger).

## Login i testene (#183, v1.40.0)

Fra v1.40.0 kræver programmet login. Alle server- og browsertests logger ind via den fælles hjælpefunktion
`tests/crm_login.py` – gennem programmets rigtige ruter (førstegangsopsætning, startkode, egen adgangskode og login).
Der findes ingen genvej uden om login i programmet eller i pakken.
- Første kald på en tom database sætter programmet op med den opdigtede **Anna** som første administrator.
- En test vælger stadig testprofil som før (`X-CRM-Profile` i HTTP-kald, `crm_me` eller profilskifteren i browseren).
  Hjælpefunktionen oversætter det i testen til den profils egen login-cookie; serveren bruger kun cookien.
- Ingen profil = administratoren (svarer til den tidligere "alt er åbent uden administrator").
- Testadgangskoden er opdigtet og står i `tests/crm_login.py`.

## Faste datoer i testene (#203)

En test, der regner med "i dag", kan bestå den ene dag og fejle den næste (fx på et kvartalsskift).
- `tests/fixed_today.py` giver en test en fast dag: `T = fixed_today.install('2026-12-15')`. Derefter giver
  `datetime.date.today()` og `datetime.datetime.now()` den dag – i testen og i programmets moduler. Kun i testen;
  programmet ændres ikke.
- Miljøvariablen `CRM_TEST_TODAY=ÅÅÅÅ-MM-DD` vælger en anden dag (den samme variabel, som `deadlines.today()` allerede bruger).
- `tests/datoskift_203_test.py` (i `core`) kontrollerer kvartalsvalget direkte på kvartalsskift, månedsskift og i skudår
  og kører `subs_window_test` og `period_status_test` på de kritiske dage.
- `subs_window_test` og `period_status_test` bruger nu fast dato. `period_status_test` har faste eksempeldatoer fra
  november 2026 og køres derfor kun på dage omkring kvartalsskiftet 31-10/01-11-2026 og i FY27-Q2.

## Suiter

| Suite | Indhold | Tid (Linux, ca.) | Hvor |
|---|---|---|---|
| `core` | 38 hurtige tests uden server | ca. 1 min. | lokalt |
| `ci` (standard) | `core` + 30 udvalgte server-/browsertests | ca. 5 min. lokalt; ca. 35–41 min. i GitHub inkl. installation (november 2026) | **GitHub før merge** (#266) og lokalt |
| `full` | `ci` + resten af server-/browsertestene | 10–12 min. | lokalt/manuelt |
| `slow` | `speed_test` (60.000 linjer) og `large_import_test` (120.003 linjer) | 5–6 min. | lokalt/manuelt |
| `all` | `full` + `slow` | 16–18 min. | lokalt/manuelt |

Se den præcise rækkefølge med `python tools/run_tests.py --suite <navn> --list`.

**Udvalget i `ci`** (server, i denne rækkefølge – *frisk* = tom database først):
`auth_183_http_test` (frisk) · `auth_183_ui_test` (frisk) · `http_test` (frisk) → `renewal_v127_ui_test` (kræver data fra `http_test`) · `ea_test` (frisk) · `v1105_test fresh` (frisk) ·
`access_test` (frisk) · `quote_booking_ui_test` (frisk) · `basket_close_ui_test` (frisk) · `booking_lock_ui_test` (frisk) ·
`cancel_booking_ui_test` (frisk) · `link_report_ui_test` (frisk) · `qs_ui_test` (frisk) · `qs_214_ui_test` (frisk) · `deadline_move_ui_test` (frisk) ·
`subs_search_ui_test cisco` (frisk) · `gk_terms_ui_test` (frisk) · `access_model_http_test` (frisk) · `access_ui_test` (frisk) · gruppen `fx_test` (frisk) →
`export_test` → `period_ui_test` → `status_category_ui_test` → `journal_error_ui_test` → `update_ui_test`.
Det dækker import (CCW-R, PMC, subscriptions), tilbud og booking, rettigheder, fornyelseskurve, valutakurs, periodeskift,
statuskategorier, Navision-udtræk, eksport og opdatering – og fra v1.32.0–v1.35.3 bookinglås, annullér booking,
koblingsresultat, QS-import, fristoverførsel og søgning i Subscriptions – og fra v1.35.4/v1.36.0 gentegningskladde
(GK-numre) og den nye adgangsmodel (flytning, tilbagekaldelser, afstemning og tilbagerulning).

**Afhængigheder, der ikke stod i AGENTS.md** (fundet ved kortlægningen, håndteret i runneren):
- `kam_ui_test` kræver data fra `ea_test` (fejler med timeout på tom database).
- `recon_ui` og `renewal_ui` kræver data fra `http_test`.
- `fx_test`, `export_test` og browsertestene i samme gruppe fejler med 403, hvis de kører efter tests, der ændrer
  rettigheder (fx `access_test`) – derfor starter gruppen med tom database.

## Ikke dækket – med vilje

| Test/område | Hvorfor | Hvordan det køres |
|---|---|---|
| `activity_ui_test` | **Ustabil:** fejler ca. 1 af 3 gange (historikvinduet når ikke at åbne inden for testens faste ventetid). Påvirker ikke `ci`, fordi den ikke er med dér. | I `full` |
| `home_speed_ui_test` | **Ustabil:** fejler ind imellem ved "Profil og bruger kan ikke hentes ved opstart" (30 sek. ventetid) – også på main. | I `full` |
| `deadline_ui_test` | Genstarter selv programmet med simuleret dato og kalder `stop_server.py`, som stopper **alle** `app.py`-processer. | Kun manuelt, når intet andet program kører |
| `subs_search_ui_test ark` | Anden rækkefølge af samme test; `cisco` er i `ci`. | I `full` |
| Øvrige servertests (`teams_ui_test`, `home_access_test`, `ea_accounts_ui_test`, `ea_fy27_ui_test`, `basket_ui_test`, `speed_ui_test`, `wait_ui_test`, `kam_ui_test`, `renewal_ui`, `recon_ui`, `ui_test`, `sidebar_test`, `cf_ui_test2`) | Holder GitHub-tiden nede (ca. 7 min. ekstra pr. kørsel). | I `full` |
| `renewal_ui`, `recon_ui`, `ui_test`, `sidebar_test`, `cf_ui_test2`, `kam_ui_test` | Kontrollerer ikke selv resultater – kun programfejl/undtagelser opdages. Markeres "kun programfejl kontrolleres". | I `full` |
| `speed_test`, `large_import_test`, `speed_test.py 830000`, `http_test.py --big` | Store datamængder/lang tid. `--big` kræver en datafil, der ikke ligger i repoet. | `slow` / manuelt |
| `mac_compat_test` | Kan starte `START_MAC.command` og kalde `stop_server.py`, som stopper **alle** `app.py`-processer på maskinen, når `python3.10` findes på stien. Bruger selv port 8765. | Kun manuelt, når intet andet program kører |
| `sub_edit_test`, `sub_order_test` | Udskrifter til fejlsøgning uden kontroller; kræver en mappe som argument. | Manuelt |
| Live ECB-kurs | Afhænger af dagens svar og internet. Valutalogikken testes deterministisk i `fx_parse_test` (faste, opdigtede svar). | `fx_net`-forbindelsestest i Indstillinger |
| Windows og Mac | GitHub-kørslen er Linux. Windows-/Mac-adfærd er **ikke** verificeret af den. | Manuelt på maskinen |
| 830.000 linjer / 10–30 brugere | Belastning hører til server-trinnet (#31). | – |

Siderne kalder `/api/fx/latest` ved indlæsning. I GitHub har kørslen internet, så programmet kan nå ECB; uden internet
svarer programmet 503. Ingen tests afhænger af svaret.

## GitHub Actions

Workflow: `.github/workflows/tests.yml`.
- **Hvornår (#266, ejerens beslutning 06-11-2026 – én kørsel før merge):**
  - på en PR mod `main`, når mærket `klar-til-merge` sættes, og igen ved en ny commit, mens mærket står på,
  - manuelt med "Run workflow" (Actions → Tests → Run workflow, vælg grenen).
  - Ingen kørsel ved push eller merge til `main`, og ingen kørsel, når en PR kun ændrer `.md`-filer eller `docs/`
    (`paths-ignore: ['**/*.md', 'docs/**']`, vurderet på PR'ens samlede ændringer mod `main`). En sådan ren
    dokumentations-PR får ingen kørsel – heller ikke ved `klar-til-merge` – og går til merge med en dokumenteret fritagelse
    i PR'en i stedet for en grøn kørsel (`AGENTS.md`, "Tests" og "Efter review"). "Skipped", fordi mærket manglede, er
    ikke en fritagelse.
  - Et andet mærke, der sættes eller fjernes, starter ingen kørsel. Sættes et andet mærke, eller kommer der en ny commit
    uden `klar-til-merge`, viser GitHub det som en sprunget kørsel ("skipped") uden brugte minutter. Et andet mærke stopper
    aldrig en kørsel, der er i gang; en ny commit stopper altid en ældre kørsel, fordi den tester en gammel udgave. At
    fjerne et mærke giver slet ingen kørsel. GitHub viser både en grøn og en senere sprunget check på samme commit.
  - Kørslen tester PR'en lagt sammen med `main`, som den så ud ved start. Er `main` ændret efter kørslen, fjernes mærket og
    sættes igen før merge (`AGENTS.md`, "Efter review"). En manuel kørsel tester grenen, som den er – ikke lagt sammen med `main`.
- **Sikkerhed:** kun læseadgang (`contents: read`), ingen hemmeligheder, ingen `pull_request_target`, handlinger låst til
  faste versioner (commit-SHA), adgangsnøglen gemmes ikke i checkout. Ingen merge, udgivelse eller AI-kørsel.
- **Tidsgrænser (#269, ejerens beslutning 06-11-2026):** jobbet stoppes efter 60 minutter (før 45). Trinnet "Systempakker
  til browseren" varer højst 5 minutter pr. forsøg (stopsignal efter 4½ minut, hårdt stop senest efter 5) og prøves én
  gang til, fordi Ubuntus pakkespejl en dag kan være meget langsomt; fejler også andet forsøg, fejler trinnet med en
  besked i loggen. Grænsen bruges kun, når noget er langsomt –
  en almindelig kørsel bruger stadig ca. 40 minutter.
- **Forbrug:** én job på Linux, maks. 60 minutter. Målt ca. 4–5 minutter inkl. installation i oktober 2026 (56 tests;
  Chromiums mindre "headless shell" – med fuld Chromium tog installationen alene over 5 minutter); i november 2026 ca.
  35–41 minutter pr. hel kørsel. 1.–5. november gav en kørsel ved hver commit på en PR og ved hver merge 102 kørsler og ca.
  3.100 minutter – derfor kun én kørsel før merge (#266). En ny kørsel på samme PR annullerer den gamle. Logs fra
  fejlede tests gemmes 7 dage (kun syntetiske testdata). Repoet er privat på en personlig
  GitHub Free-konto: 2.000 minutter/md. er inkluderet, og ifølge GitHubs dokumentation blokeres kørsler, når kvoten er brugt,
  medmindre der er en betalingsmetode og et budget, der tillader mere. Det aktuelle forbrug og budget kan kun ses af ejeren
  under GitHub → Settings → Billing.
- **Resultat:** checken "Tests / Testsuite ci" vises på PR'ens aktuelle commit; rapporten står i kørslens oversigt.
  Alle kørsler, også de sprungne, står under Actions → Tests.
