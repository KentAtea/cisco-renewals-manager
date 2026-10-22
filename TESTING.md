# Testkørsel – lokalt og i GitHub (#70)

Én kommando kører testene på samme måde på din egen maskine og i GitHub:

```
python tools/run_tests.py
```

Den kører suiten **ci** – den samme, som GitHub kører automatisk på hvert pull request.

## Før første kørsel (kun udviklere)

Programmet selv kræver ingen ekstra pakker. Testene kræver to (faste versioner med kontrolsummer i `requirements-dev.txt`):

```
python -m pip install --require-hashes -r requirements-dev.txt
python -m playwright install chromium          (Linux/CI: python -m playwright install --with-deps chromium)
```

Testkørslen skal ske fra en git-checkout af repoet (runneren bruger `git ls-files` til at vælge sikre filer).

## Hvad runneren gør – og ikke gør

- **Egen, midlertidig testmappe.** Kun filer, git kender og ikke ignorerer, kopieres. Databaser (`renewals.db`), backups,
  logs, eksporter og hemmeligheder kopieres aldrig – de er ignoreret i `.gitignore`, og runneren kontrollerer kopien en
  ekstra gang. Kun de opdigtede testfiler i `testdata/` kommer med. Mappen slettes til sidst (behold den med `--keep`).
- **Eget program.** Runneren starter programmet i testmappen og stopper **kun** den proces, den selv har startet – også ved
  fejl, timeout og afbrydelse. `tests/stop_server.py` bruges ikke, fordi den stopper alle `app.py`-processer på maskinen.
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

## Suiter

| Suite | Indhold | Tid (Linux, ca.) | Hvor |
|---|---|---|---|
| `core` | 24 hurtige tests uden server | 45 sek. | lokalt |
| `ci` (standard) | `core` + 13 udvalgte server-/browsertests | 3 min. lokalt; ca. 2,5 min. i GitHub inkl. installation | **GitHub på hver PR** og lokalt |
| `full` | `ci` + resten af server-/browsertestene | 10–12 min. | lokalt/manuelt |
| `slow` | `speed_test` (60.000 linjer) og `large_import_test` (120.003 linjer) | 5–6 min. | lokalt/manuelt |
| `all` | `full` + `slow` | 16–18 min. | lokalt/manuelt |

Se den præcise rækkefølge med `python tools/run_tests.py --suite <navn> --list`.

**Udvalget i `ci`** (server, i denne rækkefølge – *frisk* = tom database først):
`http_test` (frisk) → `renewal_v127_ui_test` (kræver data fra `http_test`) · `ea_test` (frisk) · `v1105_test fresh` (frisk) ·
`access_test` (frisk) · `quote_booking_ui_test` (frisk) · `basket_close_ui_test` (frisk) · gruppen `fx_test` (frisk) →
`export_test` → `period_ui_test` → `status_category_ui_test` → `journal_error_ui_test` → `update_ui_test`.
Det dækker import (CCW-R, PMC, subscriptions), tilbud og booking, rettigheder, fornyelseskurve, valutakurs, periodeskift,
statuskategorier, Navision-udtræk, eksport og opdatering.

**Afhængigheder, der ikke stod i AGENTS.md** (fundet ved kortlægningen, håndteret i runneren):
- `kam_ui_test` kræver data fra `ea_test` (fejler med timeout på tom database).
- `recon_ui` og `renewal_ui` kræver data fra `http_test`.
- `fx_test`, `export_test` og browsertestene i samme gruppe fejler med 403, hvis de kører efter tests, der ændrer
  rettigheder (fx `access_test`) – derfor starter gruppen med tom database.

## Ikke dækket – med vilje

| Test/område | Hvorfor | Hvordan det køres |
|---|---|---|
| `activity_ui_test` | **Ustabil:** fejler ca. 1 af 3 gange (historikvinduet når ikke at åbne inden for testens faste ventetid). Se fund nedenfor. | I `full` |
| Øvrige servertests (`teams_ui_test`, `home_access_test`, `ea_accounts_ui_test`, `ea_fy27_ui_test`, `basket_ui_test`, `postman_ui_test`, `speed_ui_test`, `wait_ui_test`, `kam_ui_test`, `renewal_ui`, `recon_ui`, `ui_test`, `sidebar_test`, `cf_ui_test2`) | Holder GitHub-tiden nede (ca. 7 min. ekstra pr. kørsel). | I `full` |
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
- **Hvornår:** pull requests mod `main` og push til `main` (ikke når kun `.md`-filer eller `docs/` ændres), og manuelt.
- **Sikkerhed:** kun læseadgang (`contents: read`), ingen hemmeligheder, ingen `pull_request_target`, handlinger låst til
  faste versioner (commit-SHA), adgangsnøglen gemmes ikke i checkout. Ingen merge, udgivelse eller AI-kørsel.
- **Forbrug:** én job på Linux, maks. 20 minutter, målt ca. 2,5–3 minutter inkl. installation (Chromiums mindre
  "headless shell"; med fuld Chromium tog installationen alene over 5 minutter). Ca. 3 minutter pr. push til en PR svarer
  til omkring 600 kørsler inden for de 2.000 minutter. En ny kørsel på samme PR
  annullerer den gamle. Logs fra fejlede tests gemmes 7 dage (kun syntetiske testdata). Repoet er privat på en personlig
  GitHub Free-konto: 2.000 minutter/md. er inkluderet, og ifølge GitHubs dokumentation blokeres kørsler, når kvoten er brugt,
  medmindre der er en betalingsmetode og et budget, der tillader mere. Det aktuelle forbrug og budget kan kun ses af ejeren
  under GitHub → Settings → Billing.
- **Resultat:** checken "Tests / Testsuite ci" vises på PR'ens aktuelle commit; rapporten står i kørslens oversigt.
