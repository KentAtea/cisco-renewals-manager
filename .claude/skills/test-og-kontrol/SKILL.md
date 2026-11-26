---
name: test-og-kontrol
description: Hvilke tests der altid køres i Cisco Renewals Manager, hvor testtabellen står, og kontrollen før en PR (grønne tests, ingen kundedata eller hemmeligheder). Brug den før hver commit og PR.
---

# Test og kontrol

## Formål

Sikre, at hver PR er testet på samme måde lokalt og i GitHub, og at der ikke kommer kundedata eller hemmeligheder med.
Kilde: `AGENTS.md` ("Tests", "Kundedata og hemmeligheder", "Arbejdsgang" punkt 4) og `TESTING.md`.
Grundlagsdokumentet afsnit 5.2: PR kræver grønne tests.

## Hvornår

Før hver commit, før en PR oprettes, og efter hver rettelse fra review.

## Trin

1. **Under udvikling og efter rettelser fra review (#314):** kør issuets testplan med målrettede tests og de hurtige tests:
   `python tools/run_tests.py --only a,b` (afhængigheder tages med) og `python tools/run_tests.py --suite core`.
   Testene for området står i testplanen og i testtabellen i `AGENTS.md` ("Tests").
   Servertests kører mod en mappe uden rigtig `renewals.db`.
2. **Én gang før hver PR oprettes:** kør hele suiten fra repo-roden: `python tools/run_tests.py` (suiten `ci` – den samme,
   som GitHub Actions kører på en PR før merge, når mærket `klar-til-merge` sættes – #266). Kør den også igen efter en
   rettelse, der rører fælles moduler (fx `app.py`, `renewal.py`, `statuses.py`, `users.py` eller de fælles scripts i
   `index.html`). **Undtagelse – ren opdatering med `main`** (AGENTS.md "Tests", ejerens beslutning 26-11-2026):
   - Går opdateringen konfliktfrit, og ændres ingen kode i samme runde (højst en versionsnote i `README.md`), køres hele
     suiten ikke igen. De målrettede tests skal dække både PR'ens egne ændringer og de ændringer fra `main`, der rører
     samme område som PR'en. GitHub-kørslen ved `klar-til-merge` er så den samlede kontrol.
   - Løses en konflikt under opdateringen, gælder de almindelige testkrav – også når konflikten løses ved at vælge filen
     fra `main`. Det samme gælder, hvis der ændres kode i samme runde.

   Første gang: `python -m pip install --require-hashes -r requirements-dev.txt` og
   `python -m playwright install chromium` (se `TESTING.md`).
3. Er der skrevet nye tests: tilføj dem i `tools/run_tests.py` og i testtabellen i `AGENTS.md`.
4. Ændres en fil, der indgår i opdaterings-ZIP'en: byg pakken med `python tools/package.py . <version>`, og kontrollér,
   at `assets/` er med.
5. Kontrollér `git status` og `git diff --cached` før commit: ingen databaser, backups, logs, rigtige eksporter,
   `.env`, tokens, nøgler eller certifikater.
6. Skriv i PR'en: hvilke tests der er kørt, det faktiske resultat, og hvad der ikke kunne testes.

## Kendte begrænsninger (fra AGENTS.md og TESTING.md)

- Uden internet fejler hentning af ECB-valutakurs (HTTP 503 i `ui_test`) – det er forventet.
- Port 8765 optaget (fx kører det rigtige program): runneren stopper med exitkode 2. Hurtige tests uden server:
  `python tools/run_tests.py --suite core`.
- Brug ikke `tests/stop_server.py`, mens andre programmer kører – den stopper alle `app.py`-processer.
- Exitkoder: 0 = alt bestået · 1 = mindst én fejlet eller ikke kørt · 2 = kunne ikke starte.

## Tjekliste

- [ ] Før PR'en: `python tools/run_tests.py` er kørt, og resultatet er grønt (exitkode 0).
- [ ] Efter reviewrettelser: testplanens `--only`-tests og `--suite core` er grønne (hele suiten, hvis fælles moduler er rørt).
- [ ] Tests for det ændrede område (testplanen og testtabellen i `AGENTS.md`) er kørt.
- [ ] Nye tests står i `tools/run_tests.py` og i testtabellen.
- [ ] Kun opdigtede testdata.
- [ ] `git status` og `git diff --cached` er kontrolleret.
- [ ] PR'en nævner kørte tests, resultat og det, der ikke er testet.

## Eksempel

En ændring i booking af tilbud: kør `python tools/run_tests.py`, og derefter fra testtabellen
`python tests/quote_booking_test.py` og med server (tom database) `python tests/quote_booking_ui_test.py`.
I PR'en: "`python tools/run_tests.py` – alle bestået. `quote_booking_test.py` og `quote_booking_ui_test.py` – bestået.
Ikke testet: Windows og rigtige data."
