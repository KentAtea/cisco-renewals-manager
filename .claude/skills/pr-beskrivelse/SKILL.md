---
name: pr-beskrivelse
description: Fast skabelon på enkelt dansk til et pull request i Cisco Renewals Manager – hvad og hvorfor, filer, tests, begrænsninger og version. Brug den, når en PR oprettes eller beskrivelsen opdateres.
---

# PR-beskrivelse

## Formål

En PR-beskrivelse, som ejeren kan forstå uden at være udvikler, og som revieweren kan kontrollere.
Kilde: `AGENTS.md` ("Arbejdsgang" punkt 4–5, "Projektet kort", "Gang i en opgave" og "Når denne fil ændres").

## Hvornår

Når udviklingschefen eller fejlretteren opretter en PR mod `main`, og når beskrivelsen skal opdateres efter rettelser.

## Trin

1. Titel: kort, på dansk, med issuenummer.
2. Første linje: "Løser #<nr>" (eller "Del af #<nr>").
3. Udfyld skabelonen herunder på enkelt dansk uden fagudtryk.
4. Ændrer PR'en `AGENTS.md`: nævn, hvilke regler der er nye.
5. Ændrer PR'en en fil, der indgår i opdaterings-ZIP'en: skriv, om pakken er bygget med `tools/package.py`, og om
   `assets/` er med.

## Skabelon

```
Løser #<nr>

## Hvad og hvorfor
<kort forklaring på enkelt dansk>

## Filer
- <fil> – <hvad er ændret>

## Tests
- Testplan fra issuet: <link eller "ingen testplan på issuet">
- <kommando> – <faktisk resultat> (hele suiten før PR'en; efter reviewrettelser: `--only …` + `--suite core`)

## Ikke testet / begrænsninger
- <fx netværk, rigtige data, Windows>

## Version
<kræver ny version/ZIP: ja/nej – og om versionsplaceringen er godkendt af ejeren>

## Ejerens godkendelser
<hvad ejeren har godkendt, med dato – og hvad der ikke er godkendt (merge, release)>
```

## Tjekliste

- [ ] Enkelt dansk, ingen fagudtryk uden forklaring.
- [ ] Henvisning til issuet.
- [ ] Hver ændret fil er nævnt.
- [ ] Faktiske testresultater – ikke "bør virke" – og henvisning til issuets testplan.
- [ ] Det, der ikke er testet, er nævnt.
- [ ] Svar på, om ændringen kræver ny version/ZIP.
- [ ] Ingen kundedata og ingen kollegers navne.
- [ ] Står der intet om merge-tilladelse? (Kun ejeren beslutter merge.)

## Eksempel

```
Løser #200

## Hvad og hvorfor
Tabellen i Fornyelsesoverblikket viser nu nederst, hvor mange linjer filteret viser, fx "Viser 25 af 340 linjer".
Ejeren ønskede at kunne se det uden at tælle.

## Filer
- index.html – ny linje under tabellen
- tests/eksempel_ui_test.py – ny test med opdigtede data

## Tests
- python tools/run_tests.py – alle bestået

## Ikke testet / begrænsninger
- Ikke afprøvet på Windows eller med rigtige data.

## Version
Kræver ny version/ZIP: ja. Versionsplaceringen er endnu ikke godkendt af ejeren.

## Ejerens godkendelser
Krav og udviklingsstart godkendt 26-10-2026. Merge og release er ikke godkendt.
```
