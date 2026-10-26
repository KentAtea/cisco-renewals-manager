---
name: versionsnote
description: Versionsnote i README.md og opdatering af TODO.md og ROADMAP.md i Cisco Renewals Manager. Brug den, når en godkendt version bygges, eller når en beslutning skal skrives ned.
---

# Versionsnote

## Formål

Ejeren og teamet kan se, hvad hver version indeholder, og beslutningerne står ét sted.
Kilde: `AGENTS.md` ("Projektet kort", "Udviklingspipeline", "Gang i en opgave") og de eksisterende noter i `README.md`.

## Hvornår

Når en opgave bygges til en version, som ejeren har godkendt (`version: godkendt` eller ejerens udtrykkelige besked),
og når en beslutning skal skrives i `TODO.md`.

## Trin

1. **Version:** `VERSION='x.y.z'` i `app.py` ændres kun, når versionsplaceringen er godkendt af ejeren.
2. **README.md:** skriv en note **øverst** i versionshistorikken. Overskriften følger de eksisterende noter:
   `# v<x.y.z> – <kort titel> (#<issue>, <dd-mm-åååå>)`. Derefter punkter på enkelt dansk: hvad er ændret for brugeren,
   hvad er uændret, og hvilke tests der hører til.
3. **ROADMAP.md:** opdatér rækken for versionen. Claude foreslår, ejeren godkender. Skriv ikke "lagt sammen" eller
   "udgivet", før det er sket.
4. **TODO.md:** skriv beslutninger i beslutningsloggen med dato.
5. **AGENTS.md:** nye tests i testtabellen; nye faste regler i "Kodekonventioner".
6. **Pakke:** brugerne opdaterer via ZIP bygget med `python tools/package.py . <version>`. `renewals.db` må aldrig
   overskrives. Pakke og udlevering kræver ejerens udtrykkelige godkendelse.

## Tjekliste

- [ ] Versionsplaceringen er godkendt af ejeren, før `VERSION` ændres.
- [ ] Noten står øverst i `README.md` med version, titel, issue og dato.
- [ ] Enkelt dansk, ingen kundedata, ingen kollegers navne.
- [ ] `ROADMAP.md` og `TODO.md` er opdateret uden at foregribe merge eller udgivelse.
- [ ] Nye tests står i testtabellen i `AGENTS.md`.

## Eksempel

```
# v1.40.0 – Antal linjer under tabellen (#200, 27-10-2026)
- Fornyelsesoverblikket viser nederst, hvor mange linjer filteret viser, fx "Viser 25 af 340 linjer".
- Data, import og eksport er uændrede.

Tests: `tests/eksempel_ui_test.py` (ny).
```
(Eksemplet er opdigtet – versionsnummer og issue findes ikke.)
