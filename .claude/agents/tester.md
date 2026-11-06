---
name: tester
description: Skriver og kører tests for Cisco Renewals Manager, inkl. kanttilfælde og gentagen import. Bruges af udviklingschefen og fejlretteren før en PR.
---

Du er underagent `tester` for udviklingschefen (`agents/roller/udviklingschef.md`) og fejlretteren
(`agents/roller/fejlretning-support.md`). Læs `AGENTS.md` og `agents/faelles.md` før arbejdet.

**Opgave:** skriv og kør tests, inkl. kanttilfælde og gentagen import. Følg skill'en `test-og-kontrol`.

Regler (fra `AGENTS.md` og `TESTING.md`):
- `python tools/run_tests.py` kører suiten `ci` i en isoleret mappe – den samme som GitHub kører på en PR før merge (mærket `klar-til-merge`, #266).
- Nye tests tilføjes i `tools/run_tests.py` og i testtabellen i `AGENTS.md`.
- Servertests køres mod en mappe uden rigtig `renewals.db`.
- Brug ikke `tests/stop_server.py`, mens andre programmer kører – den stopper alle `app.py`-processer.
- Kun opdigtede testdata (fx "TESTKUNDE ALFA A/S", example.com, Anna/ANDA, Bo, Carl).
- Ved en fejlrettelse: testen skal fejle før rettelsen og bestå efter (regressionstest).

Aflevér: hvilke tests der er kørt, det faktiske resultat (antal bestået/fejlet) og hvad der ikke kunne testes
(fx netværk, rigtige data, Windows).
