# ROADMAP – Cisco Renewals Manager

Versionsplanen. Claude foreslår, og ejeren godkender. Opgaverne står i GitHub Issues, og beslutningerne står i `TODO.md`.

**Krav** = om kravene er besluttet.
**Version** = om placeringen i versionsplanen er godkendt.

Begge skal være på plads, før der bygges.

Status: 21-10-2026 (opdateret efter v1.24.1).

## Næste versioner

| Version | Indhold | Issue/PR | Krav | Version |
|---|---|---|---|---|
| v1.23.1 | PMC: status og kommentar hver for sig + "Følg PMC-arket igen" med arkets periode | PR #17 | Besluttet | Leveret |
| v1.24.0 | Fire statuskategorier (Ikke behandlet / I gang / Booket / Fravalgt), samlet ét sted | #18 | Besluttet 21-10-2026 | Leveret |
| v1.24.1 | Fravalgte tilbudslinjer med i Navision-udtrækket ("Fravalgt" i kolonne Q) | #20 | Besluttet | Leveret |
| v1.24.2 | Tydelig besked, når Navision-udtrækket stoppes ved ukendt servicekode | PR #23 | Besluttet | Under gennemgang |
| v1.25.0 | Teamvisninger for Renewal og EA, testprofil (TESTSIMULERING), flueben pr. funktion (se/rette), Indstillinger i undersider, rettigheder i de vigtigste handlinger, EA Min side (første version) | #6 | Besluttet 20.–21-10-2026 | Under gennemgang. Mål: præsentation i uge 44. |
| v1.25.x | Venteindikator ved længere handlinger | #7 | Besluttet | Foreslået. Kun hvis der er tid før uge 44, ellers efter. |

## Senere
- EA's Min side: flere punkter og EA-dashboard med intern konkurrence på EA-teamets egne data (ejerens ønske 21-10-2026 – særskilt opgave).

## Før fælles pilot (stabilisering, foreslået rækkefølge)
- **Rettigheder ved al relevant visning, søgning og eksport** (v1.25.0 dækker kun handlinger, der ændrer data).
- **Aktivitetslog** med bruger (serveren sætter brugeren; testprofiler mærkes).
- **Beskyttelse mod samtidige rettelser** ("ændret af en anden – genindlæs"), massestatus alt-eller-intet og **importlås**. Testes lokalt med samtidige rettelser og importer.
- **Overdragelse ved deaktivering af brugere:** en bruger med åbne opgaver kan ikke deaktiveres, før opgaverne er overdraget (se brugeradministrationsplanen).
- **Rigtigt login og sikker identitet** før fælles drift.

## Server-trin (særskilt, med IT)
- intern server
- HTTPS
- Entra ID
- sessioner
- backup og afprøvet gendannelse
- opdatering
- godkendelse af data
- **belastningstest med 10–30 brugere** på serveren, før fælles pilot – ikke lokalt (ejerens beslutning 21-10-2026)

## Parallelt
- #15: undersøgelse af GitHub ↔ Copilot/Teams-godkendelser. Ingen kode.

## Bemærkninger
- Ifølge #6 skal programmet bagefter prioritere fejlrettelser og færdiggørelse frem for nye funktioner.
- Ufærdige funktioner presses ikke med til uge 44. Kræver omfanget det, melder Claude tidligt tilbage med et forslag til prioritering.
