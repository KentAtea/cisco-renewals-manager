# ROADMAP – Cisco Renewals Manager

Versionsplanen. Claude foreslår, og ejeren godkender. Opgaverne står i GitHub Issues, og beslutningerne står i `TODO.md`.

**Krav** = om kravene er besluttet.
**Version** = om placeringen i versionsplanen er godkendt.

Begge skal være på plads, før der bygges.

Status: 21-10-2026.

## Næste versioner

| Version | Indhold | Issue/PR | Krav | Version |
|---|---|---|---|---|
| v1.23.1 | PMC: status og kommentar hver for sig + "Følg PMC-arket igen" med arkets periode | PR #17 | Besluttet | Godkendt. Under gennemgang. |
| v1.24.0 | Fire statuskategorier (Ikke behandlet / I gang / Booket / Fravalgt), samlet ét sted | #18 | Besluttet 21-10-2026 | Godkendt som egen version efter v1.23.1 og før teamvisningerne |
| v1.25.0 | Teamvisninger for Renewal og EA med den eksisterende profilskifter (tydeligt mærket som testsimulering), Indstillinger delt i undersider, adgangskontrol i handlinger | #6 | Besluttet | Prioriteret. Mål: præsentation i uge 44. Omfang vurderes, når v1.24.0 er færdig. |
| v1.25.x | Venteindikator ved længere handlinger | #7 | Besluttet | Foreslået. Kun hvis der er tid før uge 44, ellers efter. |

## Før fælles pilot (stabilisering, foreslået rækkefølge)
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
