# ROADMAP – Cisco Renewals Manager

Versionsplanen. Claude foreslår, og ejeren godkender. Opgaverne står i GitHub Issues; denne fil viser rækkefølgen.
**Status 21-10-2026: forslag – ikke godkendt.**

## Næste versioner (forslag)

| Version | Indhold | Issue/PR | Status |
|---|---|---|---|
| v1.23.1 | PMC: status og kommentar vurderes hver for sig | PR #17 | Under gennemgang |
| v1.24.0 | Fire overordnede statuskategorier (Ikke behandlet / I gang / Booket / Fravalgt), samlet ét sted | #18 | Godkendt opgave. Tre afklaringer mangler (se issuet). |
| v1.25.0 | Teamvisninger for Renewal og EA, testprofiler via den eksisterende brugerskifter, Indstillinger delt i undersider, adgangskontrol i handlinger | #6 | Godkendt opgave. Mål: præsentation for ledelsen i uge 44. Se bemærkning nedenfor. |
| v1.25.x | Venteindikator ved længere handlinger | #7 | Kan følge med v1.25.0 eller komme lige efter |
| Derefter | Stabilisering: aktivitetslog med bruger, beskyttelse mod samtidige rettelser, importlås, belastningstest | Brugeradministrationsplan v3 | Skal være klar før en fælles pilot |
| Særskilt trin | Server med IT: HTTPS, Entra ID, backup, test | TODO 10 | Afventer IT |
| Parallelt | Undersøgelse: GitHub ↔ Copilot/Teams-godkendelser (ingen kode) | #15 | Undersøgelse |

## Bemærkninger
- Ifølge #6 skal programmet bagefter prioritere fejlrettelser og færdiggørelse frem for nye funktioner.
- Det er realistisk at nå #18 og #6 til uge 44, hvis afklaringerne kommer hurtigt. #6 er den største opgave.
