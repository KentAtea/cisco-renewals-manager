# ROADMAP – Cisco Renewals Manager

Versionsplanen. Claude foreslår, og ejeren godkender. Opgaverne står i GitHub Issues, og beslutningerne står i `TODO.md`.

**Krav** = om kravene er besluttet.
**Version** = om placeringen i versionsplanen er godkendt.

Begge skal være på plads, før der bygges.

Status: 22-10-2026. v1.28.0 (PR #56) er lagt sammen i `main` og pakket. Næste: v1.29.0 (Mac, PR #53) er opdateret med v1.28.0 og afventer gennemgang, derefter v1.30.0 (aktivitetslog, PR #57).

## Næste versioner

| Version | Indhold | Issue/PR | Krav | Version |
|---|---|---|---|---|
| v1.23.1 | PMC: status og kommentar hver for sig + "Følg PMC-arket igen" med arkets periode | PR #17 | Besluttet | Leveret |
| v1.24.0 | Fire statuskategorier (Ikke behandlet / I gang / Booket / Fravalgt), samlet ét sted | #18 | Besluttet 21-10-2026 | Leveret |
| v1.24.1 | Fravalgte tilbudslinjer med i Navision-udtrækket ("Fravalgt" i kolonne Q) | #20 | Besluttet | Leveret |
| v1.24.2 | Tydelig besked, når Navision-udtrækket stoppes ved ukendt servicekode | PR #23 | Besluttet | Leveret |
| v1.25.0 | Teamvisninger for Renewal og EA, testprofil (TESTSIMULERING), flueben pr. funktion (se/rette), Indstillinger i undersider, rettigheder i de vigtigste handlinger, EA Min side (første version) | #6 | Besluttet 20.–21-10-2026 | Leveret (afprøves lokalt før uge 44) |
| v1.25.1 | Venteindikator ved længere handlinger | #7 / PR #37 | Besluttet | Godkendt af ejeren 21-10-2026. Leveret. |
| v1.25.1 | Usynlig tekst på ikke-valgte faner under Indstillinger (fejl fra v1.25.0) | #36 / PR #37 | Besluttet | Godkendt af ejeren 21-10-2026. Leveret. |
| v1.25.1 | Dagens joke: lokal samling af originale danske jokes (ingen ekstern kilde) | #24 / PR #37 | Besluttet 21-10-2026 | Godkendt af ejeren 21-10-2026 (samlet i v1.25.1). Leveret. |
| v1.25.1 | Ugens postmand på Min side – personer, rækkefølge og billeder sættes lokalt af administratoren | #26 / PR #37 | Besluttet 21-10-2026 | Godkendt af ejeren 21-10-2026 (samlet i v1.25.1). Leveret. |
| v1.25.1 | "Kun visning"-banneret vises ikke på Min side (fejl fra v1.25.0) | #38 / PR #37 | Besluttet | Godkendt af ejeren 21-10-2026. Leveret. |
| v1.26.0 | EA-test v1: kundeoverblik, muligheder, opfølgning, opret kunde og EA-Excel-import (træk-og-slip) | #32 / PR #43 | Besluttet 21-10-2026 (afgrænset test) | Leveret 22-10-2026 (godkendt af ejeren). Udskudte punkter: #45, #46, #47. |
| v1.26.2 | Sikrere ZIP-opdatering ("Adgang nægtet"/OneDrive, ingen sletning af mapper, sikker gendannelse, tydelig besked) + profilskifteren kan altid nås og Ugens postmand kun på Renewal's Min side | #48, #39, #26 / PR #49 (#40 samlet heri) | Besluttet 21.–22-10-2026 | Samlet som v1.26.2 efter ejerens beslutning 22-10-2026. Første installation manuel. Leveret 22-10-2026 (PR #49). |
| v1.26.3 | EA-import af den rigtige Account Mapping FY27-fil: overskrifterne genkendes, ufarlige bemærkninger skilles fra reelle problemer, flere aftaler (udløbsdatoer) pr. kunde bevares, forståelige dubletvalg | Ejerens bestilling 22-10-2026 / PR (ny) | Besluttet (ejerens bestilling 22-10-2026) | Versionsrækkefølgen v1.26.3 før v1.27.0 er godkendt af ejeren 22-10-2026. Leveret 22-10-2026 (PR #51). |
| v1.27.0 | Fornyelsesoverblik: PMC-funktioner (dashboard, filtre, markering/kopiering, filtreret eksport), faste kolonneoverskrifter, Tilbudsnr. og Servicetilstand (E), ens kategorisering overalt | #42 / PR #44 | Besluttet (ejerens bestilling 22-10-2026) | Versionsnummer godkendt af ejeren 22-10-2026. Egen opdatering. Lagt sammen i `main` 22-10-2026 (PR #44). |
| v1.28.0 | Renewal-tilbud → Fornyelsesoverblik: I gang ved gem, Fravalgt, ansvarlig fra tilbud (kun som sidste udvej), Booket (to knapper, samme handling), grøn visning, ⚠ ved flere tilbud, Genåbn | #50 / PR #56 | Besluttet (ejerens beslutninger i #50 og 22-10-2026) | Versionsplan godkendt af ejeren 22-10-2026. Leveret 22-10-2026 (PR #56, merge-commit 9955b49). |
| v1.29.0 | Mac-version: samme program og ZIP på Windows og Mac, `START_MAC.command`, PDF via `INSTALL_PDF_MAC.command`, sikker opdatering på Mac, testvejledning | #52 / PR #53 | Besluttet (ejerens bestilling 22-10-2026) | Versionsplan godkendt af ejeren 22-10-2026. Under gennemgang. Startet og brugt på fysisk Mac (testpakke, 22-10-2026); opdatering, PDF, Safari og Intel ikke bekræftet. De udleverede "v1.28.0"/"v1.28.1" var testpakker. Koordineret med #41 (ingen overlap: kun Mac-start, rettigheder og genstart). |
| v1.30.0 | Fælles aktivitetslog (#28) | PR #57 | Besluttet | Versionsplan godkendt af ejeren 22-10-2026. Opdateres med `main` efter v1.28.0 og logger via de fælles skrivefunktioner. |

**Leveringsrækkefølge (ejerens beslutning 22-10-2026):** separate opdateringer, som gennemgås og godkendes hver for sig:
v1.26.0 (EA-test, PR #43 – leveret) → v1.26.2 (opdateringsrettelse + profilskifter, PR #49 – første installation manuel) → v1.27.0 (Fornyelsesoverblik, PR #44 – lagt sammen)
→ v1.28.0 (Renewal-tilbud → Fornyelsesoverblik, PR #56 – lagt sammen) → v1.29.0 (Mac, PR #53) → v1.30.0 (aktivitetslog, PR #57) – rækkefølgen 1.28.0 → 1.29.0 → 1.30.0
er godkendt af ejeren 22-10-2026. Mac-testpakkerne "v1.28.0"/"v1.28.1" var kun testpakker. Hver ZIP bygges fra
`main`, når den pågældende PR er lagt sammen. Godkendelse af rækkefølgen er ikke godkendelse af sammenlægning.

## Senere (EA) – kun afklaring, ingen udvikling før ejerens beslutning
- #45 EA-beregningsregler og økonomifelter · #46 intern konkurrence og EA-dashboard · #47 EA-importens testantagelser
  (bl.a. præcis samme kundenavn på flere faner = samme kunde – testantagelse uden faglig bekræftelse).

## Ikke placeret endnu (afventer ejerens prioritering)

Fotogrenen `assets/ugens-postmand` (kollegers billeder) slettes først efter ejerens besked – se oprydningsplanen i #26.

| Issue | Indhold | Krav |
|---|---|---|
| #34 | Fejl: adressen #homePanel åbner ikke Min side ved genindlæsning | Skal bekræftes |
| #33 | Navision: accepterer Navision tom servicetype på fravalgte linjer? | Afklaring |

## Før fælles pilot (stabilisering, foreslået rækkefølge)
- **Rettigheder ved al relevant visning, søgning og eksport** (#27). v1.25.0 dækker handlinger, der ændrer data, og Min side.
- **Aktivitetslog** (#28) med bruger (serveren sætter brugeren; testprofiler mærkes).
- **Beskyttelse mod samtidige rettelser** ("ændret af en anden – genindlæs"), massestatus alt-eller-intet og **importlås** (#29). Testes lokalt med samtidige rettelser og importer.
- **Overdragelse ved deaktivering af brugere og stedfortræder for administrator (#30):** en bruger med åbne opgaver kan ikke deaktiveres, før opgaverne er overdraget (se brugeradministrationsplanen).
- **Rigtigt login og sikker identitet** før fælles drift (#31).

## Server-trin (særskilt, med IT – #31)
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
