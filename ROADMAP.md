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

## Fornyelseskurv før CCWR og tilbud (#59 – ejerens afklaring 22-10-2026)

**Kun krav og dokumentation.** Ingen implementering, ny datamodel eller versionsplacering er godkendt. Ændrer ikke v1.30.0.
Arbejdsgangen beskriver teamets måde at arbejde på. Den er ikke en beslutning om direkte integration eller automatisk
overførsel til CCWR.

**Navn (ejerens beslutning 22-10-2026):** mellemleddet mellem udvalgte linjer og det prissatte tilbud hedder
**fornyelseskurv**. Ordet "gentegningskladde" bruges fortsat kun om Navisions nummer på tilbuddet, og "Kladde" fortsat kun
om tilbudsstatussen. Navnet kan ændres senere. Fornyelseskurven er en **ny, selvstændig ting** – ikke det samme som et
Renewal-tilbud med status Kladde og ikke den udvælgelse, der findes i dag.

**Ejerens beslutninger:**
1. **Udvælgelse:** kunder findes via enheder, der udløber i en valgt periode (fx 1–3 måneder). På kunden kan perioden
   udvides (fx hele året), og flere enheder vælges. Man markerer linjerne i oversigten og trykker
   **"Flyt til fornyelseskurv"**.
2. **Fornyelseskurven:** knappen opretter en kurv med programmets eget nummer i formatet **`FK-` + fem cifre**, fx
   `FK-12345` (ejerens beslutning 22-10-2026). Samme kurv må have forskellige start- og udløbsdatoer. Kurven afgrænses
   ikke automatisk efter måned, kvartal eller præcis udløbsdato.
   - **Status:** en linje i en kurv tæller som **I gang**, også før der er et tilbud. Oversigten viser, hvilken kurv linjen
     tilhører. Kurven registreres ikke som "Tilbud sendt". Eksisterende regler om statusforrang bevares (fx Servicetilstand
     Fravalgt vinder; en skrevet status går forud for den afledte).
   - **Flere kurve:** en linje må ligge i flere kurve. Så vises en gul ⚠, og ved musen over står de øvrige kurves numre,
     fx "Linjen ligger også i fornyelseskurv FK-12345 og FK-12346." En **flytning** fjerner stadig linjen fra den
     oprindelige kurv.
3. **Fra kurv til faktura:**
   1. Markér linjer → "Flyt til fornyelseskurv" → kurven får sit nummer.
   2. Arbejd med kurven; vælg serie-/instansnumre og varelinjer og overfør dem til Cisco CCWR (konfiguration, pris,
      evt. fælles udløbsdato).
   3. Eksportér quoten fra CCWR og importér filen i **samme** kurv; den sammenholdes med kurvens linjer, så priser og
      konfiguration kommer med.
   4. Programmet danner tilbuddet ud fra kurven.
   5. Tilbuddet godkendes og bookes.
   6. Den eksisterende Navision-/Excel-eksport bruges til fakturering i Navision.
4. **GU, kundekonti og debitor:** GU i Cisco er det samlede overblik. Tilbud og fakturering knyttes til Navision-debitornummer
   og kundenavn. Samme GU kan have flere kurve og tilbud ved siden af hinanden. Opdeling er valgfri: alle linjer fra én
   kundekonto under GU'en kan flyttes til en separat kurv med eget tilbud; resten bliver. Flytning må ikke utilsigtet
   duplikere linjer. Linjerne kan også blive samlet. Debitornummer vælges pr. tilbud. GU, Cisco-kundekonto og
   Navision-debitornummer er **ikke** nødvendigvis én-til-én. Navision-debitornummer og kundenavn er det besluttede grundlag
   for tilbud og fakturering. Om QS-filen har debitoroplysningerne og koblingen, er ikke
   verificeret (koordineres med #58; ingen opfundet mapping).
5. **Afslutning og næste periode:** efter kundeaccept og booking i Cisco bevares den afsluttede fornyelse med kurv,
   tilbud og historik. En ny udløbsdato flytter ikke afsluttet historik over på næste fornyelse. Ved næste udløb (fx efter
   1 eller 3 år) startes en ny kurv.
6. **Afgrænsning:** et særskilt sagsbegreb er ikke godkendt. Automatisk gruppering efter kunde og periode er **ikke**
   valgt som grundlag for kurvene (se TODO "Fornyelseskurv"). Kurvens datamodel foreslås først, når den skal bygges.

**Det findes allerede (main, v1.29.0) og kan muligvis genbruges – skal undersøges før et løsningsforslag:**

| Behov i #59 | Findes i dag | Mangler / skal afklares |
|---|---|---|
| Find enheder efter udløb | Fornyelsesoverblikket: filtre på udløb (30/60/90, fra–til), markering af linjer, kopiering af instans- og serienumre til CCWR (v1.27.0) | Udvid perioden for én kunde; knappen "Flyt til fornyelseskurv" |
| Fornyelseskurv | Intet tilsvarende. Renewal-tilbud har status **Kladde**, versioner og feltet **Navision Gentegningskladde nummer** (påkrævet), men det er tilbuddet – ikke kurven | Ny kurv med eget nummer; linjerne viser, at de ligger i en kurv |
| Import af Ciscos eksportfil | Tilbud dannes i dag direkte fra Ciscos fil (filens indlæsning kan genbruges) | Importér filen i en bestemt kurv og sammenhold (nye, manglende, ændrede linjer) |
| Tilbud, godkendelse, booking | Renewal-tilbud, Booket og Genåbn (v1.28.0) | Tilbuddet dannes fra kurven |
| Navision-eksport | Eksisterende journal-/Excel-eksport (v1.24.1/v1.24.2) | Uændret |
| GU og kundekonto | Linjerne har GU (`gu`, `gu_name`) og Cisco-kundekonto (`customer_id`) fra CCW-R | Flytning af én kundekontos linjer til ny kurv |
| Debitornummer | Ét frit debitornummer pr. tilbud | Ingen liste over Navision-debitorer; kobling GU/konto → debitor ikke verificeret (#58) |
| Afsluttet fornyelse | Én fornyelse ad gangen (v1.23.0, `period_history`), tilbuddets periode og booking (v1.28.0), aktivitetslog (v1.30.0, PR #57) | Kurven skal høre til samme periode og bevares, når en ny periode starter |

**Mulige konflikter med eksisterende regler (skal afgøres, før der bygges):**
- **Navne:** løst med "fornyelseskurv" (gentegningskladde = Navisions nummer; Kladde = tilbudsstatus).
- **Fravalg ved gem (v1.28.0):** et gemt tilbud skriver "Kunden har fravalgt" på fravalgte linjer. En linje, der tages ud
  af en kurv eller flyttes til en anden kurv, er ikke et fravalg fra kunden og må ikke skrive Fravalgt.
- **Flere tilbud på samme linje (v1.28.0):** giver ⚠ og kræver bekræftelse ved booking. En flytning mellem kurve skal
  ske i én handling, så linjen hverken optræder i begge eller i ingen. Reglen om flere tilbud/versioner ændres ikke generelt.
  Afklaret: en linje må ligge i flere kurve (gul ⚠ med de øvrige kurves numre); flytning fjerner den fra den gamle kurv.
- **"I gang":** afklaret – en kurvlinje er I gang og viser sin kurv. Den afledte kategori skal defineres i `statuses.py`
  (som "I tilbud" i dag) og må ikke overskrive en skrevet status eller gå forud for Fravalgt/Booket.
- **Kundeaccept og booking:** afklaret – én samlet registrering, Tilbud → **Booket**, som Booket-knappen i dag (v1.28.0).
  Ingen særskilt registrering af kundeaccept. Besvarer spørgsmålet i TODO 40 på PR #57, som opdateres, når #57 er lagt sammen.
- **Sagsbegrebet (TODO 39 på PR #57):** forslaget "koncern + udløbsperiode" er ikke valgt som grundlag for kurvene.
  Etape 2–5 (opgaver, kontrolpunkter, risiko, Mine næste handlinger) skal tage højde for, at kurven – ikke en automatisk
  sag – er arbejdsenheden. Dette indarbejdes i etape-tabellen, når PR #57 er lagt sammen.

## Bemærkninger
- Ifølge #6 skal programmet bagefter prioritere fejlrettelser og færdiggørelse frem for nye funktioner.
- Ufærdige funktioner presses ikke med til uge 44. Kræver omfanget det, melder Claude tidligt tilbage med et forslag til prioritering.
