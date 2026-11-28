# ROADMAP – Cisco Renewals Manager

Versionsplanen. Claude foreslår, og ejeren godkender. Opgaverne står i GitHub Issues, og beslutningerne står i `TODO.md`.

**Krav** = om kravene er besluttet.
**Version** = om placeringen i versionsplanen er godkendt.

Begge skal være på plads, før der bygges.

Status: 22-10-2026. v1.28.0 (PR #56), v1.29.0 (Mac, PR #53) og v1.30.0 (aktivitetslog, PR #57) er lagt sammen i `main`. v1.30.0 er pakket til udlevering (indeholder også v1.29.0). Fornyelseskurven (#59): **v1.31.0 = leverance 1 + 2** er godkendt og lagt sammen (PR #65 og PR #67); ingen pakke endnu. **Versionsplan godkendt af ejeren 23-10-2026: v1.32.0 = #63 (bookinglås, PR #68), v1.33.0 = #66 (QS-import, PR #69), v1.34.0 = #64 (frister og notifikationer, PR #71) – alle lagt sammen. v1.35.0 = #77 (Annullér booking) er lagt sammen; **samlet pakke v1.35.0 bygget 23-10-2026 til ejerens afprøvning (ikke udleveret til teamet)**. **v1.35.1 (#80/PR #81), v1.35.2 (#82/PR #83) og v1.35.3 (#84/PR #86) er lagt sammen 23-10-2026; samlet testpakke v1.35.3 bygget til ejerens afprøvning (ikke udleveret til teamet).** **v1.35.4 = #73 (Gentegningskladde, PR #90) og v1.36.0 = #55 (brugere, teams, roller og adgang, PR #92 og #94) er lagt sammen; samlet testpakke v1.36.0 bygget 24-10-2026 til ejerens afprøvning (#96, ikke udleveret til teamet).** **v1.36.1 = #99 (PR #103), #102 (PR #105) og #89 (PR #104) er lagt sammen; samlet pakke v1.36.1 bygget 24-10-2026 til ejerens afprøvning og udgivelse (#115, ikke udleveret til teamet).** **v1.37.0 (#74, PR #101/#119), #88 del 1 (PR #120) og #34 (PR #114) er lagt sammen; samlet pakke v1.37.1 bygget 25-10-2026 til ejerens afprøvning (#121, ikke udleveret til teamet).** **v1.38.0 = #75 (PR #123, #124 og #126) er lagt sammen; samlet pakke v1.38.0 bygget 25-10-2026 til ejerens afprøvning (#127, ikke udleveret til teamet).** **v1.39.0 = #95 fase B (kundeportal-demo, PR #97 og #100) er lagt sammen; testkandidaten v1.39.0 (25-10-2026) blev sat i bero (kostpris på kundetilbud, #89) og er erstattet af samlet testpakke v1.39.1 = v1.39.0 + #89-rettelsen (PR #135), bygget 26-10-2026 til ejerens afprøvning (#131, ikke udleveret til teamet, ingen kundeadgang).** Videre: v1.37.0 = #74 (sammenhold kladde med CCWR-eksport), v1.38.0 = #75 (dan tilbud fra kladde) – godkendt af ejeren 23-10-2026. #76 (debitor) afventer #58.** #63 er under gennemgang i PR #68; #64 i PR #71 (oven på #68, med main integreret). Ingen pakke før ejerens godkendelse. Startgodkendelsen til #63 og #64 er givet af ejeren (PR #61, 22-10-2026). #59 forbliver åbent.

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
| v1.29.0 | Mac-version: samme program og ZIP på Windows og Mac, `START_MAC.command`, PDF via `INSTALL_PDF_MAC.command`, sikker opdatering på Mac, testvejledning | #52 / PR #53 | Besluttet (ejerens bestilling 22-10-2026) | Versionsplan godkendt af ejeren 22-10-2026. Lagt sammen i `main` 22-10-2026 (PR #53, merge-commit adcaa90) efter ejerens besked; ikke pakket til udlevering. Startet og brugt på fysisk Mac (testpakke, 22-10-2026); opdatering, PDF, Safari og Intel ikke bekræftet. De udleverede "v1.28.0"/"v1.28.1" var testpakker. Koordineret med #41 (ingen overlap: kun Mac-start, rettigheder og genstart). |
| v1.30.0 | Fælles aktivitetslog: hvem, hvornår, før/efter og begrundelse; 🕘 historik på linjer, subscriptions og tilbud; Aktivitetslog under Indstillinger (administrator); kontrol af loggen. Etape 1 af fornyelsesarbejdsgangen (punkt 10) | #28 / PR (ny) | Indhold: ejerens roadmap 22-10-2026. Besluttet af ejeren 22-10-2026: kun administrator ser hele loggen, intet slettes, før Atea fastsætter en opbevaringstid | Versionsplan godkendt af ejeren 22-10-2026. Lagt sammen i `main` 22-10-2026 (PR #57, merge-commit 5cf2a9a) og pakket til udlevering efter ejerens besked. |
| v1.36.0 | Brugere, teams, roller og adgang: team ≠ rolle ≠ undtagelse, effektiv adgang med forklaring, flytning med præcis samme adgang; side med Brugere/Teams/Adgang (to PR'er: A model og server, B brugerflade) | #55 | Besluttet | Godkendt af ejeren 23-10-2026 |
| v1.36.1 | Rettelser efter ejerens test af v1.36.0: samlet brugeradministration (Opret bruger, ret profil, deaktivér/genaktivér med åbne ansvar, matrix-dropdown Ingen adgang/Se/Se og rette/Følg roller, Administrator kun på profilen) – PR A; toplinje med klokke og profilbillede, Min profil (eget billede), Ugens postmand til højre og rotation fra brugerprofiler – PR B | #99 (PR A), #102 (PR B) | Besluttet 24-10-2026 | Godkendt af ejeren 24-10-2026 (før #74 PR 1) |
| v1.36.1 | Valgfri kostpriser i kundetilbud Excel/PDF (kun Renewal, gemmes på tilbuddet, bekræftelse) – PR C | #89 | Besluttet 24-10-2026 | Godkendt af ejeren 24-10-2026 (sammen med #99 og #102) |
| v1.37.0 | Gentegningskladde 1/3: sammenhold kladden med Ciscos CCWR-eksport (flyttet fra v1.36.0) + foreløbigt fravalg i tilbud | #74 | Besluttet | Godkendt af ejeren 23-10-2026. Lagt sammen (PR #101 og #119); ikke udgivet for sig selv – indgår i pakke v1.37.1 |
| v1.37.1 | Samlet pakke: v1.37.0 + "Booket til <dato> – afventer Cisco" (#88 del 1, PR #120) + direkte links/genindlæsning (#34, PR #114) | #121 | Besluttet | Klargøring godkendt (#121). Pakke bygget 25-10-2026 til ejerens afprøvning; merge og udlevering afventer ejerens godkendelse |
| v1.38.0 | Gentegningskladde 2/3: dan tilbud fra kladden (flyttet fra v1.37.0) – booking med NEW (PR #123), tilbud fra kladde (PR #124), sikker kobling af tilbud uden kladde (PR #126) | #75, #127 | Besluttet | Godkendt af ejeren 23-10-2026. Lagt sammen (PR #123, #124 og #126). Klargøring godkendt (#127). Pakke bygget 25-10-2026 til ejerens afprøvning; merge og udlevering afventer ejerens godkendelse |
| v1.39.0 | Kundeportal fase B (demo): kundebrugere med adgang pr. Cisco-kundekonto under GU, Ciscos enheder og EA-aftaler, "Vis som kunde" fra kundekartoteket. To PR'er: B1 model og kunde-API, B2 brugerflade | #95, #131 | Besluttet (ejerens beslutninger 24-10-2026 kl. 06:30, 06:50 og 06:52) | Godkendt af ejeren 24-10-2026. Lagt sammen (PR #97 og #100). Klargøring godkendt (#131). Kandidaten v1.39.0 er erstattet af v1.39.1 (nedenfor). Ingen kundeadgang, ingen åbning mod internettet |
| v1.39.1 | Samlet testpakke: v1.39.0 + "Vis listepris og rabat" i stedet for "Medtag kostpriser" (#89, PR #135) | #131, #89 | Besluttet (ejerens korrektion 26-10-2026) | Klargøring af v1.39.1 til ejerens afprøvning godkendt 26-10-2026. Merge af release-PR #132 og udlevering afventer ejerens godkendelse |
| v1.39.2 | Rettelse af Navision-journalen: Fra-/Tildato som Excel-datoer, salgsbeløb = tilbudslinjens total ved antal over 1; kostpris uændret indtil Navision-test (NAVISION_TEST_137.md). Bygger oven på v1.39.1 og indeholder også main efter v1.39.1 (#89-rettelsen PR #136) | #137 / PR #138 | Fejl, høj prioritet (ejeren 26-10-2026) | Versionsplacering v1.39.2 godkendt af ejeren 26-10-2026. Forudsætter, at release-PR #132 (v1.39.1) lægges sammen først. Merge og udlevering afventer ejerens godkendelse og Navision-afprøvningen |
| v1.39.9 | Samlet version: Gentegningskladder under Renewal Tilbud (#166, PR #168), kolonnevalg på PMC-ark, Cisco Service, Cisco Licenser, Cisco Subscriptions og Subscriptions-ark (#165, PR #169) og Min menu (#167, PR #170). Indeholder også v1.39.7 (#158) og v1.39.8 (#161), hvis versions-PR'er (#160, #163) ikke er lagt sammen | #165, #166, #167 | Besluttet (ejeren 28-10-2026) | Samlet version godkendt af ejeren 28-10-2026. Lagt sammen (PR #168, #169 og #170). Testpakke bygget 29-10-2026 til ejerens afprøvning; merge af versions-PR'en og udlevering afventer ejerens godkendelse |
| v1.39.11 | Installerbar opfølgning til v1.39.10: Min side med statusvalg og Subscriptions-kasse (#178, PR #180), eksisterende main inkl. #181; uden PR #179 | #178 | Besluttet | Klargøring og ZIP godkendt af ejeren 29-10-2026. Testpakke leveret. Versions-PR #182 er ikke lagt sammen; v1.39.12 indeholder samme indhold |
| v1.39.12 | Hurtigere Cisco-visninger: smalt indeks, sideskift i to trin, filterværdier i ét gennemløb, ekstra Cisco-kolonner i baggrunden (Del 2 af #173). Indeholder også v1.39.11 (#178) og testrettelserne #181 og #188 | #175 / PR #179 | Besluttet (ejeren 29-10-2026) | Udvikling godkendt 29-10-2026; lagt sammen (PR #179). Versionsnummer v1.39.12 besluttet af ejeren 30-10-2026. Klargøring af versions-PR og testpakke godkendt; merge af versions-PR'en og udlevering afventer ejerens godkendelse |
| v1.39.10 | Rene Cisco-visninger: ingen PMC-/Navision-kolonner og -filtre i Cisco Service, Licenser og Subscriptions, alle CCW-R-kolonner i Kolonner … (gemt pr. profil), rødt mærke "Fravalgt via PMC" i Find enhed (Del 1 af #173) | #174 / PR #176 | Besluttet (ejeren 29-10-2026) | Versionsplacering godkendt af ejeren 29-10-2026. Lagt sammen (PR #176); testpakke afventer ejerens afprøvning. Merge af versions-PR'en og udlevering afventer ejerens godkendelse. Del 2 (#175, hastighed) startes først efter ejerens særskilte svar |
| v1.46.0 | Datakontrol under Data og import (kontrol 1, 2, 3, 4 og 6, kun aflæsning) og advarsler for kontrol 1 og 6 i CCW-R-forhåndsvisningen. Kontrol 5 udsat | #208 | Besluttet | Krav, version og designspec (placering A) godkendt af ejeren 01-11-2026. Bygget i PR (afventer review). Merge, udlevering og installation afventer ejerens godkendelse |
| v1.46.0 | QS-liste under Fornyelsesoverblik: matchtilstand pr. linje, fælles listefunktioner, kolonnevalg pr. profil; den lille QS-liste under Data og import erstattet af links (én QS-liste) | #214 | Besluttet | Krav (valg A), version, designspec og udviklingsstart godkendt af ejeren 01-11-2026. Bygget i PR (review efter PR #212 og PR #215). Merge, udlevering og installation afventer ejerens godkendelse |
| v1.44.2 | Samlet testpakke: PMC-koblingen bruger kun serienummeret, når instansnummeret ikke findes hos Cisco (#207, PR #209), og v1.44.1 – minor-linjer uden Service SKU (#200, PR #202). Uden PR #206 | #210 | Besluttet | Version og klargøring af versions-PR og testpakke godkendt af ejeren 01-11-2026. Merge af versions-PR'en, udlevering til teamet og installation afventer ejerens godkendelse |
| v1.46.0 | Fornyelsesoverblik: klik på firmanavn filtrerer listen til præcis det firma (kolonnefilteret Kunde); øvrige filtre bevares, ✕ fjerner kun firmafilteret. Sammen med Datakontrol (#208, PR #212) | #213 | Besluttet 01-11-2026 | Version og designspec godkendt af ejeren 01-11-2026. Merge, udlevering og installation afventer ejerens godkendelse |
| v1.48.0 | #222 del 1–4: Vis alle kunder / Fold sammen og prognosen på Antal linjer (PR #223), Linjer pr. side på alle lister (PR #224), konkurrencen efter Booket % med Fravalgt i grundlaget, lille som standard og navneklik (PR #225), kortene Kvartalets fremdrift, Hvad mangler jeg? og Mine største åbne kunder (PR #226). Kurven (E2) er ikke med | #222 | Besluttet | Version og start godkendt af ejeren 02-11-2026. Lagt sammen (PR #223–#226). Versionsklargøring og testpakke til ejerens afprøvning godkendt 03-11-2026. Merge af versions-PR'en og udlevering afventer ejerens godkendelse |
| v1.49.0 | Snart fredag: valgfrit kort med ugedagen (ølglas mandag–fredag, Out of office i weekenden) på Min uge og EA – Min side, skjult som standard uden "Nyt", skift ved midnat i dansk tid | #227 | Besluttet | Design, krav, version (selvstændig efter v1.48.0) og udviklingsstart godkendt af ejeren 03-11-2026. Lagt sammen (PR #232). Versionsklargøring og testpakke 03-11-2026 (AFL-I227-10). Merge af versions-PR'en og udlevering afventer ejerens godkendelse |
| v1.50.0 | Kundeidentitet fra QS: debitornummer på kundekortet (flere numre pr. kort, ét kort pr. nummer), automatisk kobling af kendte numre, nyt kundekort ved helt nyt nummer uden muligt match, navneskift → nyt hovednavn og gammelt navn som alias (logges), køen "Kundematch" i den eksisterende Datakontrol og optælling i QS-forhåndsvisningen. To PR'er: A data og import, B køen og hovednavn/aliaser på skærmen | #230 | Besluttet 03-11-2026 (beslutning 1–4) | Versionsplan godkendt af ejeren 03-11-2026. Lagt sammen (PR #237); versions-PR lagt sammen (PR #238). Udleveres som testpakken bygget fra `6dce09a` (ejerens beslutning 04-11-2026, se `TODO.md`) |
| v1.51.0 | Automatisk ansvarlig på tværs af Cisco-konti: Cisco-konto knyttes til debitornummer via sikkert QS-linjematch (konflikt → køen), ny regel efter "samme Cisco-konto" og før "samme koncern", flest linjer vinder, uafgjort → nyeste startdato, stadig lige → tom; kun linjer uden ansvarlig | #228 | Besluttet 03-11-2026 (beslutning 5–6b) | Versionsplan godkendt af ejeren 03-11-2026, udviklingsstart 04-11-2026. Lagt sammen (PR #240). Udgives ikke for sig: versions-PR #245 er lukket, og indholdet udgives i den samlede v1.51.1 (ejerens beslutning 04-11-2026) |
| v1.51.1 | Samlet udgivelse af v1.51.0 (#228) og kundeklikket fra Min uge (#241): kundeklikket fra "Kunder at tage fat i · Fornyelser" viser kunden som synligt filter (✕ fjerner kun kunden), perioden står synligt under Udløb og kan ændres – også til fremtidige perioder; "Alle" under Udløb gælder kun tid, aldrig status. Begge versionsnoter bevares | #228, #241 | Besluttet 04-11-2026 | Placering før #229 og #235 samt designspec og udviklingsstart for #241 godkendt af ejeren 04-11-2026. Én samlet versions-PR besluttet af ejeren 04-11-2026. Lagt sammen (PR #240 og #243); versions-PR lagt sammen (PR #246). Pakke bygget 04-11-2026 fra `c1bddfc` (PR #246). Testet, godkendt og udleveret til teamet af ejeren 04-11-2026 |
| v1.52.0 | Ret serviceansvarlig i Fornyelsesoverblikket for hele kunden: gemmes som regel for kunden (også nye linjer), forrang over import, "Brug automatisk ansvarlig" fjerner reglen, kræver Se og rette, logges | #229 | Besluttet 03-11-2026 (beslutning 7–8) | Versionsplan godkendt af ejeren 03-11-2026; udviklingsstart 04-11-2026. Lagt sammen (PR #247, `1154e03`). Versions-PR #248 oprettet, og testpakke bygget 04-11-2026 fra `fdf1fba` (#229). Testpakken er testet, godkendt og udleveret til teamet af ejeren 04-11-2026. Versions-PR #248 lagt sammen 04-11-2026 |
| v1.53.0 | Samlet version med to separate sager og egne tests: (1) Datakontrol: kunder med mindst to forskellige navngivne serviceansvarlige på Service og Licenser; linjer uden ansvarlig vises særskilt og tæller ikke som en ekstra ansvarlig; rettelse med #229's funktion (#235). (2) Forsideboksen "Uden serviceansvarlig" for Service, Licenser og Subscriptions (#244) | #235, #244 | Besluttet 04-11-2026 | Versionsplan godkendt 03-11-2026; samling i v1.53.0 godkendt 04-11-2026. Lagt sammen (PR #249 og #250); versions-PR lagt sammen (PR #251). Versions-PR og ZIP bestilt af ejeren 05-11-2026 (`TODO.md`). Udgivelse og udlevering til teamet er ikke registreret som godkendt |
| v1.53.1 | Rettelser efter systemgennemgangen 05-11-2026 (#255): (1) "-", "--", "–" og "N/A" = tomt felt i QS-filen og PMC-arket; en tom celle sletter aldrig en gemt værdi (#252). (2) Valuta fra indstillingen på Min uge, rigtigt antal rækker i aktivitetsloggen ved Subscriptions-import og tre faste tekster (#256) | #252, #256 | Besluttet 05–06-11-2026 | Versionsplan og udviklingsstart godkendt af ejeren 06-11-2026 kl. 00:35. Lagt sammen (PR #263 og #264); versions-PR lagt sammen (PR #271). Udgivelse og udlevering til teamet er ikke registreret som godkendt |
| v1.54.0 | Bruges ikke | – | – | Ejerens beslutning 07-11-2026 kl. 17.27 (#255): indholdet (#234, #265, #270) er flyttet til v1.55.1, og milestonen v1.54.0 bruges ikke længere |
| v1.55.0 | QS: samlede Architecture-linjer og konfliktgrupper (#253 + #254) og Look-Up Customer Name som kundekortets visningsnavn (#259) | #253, #254, #259 | Besluttet 05–06-11-2026 (#255) | Ejerens beslutning 07-11-2026 kl. 17.27 (#255): v1.55.0 = #253 + #254 + #259, uden #257 og #258. Lagt sammen (PR #268, #276 og #277); versions-PR lagt sammen (PR #278). Udgivelse og udlevering til teamet er ikke registreret som godkendt |
| v1.55.1 | "Ingen svar fra kunden" tæller som Fravalgt (#234), valuta i KAM-pakken (#265), Kundematch med "Alle" ved genindlæsning (#270) og "Alle slutkunder i koncernen" ved CCW-R-tilbudsimport (#272) | #234, #265, #270, #272 | Besluttet | Placering godkendt 04-11-2026, omnummereret v1.54.0 → v1.55.1 07-11-2026 (#255); #272 og #265 godkendt 08-11-2026. Lagt sammen (PR #273, #279, #280 og #281); versions-PR lagt sammen (PR #282). Udgivelse og udlevering til teamet er ikke registreret som godkendt |
| v1.55.2 | QS-opdeling med samme Architecture flere gange og forskellig OTRR | #253 / PR #284 | Besluttet | Version godkendt af ejeren 08-11-2026 (#255). Lagt sammen (PR #284). Udgivelse og udlevering til teamet er ikke registreret som godkendt |
| v1.55.3 | Do Not Renew: linjer, der fornyes via EA eller en subscription, tæller ikke (#258) · PMC-/QS-kobling på instans + serviceniveau, Booket (Cisco) på ny kontrakt og sikkert periodeskift (#257 del 1) | #258, #257 | Besluttet | Udviklingsstart godkendt af ejeren 09-11-2026. Lagt sammen (PR #285, #289 og #290). Udgivelse og udlevering til teamet er ikke registreret som godkendt |
| v1.56.0 | Booket (Cisco), når Cisco selv har fornyet til en ny instans | #257 del 2 / PR #293 | Besluttet 09-11-2026 | Lagt sammen 10-11-2026 (PR #293, merge-commit `eb9a794`). Udgivelse og udlevering til teamet er ikke registreret som godkendt. #257 del 3, #260, #261 og #262 kom ikke med (se "Ikke placeret endnu") |
| v1.57.0 | Beregning HW Support: Ciscos IB Assessment-fil ind, EA-teamets beregningsark udfyldt (Step 1) | #291 / PR #296 | Besluttet | Lagt sammen 10-11-2026 (PR #296, merge-commit `c0dfd61`). Udgivelse og udlevering til teamet er ikke registreret som godkendt |
| v1.58.0 | #295 afsnit A: kundekort på Navision-debitorer (debitoren er grundstenen, ingen beslutninger ved import, teamet lægger sammen og flytter på kortet), forslag, "uden debitor", Kundestruktur i stedet for Kundematch, Min uge pr. koncern. Tre PR'er: A1 model, import og opgradering → A2 kundekortet → A3 Min uge, Fornyelsesoverblik og kladde | #295 | Besluttet 10-11-2026 (krav 1–30, E1–E9) | Version og udviklingsstart godkendt af ejeren 10-11-2026 kl. 14:32. Lagt sammen: A1 10-11-2026 (PR #298, `5ef9933`), A2 11-11-2026 (PR #300, `cf468b0`), A3 11-11-2026 (PR #303, `f3a3bd8`). Udgivelse godkendt af ejeren 11-11-2026; versionsnummer og note i udgivelses-PR'en. ZIP bygges, når den er lagt sammen. Afsnit B er ikke med |
| v1.59.3 | Kundekortet læser Navisions nye kolonner `SP_KoncernRelation` og `SP_Spærret`; Spærret "Nej"/tom/"N/A" = ikke spærret | #295 | Besluttet (ejerens svar 12-11-2026, AFL-I295-11) | Version og udviklingsstart godkendt af ejeren 12-11-2026 (v1.59.3 kl. 11:21; lægges sammen efter v1.59.2, #308/PR #310). Lagt sammen 12-11-2026 (PR #311, `7c83b43`). Kommer med i pakken v1.60.0 |
| v1.60.0 | Sæsontemaer del 1: temapakker (kontrol, gem, perioder, Automatisk, Stop, Fjern), pynten for medarbejderne, Min profil → Sæsonpynt og den medfølgende Jul (Automatisk fra start). To PR'er: A serveren → B brugerfladen og Jul | #275 del 1 | Besluttet 12-11-2026 (krav, T1–T11, designspec med tillæg 1) | Version og udviklingsstart godkendt af ejeren. PR A lagt sammen 12-11-2026 (PR #309, `9539bda`), PR B lagt sammen 12-11-2026 (PR #313, `742e15a`). Fuld `ci` på `main` `742e15a` kørt 12-11-2026. Release-PR til ejerens gennemgang; merge, udgivelse, bygning og udlevering af ZIP er ikke godkendt |
| v1.61.0 | Takeover-muligheder ("Potential Takeover" = Yes): tæller ikke, egen Kategori med forklaring og mærker, og det skjulte kundenummer bruges aldrig (ansvarlig, Uden debitor, kontoplacering, #229-kontoregler, aftaleplacering, kundeportal). To PR'er: A serveren → B brugerfladen | #261 | Besluttet (ejerens beslutning 5 på #255, designspec godkendt 12-11-2026) | Version, design og udviklingsstart godkendt af ejeren 12-11-2026 kl. 10:28. PR A lagt sammen 13-11-2026 (PR #312, `fbadc37`), PR B lagt sammen 13-11-2026 (PR #317, `e44a761`). Versions-PR til review; merge af versions-PR'en, udgivelse, bygning og udlevering af ZIP er ikke godkendt |
| v1.62.0 | Hovedkontrakt pr. linje fra QS-filens `SP_MainContract…`-felter: kolonnen Hovedkontrakt (ikke standard) i Fornyelsesoverblikket og QS-listen, kundekortets opdeling pr. hovedkontrakt (nyeste øverst) og søgning på kontraktnummer (B1, krav 13 og 15). Forslaget "Opret Navision-kladden på hovedkontrakt <nr.> (nyeste)" på gentegningskladden og Renewal-tilbuddet, også pr. debitor; spærret debitor = forslaget med advarsel (B2, krav 16–17). To PR'er: B1 → B2 | #295 afsnit B | Besluttet 10-11-2026. "Åben" = Ændringsstatus "Åben" (12-11-2026). Spærret debitor besluttet 14-11-2026 (AFL-I295-16) | Version og udviklingsstart godkendt af ejeren 13-11-2026 (AFL-I295-14). B1 lagt sammen 14-11-2026 (PR #319, `8025c42`), B2 lagt sammen 14-11-2026 (PR #320, `d1c61f3`). Versions-PR til review; merge af versions-PR'en, udgivelse, bygning og udlevering af ZIP er ikke godkendt |
| v1.62.3 | "Se alle" på kortet Cisco-prisstigning (alle kunder i valgt sortering, samme felter, ingen beløb) og internt Excel-udtræk (Kunder · Enheder · Om udtrækket, kun administrator ved prisfilen) | #331 | Besluttet 24-11-2026 (ejerbeslutning 1–3) | Version og udviklingsstart godkendt af ejeren 24-11-2026 (design ikke nødvendig). PR til review; merge, udgivelse og ZIP er ikke godkendt |
| v1.62.2 | Kortet "Cisco-prisstigning" på Min uge: Ciscos prisliste (fanen Services) indlæses under Data og import; top 5 kunder efter fire sorteringer – kun antal berørte enheder og vægtet stigning i %, ingen beløb | #329 | Besluttet 24-11-2026 | Version, designspec, én samlet PR og udviklingsstart godkendt af ejeren 24-11-2026. PR til review; merge, udgivelse og ZIP er ikke godkendt |
| v1.62.1 | Kundekartoteket viser linjerne (instans, serienummer, produkt, slutdato), grundlaget og andre debitorer, før en Cisco-konto placeres; "Vis de n linjer i Fornyelsesoverblikket" på kontoens ID | #324 | Besluttet 16-11-2026 (krav 1–6) | Version og udviklingsstart godkendt af ejeren 16-11-2026 (design ikke nødvendig). PR til review; merge, udgivelse og ZIP er ikke godkendt |
| v1.63.0 | QS-filen: tilbudsalternativer – flere tilbud på samme enhed (kun Tilbuds nr., Beskrivelse og Status forskellige) bliver én QS-linje med alle tilbud bevaret; intet vælges, og antal/beløb lægges ikke sammen på tværs. To PR'er: PR 1 regel, lager og forhåndsvisning → PR 2 QS-listen (kolonner, "Vis tilbudsalternativer", søgning på alternativernes Tilbuds nr. og Beskrivelse) | #253 | Besluttet 17-11-2026 (T1–T9, B1, B3, afsnit 15.1) | Version (B2), designspec og udviklingsstart godkendt af ejeren 17-11-2026. PR 1 til review; merge, udgivelse og ZIP er ikke godkendt |
| v1.65.0 | Ciscos listepriser (GPL), del 1: ny fane Indstillinger → Prisliste (import af Ciscos prisliste Products & Services med strømlæsning op til 200 MB, forhåndsvisning, aktiv liste, dækning, alder over 30 dage, historik og internt Excel-udtræk kun for administratoren; kassen Cisco-prisstigning flyttes hertil med overskriften "Cisco-prisstigning · varslede prisændringer") og kolonnen "Listepris (GPL, 12 mdr.)" på servicelinjer i Fornyelsesoverblik og Cisco Service. Licenslinjer ikke med (valg A). To PR'er: A serveren → B brugerfladen. Del 2 (Service til produkt og serviceforslag) er #348 uden version | #347 | Besluttet 26-11-2026 (K1, K2, K4, K6, K7; beslutning 1–3 og 7) | Version, designspec og udviklingsstart godkendt af ejeren 26-11-2026 (AFL-I347-8). Merge, udgivelse og ZIP er ikke godkendt |

**Leveringsrækkefølge (ejerens beslutning 22-10-2026):** separate opdateringer, som gennemgås og godkendes hver for sig:
v1.26.0 (EA-test, PR #43 – leveret) → v1.26.2 (opdateringsrettelse + profilskifter, PR #49 – første installation manuel) → v1.27.0 (Fornyelsesoverblik, PR #44 – lagt sammen)
→ v1.28.0 (Renewal-tilbud → Fornyelsesoverblik, PR #56 – lagt sammen) → v1.29.0 (Mac, PR #53) → v1.30.0 (aktivitetslog, PR #57) – rækkefølgen 1.28.0 → 1.29.0 → 1.30.0
er godkendt af ejeren 22-10-2026. Mac-testpakkerne "v1.28.0"/"v1.28.1" var kun testpakker. Hver ZIP bygges fra
`main`, når den pågældende PR er lagt sammen. Godkendelse af rækkefølgen er ikke godkendelse af sammenlægning.

## Fornyelsesarbejdsgang og dokumentation (ejerens roadmap 22-10-2026)

Ejerens beslutning: alle 10 funktioner bevares. Første fase er godkendt som **udviklingsretning**: 1, 2, 3, 6, 9 og 10.
Punkt 4, 5, 7 og 8 er til senere. Retningen er ikke en godkendelse af konkrete kodeændringer eller af sammenlægning.
Arbejdsgangen er: find og fordel → kontrollér grundlag → afklar behov → tilbud → opfølgning og risiko → bestilling og
dækning → afslut med resultat.

**Cisco CX Audit:** Funktionerne gør dokumentationen lettere. De er ikke kontrolleret mod Ateas aktuelle auditcheckliste,
så programmet påstår ingen compliance.

| # | Funktion | Fase | Findes i dag (main, 22-10-2026) | Mangler |
|---|---|---|---|---|
| 1 | Mine næste handlinger på forsiden | Første | Min side har udløb 30/60/90, "Mangler status", kunder at tage fat i, tilbud der venter på svar, kvartaler og konkurrence. "Kræver handling" og datakvalitet findes i Fornyelsesoverblikket. | Opgaver med ejer og frist, udsæt/afslut med begrundelse, rykkere, manglende ordre, sager uden ejer, én prioriteret liste med direkte link. |
| 2 | Fornyelsesplan og kontrolpunkter | Første | Udløbsvinduer (30/60/90, FYRR/PYRR). Perioder pr. fornyelse (v1.23.0). Prisbeskyttelse kun på tilbud. Opsigelsesfrist kun på subscriptions. | Konfigurerbare T−180/90/60/30, registrering af dato/ansvarlig/vurdering/næste handling, adskilte datotyper, håndtering af ændret udløb. |
| 3 | Risiko og løsningsplan | Første | Intet (kun farven "risiko" og mærket Overdue på subscriptions). | Det hele. |
| 4 | Kontrol af datagrundlag | Senere | Afstemning PMC ↔ Cisco, datakvalitetskort, "Datakilder · sidst opdateret". | Kontrol før tilbud, Navision, entydigt debitornummer. |
| 5 | Kundens udbytte og adoption | Senere | Intet. | Det hele (manuelt først). |
| 6 | Roller og overdragelser | Første | Teams og rettigheder (`users.py`), ansvarlig på linjer/kunder/tilbud/subscriptions, overdragelse af subscriptions, ansvarsskift på tilbud. Kontakter har en fritekst-rolle. #55 (samlet brugeradministration) og #30 (overdragelse ved deaktivering) er bestilt/åbne. | Faste roller pr. kunde/sag (Renewal-ansvarlig, sælger, CSM, EA-specialist), opgaver med ejer, FocalScope-reference. Skal bygge på #55 – ingen egen brugeradministration. |
| 7 | Samling af kontrakter og udløb | Senere | Intet (idé: co-term-beregner). | Det hele. |
| 8 | LDOS, manglende dækning og migration | Senere | LDOS-regel (tech refresh-leads), udækkede enheder (NEVER COVERED). | Beslutning pr. linje, erstatningstilbud. |
| 9 | Tilbud til bekræftet fornyelse | Første | Tilbudsnr. og tilbudsbehandling på linjerne (v1.27.0). **v1.28.0 (PR #56, leveret 22-10-2026):** tilbud → I gang/Fravalgt, Booket-knap, genåbning, overlap og tilbudshistorik. | Skelne kundeaccept, ordre og bekræftet ny dækning. Ordre afventer datagrundlaget i TODO 26. |
| 10 | Målinger og dokumentationshistorik | Første | Booket % og kvartaler (pipeline), PYRR tabt, statusskift uden person, periodehistorik. **v1.30.0:** fælles aktivitetslog med person. | Renewal rate og rettidighed med definitioner, tal der kan åbnes til linjerne, auditvisning pr. kunde/periode. |

**Foreslået rækkefølge (hver etape i egen PR; kræver ejerens godkendelse af versionsplaceringen):**

| Etape | Indhold | Afhænger af | Acceptkriterier |
|---|---|---|---|
| 1 – v1.30.0 | Fælles aktivitetslog (punkt 10, grundlag for alt andet) | – | Alle ændringer i kernedata logges med person, tid, før/efter og periode, i samme transaktion. Kun tilføjelse, kontrol af kæden. Historik pr. linje/subscription/tilbud for dem, der må se dem. Ældre data vises som "ikke registreret". Ingen ændring af eksisterende regler. |
| 2 | Opgaver og ejerskab (punkt 1 og 6, del 1): én opgavetabel knyttet til de eksisterende nøgler (linje + periode, subscription + periode, tilbud, koncern) med ejer, frist, næste handling og udsæt/afslut med begrundelse. "Uden ejer"-liste til den, der fordeler. | Etape 1. Afklaring af, hvordan opgaver knyttes til fornyelseskurv, linje, tilbud eller en eventuel sag (#59: kurven er besluttet; tilknytningen er ikke). #55 for rollen "fordeler". | Ingen dubletter (fast nøgle pr. kilde, enhed, periode og type). Afsluttede opgaver genåbnes aldrig automatisk. Alle skift logges. Rettighed på serveren. |
| 3 | Kontrolpunkter (punkt 2): T-dage under Indstillinger, som laver opgaver via etape 2. Udløb, prisbeskyttelse, opsigelse og interne frister holdes adskilt. | Etape 2 | Ændret udløbsdato følger periodereglen (v1.23.0). Gentagen import giver ingen nye opgaver. Afsluttede sager springes over. |
| 4 | Risiko (punkt 3): årsag, alvor (Ukendt er standard), ansvarlig, handling, frist og resultat på samme nøgler. | Etape 2–3 | Ukendt ≠ lav. Forklaring på hver markering. Opfølgning ved kontrolpunkter. |
| 5 | Mine næste handlinger (punkt 1): én prioriteret liste på Min side. | Etape 2–4, PR #56 | Samme tal og kategorier som Fornyelsesoverblikket. Udfør næste handling med få klik. |
| 6 | Roller pr. kunde, FocalScope-reference, overdragelse (punkt 6, del 2) | #55, #30 | Ingen egen brugeradministration. Eksisterende ansvarlige bevares. Bygger på #55 (v1.36.0). |
| 7 | Bekræftet fornyelse og målinger (punkt 9 rest + 10 rest): accept/ordre/ny dækning, renewal rate, rettidighed, drill-down. | PR #56, TODO 26 | Ingen opfundne bookingdatoer eller beløb. Fravalg tæller i nævneren; forkert data/dublet adskilles fra reelt tab. |

**Åbne beslutninger (bygges ikke før svar):** se `TODO.md` → "Fornyelsesarbejdsgang (22-10-2026)".

## Senere (EA) – kun afklaring, ingen udvikling før ejerens beslutning
- #45 EA-beregningsregler og økonomifelter · #46 intern konkurrence og EA-dashboard · #47 EA-importens testantagelser
  (bl.a. præcis samme kundenavn på flere faner = samme kunde – testantagelse uden faglig bekræftelse).

## Ikke placeret endnu (afventer ejerens prioritering)

Fotogrenen `assets/ugens-postmand` (kollegers billeder) slettes først efter ejerens besked – se oprydningsplanen i #26.

| Issue | Indhold | Krav |
|---|---|---|
| #34 | Fejl: adressen #homePanel åbner ikke Min side ved genindlæsning | Skal bekræftes |
| #33 | Navision: accepterer Navision tom servicetype på fravalgte linjer? | Afklaring |
| #257 del 3 | Fornyelseskobling: forslag med bekræftelse, log og fortryd | Mangler ejerens regler for forslag, designspec og udviklingsstart |
| #260 | Forsvundne udløbne linjer bliver i PYRR; CCW-R-forhåndsvisningen viser eksportens datointerval | Besluttet. Milestone v1.56.0 er forældet (nummeret er brugt af #257 del 2) – nyt nummer skal foreslås |
| #262 | Forhåndsvisning og sikkerhedskopi ved import af PMC-ark og Subscriptions + rækkefølge i Data og import. Berøres af #295 | Besluttet. Milestone v1.56.0 er forældet – nyt nummer skal foreslås |
| [#301](https://github.com/KentAtea/cisco-renewals-manager/issues/301) | Cisco IQ: observationer til fornyelse og dækning + Atea Lifecycle & Renewal Readiness (analyse på #95, AFL-I95-22). Kun observationer – ændrer aldrig status, kommentar, booking eller tal. Afhænger af #295, #31 og #134 C7 | Afklaring. Ikke prioriteret (ejerens beslutning 11-11-2026) |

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

**Navn – ændret 23-10-2026 (#73):** mellemleddet hedder nu **Gentegningskladde** (nye numre GK-, eksisterende FK- bevares),
og Navisions nummer på tilbuddet hedder **Navision-kladdenummer**. Den oprindelige beslutning nedenfor er erstattet på dette punkt.

**Navn (ejerens beslutning 22-10-2026, erstattet af #73):** mellemleddet mellem udvalgte linjer og det prissatte tilbud hedder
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
- **Navne:** løst med "fornyelseskurv" (gentegningskladde = Navisions nummer; Kladde = tilbudsstatus). **Erstattet 23-10-2026 (#73):** Gentegningskladde / Navision-kladdenummer.
- **Fravalg ved gem (v1.28.0):** et gemt tilbud skriver "Kunden har fravalgt" på fravalgte linjer. En linje, der tages ud
  af en kurv eller flyttes til en anden kurv, er ikke et fravalg fra kunden og må ikke skrive Fravalgt.
- **Flere tilbud på samme linje (v1.28.0):** giver ⚠ og kræver bekræftelse ved booking. En flytning mellem kurve skal
  ske i én handling, så linjen hverken optræder i begge eller i ingen. Reglen om flere tilbud/versioner ændres ikke generelt.
  Afklaret: en linje må ligge i flere kurve (gul ⚠ med de øvrige kurves numre); flytning fjerner den fra den gamle kurv.
- **"I gang":** afklaret – en kurvlinje er I gang og viser sin kurv. Den afledte kategori skal defineres i `statuses.py`
  (som "I tilbud" i dag) og må ikke overskrive en skrevet status eller gå forud for Fravalgt/Booket.
- **Kundeaccept og booking:** afklaret – én samlet registrering, Tilbud → **Booket**, som Booket-knappen i dag (v1.28.0).
  Ingen særskilt registrering af kundeaccept. Besvarer spørgsmålet i TODO 40.
- **Sagsbegrebet (TODO 39):** forslaget "koncern + udløbsperiode" er ikke valgt som grundlag for kurvene. Etape 2–5
  skal tage højde for fornyelseskurven. Det er endnu ikke besluttet, hvordan opgaver, kontrolpunkter og risici knyttes til
  kurv, linje, tilbud eller en eventuel sag.

## Bemærkninger
- Ifølge #6 skal programmet bagefter prioritere fejlrettelser og færdiggørelse frem for nye funktioner.
- Ufærdige funktioner presses ikke med til uge 44. Kræver omfanget det, melder Claude tidligt tilbage med et forslag til prioritering.
