# TODO – Cisco Renewals Manager

Én samlet, prioriteret opgaveliste. Bygger på de dokumenterede planer og beslutninger (Fornyelsesoverblik-beslutninger,
CX Audit-analysen og den tidligere to-do-liste). Aktuel version: **v1.22.0** (under gennemgang).

- Prioritet: **P1** = næste, **P2** = derefter, **P3** = senere / afventer data.
- **⚠ Uafklaret** = må ikke bygges, før ejeren har afklaret det. Spørgsmålet står ved punktet.
- Arbejdsgang: se `AGENTS.md`. Én opgave = én gren = ét pull request.

## P1 – næste

| # | Opgave | Status / afklaring |
|---|---|---|
| 1 | **v1.20.x (bygget) – tidsvindue; v1.21.0 (bygget, under gennemgang) – følgeændringer:** Fornyelsesoverblikket tæller kun FYRR (udløb næste 12 mdr.) og PYRR (udløbet seneste 12 mdr., ikke booket); udløb længere ude = "Senere", ældre end 12 mdr. = historik (beslutning B13). Derefter skal Min uge, prognose, kvartalsmål, konkurrence, KAM-pakke, EA Finder, Kundekartotek og PMC-assistenten bruge det nye overblik. Licenslinjer tæller med. | Bygget i v1.21.0: Min uge, prognose, kvartalsmål, konkurrence, KAM-pakke (ansvarlig), Kundekartotek og PMC-assistenten bruger overblikket fra en skiftedato (Indstillinger, standard i dag – beslutning 20-10-2026). Kvartalsmål og konkurrence kan nulstilles senere. EA Finder brugte allerede Ciscos data. Teamet skal varsles om, at tal ændrer sig. |
| 2 | **Afprøvning af v1.19.0 på rigtige data:** "Kræver handling" efter anden Cisco-upload, PMC-upload hvor Excel vinder og tom celle ikke overskriver, massestatus med flueben. | Afventer ejerens test lokalt. |
| 3 | **Værdi (B15):** kolonnen hedder "Listepris (PMC)" (SmartNet-listepris, ikke kundens pris). Service-linjer inden for 12 mdr., som ikke er i PMC, får en **anslået** listepris ud fra PMC på samme produkt og serviceniveau, altid markeret "anslået". Licenser: uden beløb. | Besluttet. Beregnes pr. stk. × Ciscos antal og kun med mindst 2 ens PMC-priser; ellers "kan ikke anslås". Valuta bekræftet: **USD** (H-5) – standard fra v1.21.0. PMC-beløbet er listepris for 12 mdr. (kontrolleret på én linje, H-6). |
| 4 | **Minor-linjer (B14):** CCW-R eksporteres med fluebenet "Minor Lines". Minor-linjer vises kun foldet ind under hovedenheden og tæller ikke som egne fornyelser. | Besluttet. Kræver ny eksport med Minor Lines for at kunne testes. |
| 4b | **Fravalgte dyre enheder (B17):** markering på kunden i kundekort og KAM-pakke, når kunden har fravalgt enheder med listepris over **1.000 USD** (grænsen kan ændres under Indstillinger). | Besluttet. Valuta USD er standard fra v1.21.0. |
| 4c | **PYRR og tabte linjer:** bookede og tabte PYRR-linjer (fx "Kunden har fravalgt", "Anden partner") tæller ikke. | Besluttet og bygget i v1.21.0 ("PYRR tabt"). |
| 4e | **"Migrated to EA" i CCW-R:** licenslinjer med dette mærke står stadig som aktive. Afstemningen viste 0 licenser "Under EA". Kontrollér på den nye licensimport, om programmets EA-regel fanger dem. | ⚠ Afventer ny licensimport. |
| 4f | **Ciscos kolonne "In Commercial View"** kan måske erstatte vores egen regel for, hvilke minor-linjer der er relevante. | ⚠ Afventer kontrol på en rigtig eksport. |
| 33 | **v1.23.0 – Én fornyelse ad gangen (besluttet 21-10-2026).** Status og note/kommentar hører til én fornyelse (én periode), ikke til linjen eller subscriptionen for altid. Når Cisco viser en ny, senere periode (Renewal Date for subscriptions, slutdato for service- og licenslinjer), nulstilles status og note automatisk, og linjen kommer frem igen ved næste fornyelse. Den gamle periodes status og note gemmes i historikken på linjen ("2026: Booket – …"); intet slettes. Gælder subscriptions, service-linjer og licenser. | Bygget i v1.23.0 (under gennemgang). Ny periode = Ciscos dato mere end 30 dage senere. PMC-arket: arkets status hører til arkets udløbsdato; samme status ført videre med ny udløbsdato tæller som sidste periode (det sikre valg). Bookede/tabte tidligere perioder tæller fortsat på deres egen dato i Min uge. Afklaret 21-10-2026: status og kommentarer føres ofte over fra det forrige ark (metoden kendes ikke); PMC udfases, når programmet tages i drift. v1.23.1: status og kommentar i PMC vurderes hver for sig. |
| 34 | **Fire overordnede statuskategorier (issue #18, besluttet 21-10-2026 af ejeren og den PMC-ansvarlige kollega).** Ikke behandlet / I gang / Booket / Fravalgt; detaljerede statusser bevares. Navisions Fravalgt → Fravalgt (kilde vises). Subscriptions: Booket/Fravalgt/I gang/tom → Ikke behandlet. Gælder med det samme, også igangværende kvartaler og tidligere perioder; historikken ændres ikke. Booket ≠ bookingomsætning; Fravalgt ≠ tabt omsætning. | Bygget i v1.24.0 (under gennemgang). |
| 35 | **Fravalgte tilbudslinjer i Navision-udtrækket (issue #20, godkendt 21-10-2026 som v1.24.1).** Fravalgte linjer fra Renewal Tilbud eksporteres med præcis "Fravalgt" i kolonne Q; øvrige oplysninger og tilvalgte linjer som hidtil. | Bygget i v1.24.1 (under gennemgang). |
| 36 | **Teamvisninger, flueben pr. funktion og Indstillinger i undersider (issue #6; ejerens beslutninger 20.–21-10-2026).** Testprofil via eksisterende skifter (TESTSIMULERING); teams Renewal/EA/begge; flueben se/rette pr. funktion med teamforvalg; kun administrator: import, indstillinger, brugere; sidste administrator kan ikke fjernes; teamskifter husker valg; EA Min side (EA-tilbud + udsnit af EA Finder); "Hele teamet" må vælges; kun 2 opdigtede testprofiler i testdatabasen. | Bygget i v1.25.0 (under gennemgang). Ikke beskyttet i demoen: visning/søgning, eksport, kvartalsmål – skal være klar før pilot. |
| 37 | **EA-test v1 (issue #32; ejerens godkendelse 21-10-2026):** kundeoverblik, muligheder, opfølgning, opret kunde og EA-Excel-import med forhåndsvisning (kun administrator). Ingen EA-pris-/økonomiberegning, intern konkurrence eller bookingomsætning, før EA-teamet har svaret. Fælles Cisco-/Renewal-data kun til visning for EA. Demodata i separat datasæt. | Bygget i v1.26.0 (under gennemgang). Uafklaret: EA-teamets regler for TF, udløbsvindue (18 mdr. er foreløbigt), Contract Status, afkrydsningsfelter og økonomifelter. |
| 32 | **Subscriptions og service-linjer – samme fornyelse to steder (undersøgt i CCW-R 21-10-2026).** Cisco Cloud/SaaS Subscriptions (Workbench) og CCW-R-kategorien Subscriptions viser de samme subscriptions (samme ID og datoer) – programmet samler dem allerede på Subscription ID. Men under CCW-R **Services** ligger de enheder og licenser, en subscription dækker, med subscriptionens ID som kontraktnummer (fx serviceniveau L0SPT "CN Product Support", ca. 1.200 linjer, og EAEMB "CN Embed Support", ca. 6.600 linjer, som allerede er skjult som EA). De fornyes sammen med subscriptionen. v1.22.0 tæller dem kun én gang i Min uge (som service-linje). | ⚠ Uafklaret: Forslag – service-linjer under en subscription (kontrakt = Sub…/SR…) tæller ikke selv i Fornyelsesoverblikket, men vises som "Følger subscription …" (som EA), og subscriptionen tæller. Kræver ejerens beslutning. |
| 4g | **Ciscos kvartaler (Q1 = aug–okt):** kvartalskort, kvartalsmål og konkurrence følger Ciscos regnskabsår. Konkurrencen viser det kvartal, vi er i, med valg af fokus-kvartaler og "Mangler at booke". | Bygget i v1.21.2. Kvartalsmål er endnu ikke sat (ejeren, 20-10-2026). Konkurrence og kvartalsmål hedder nu "fornyelsespipeline" (efter udløbsdato) – se "To målemetoder" nedenfor. |
| 28 | **Status sat i programmet vinder over PMC-arket** (ejerens ønske 20-10-2026). Linjer rettet i programmet beholder deres status ved nyt PMC-ark; urørte linjer får stadig status fra arket. Foreslået: mærke "Excel: <status>", når arket siger noget andet. Ændrer beslutning B8 og reglen i AGENTS.md ("et udfyldt felt i Excel vinder"). | Bygget i v1.22.0: tabellen `field_overrides`, arkets værdi i `xl_status`/`xl_comment`, mærket 🔒 og "Excel: …", "Følg PMC-arket igen" pr. felt og som massehandling (overblik og PMC-ark). Ophæves aldrig automatisk. AGENTS.md opdateret. |
| 29 | **Søg på mange serie-/instansnumre på én gang:** markér en kolonne i Excel og indsæt i søgefeltet (linjeskift bliver til mellemrum). Del ved mellemrum, linjeskift, komma og semikolon; præcist match (bindestreger/mellemrum ignoreres); blandet serie- og instansnumre; vis "X fundet · Y ikke fundet" og listen over ikke fundne; flueben på alle fundne til massestatus og eksport. I dag stopper søgefeltet ved 120 tegn uden besked. | Bygget i v1.21.3 (Fornyelsesoverblik; Find enhed med flere numre åbner overblikket). Op til 1.000 numre, dubletter fjernes, skjulte linjer findes (med mærke), "kun i Ciscos data" vises for sig. |
| 30 | **Hastighed: søg og ret uden ventetid.** Fejlen "database is locked" opstår, når man gemmer en status lige efter en søgning (søgningen læser hele overblikket for hvert bogstav, og programmet venter kun 5 sek.). Løsning: database i WAL-tilstand (gem mens der læses), direkte opslag på serie-/instansnummer, kun nyeste søgning tæller, længere ventetid og dansk besked som nødløsning. Mål: søgning og gem under 1 sek. med fulde data (~830.000 Cisco-linjer), målt på en testdatabase i samme størrelse. | Bygget i v1.21.3. Målt på 830.000 opdigtede linjer: alt under 1 sek., ingen låsefejl under samtidig søgning og gem (`tests/speed_test.py`). |
| 31 | **Valutakurs i tilbud som i teamets tilbudsark** (almindelige tilbud og EA-tilbud). Teamets ark bruger Danske Banks **WMR-kurs** (WM/Reuters – markedets midtkurs, angivet pr. 100) × 1,02. Besluttet 21-10-2026: **ECB's dagskurs (også en midtkurs) + 2 % tillæg** – giver næsten samme kurs og hentes automatisk. Tillægget kan ændres under Indstillinger. Tilbuddet viser kildekurs, tillæg og brugt kurs hver for sig. **Manuel kurs:** alle må rette den på det tilbud, de laver; den kurs, man skriver, er den **endelige** kurs (der lægges intet tillæg på – undgår dobbelt tillæg); kræver en kort begrundelse og gemmes med hvem/hvornår/hvorfor (historik). | Bygget i v1.22.0: ECB + tillæg (standard 2 %, Indstillinger), kildekurs/tillæg/brugt kurs vises hver for sig, manuel kurs = endelig kurs med begrundelse og historik (almindelige tilbud og EA-tilbud). Serveren afviser dobbelt tillæg. "Hvem" = tilbuddets ansvarlige (der er intet login endnu). |
| 4d | **Datakvalitet:** kort for linjer, der mangler listepris (service), ansvarlig eller slutdato. | Besluttet og bygget i v1.21.0 (gruppen "Datakvalitet"). Licenser tælles som antal (uden beløb) i Min uge, prognose og kvartalsmål. |

## Færre lokale testkørsler ved opdatering med main (ejerens beslutning 26-11-2026)

- Opdateres en åben PR kun med `main` (sammenlægning uden egne kodeændringer, evt. med versionsnote i README), køres hele
  suiten ikke igen lokalt – kun de målrettede tests. GitHub-kørslen ved `klar-til-merge` er den samlede kontrol.
- Baggrund: ved #340 blev samme ændring testet tre gange (målrettet lokalt, hele suiten lokalt ca. 50 min, hele suiten på
  GitHub). Undtagelsen gælder ikke ved konfliktløsning eller egne kodeændringer i samme runde. Ændrer #314's beslutning 1
  for netop dette tilfælde; AGENTS.md "Tests" er opdateret.

## Ciscos listepriser (GPL) – #347 del 1 (v1.65.0 godkendt 26-11-2026, lagt sammen 28-11-2026)

- **Beslutninger:** ejerens beslutninger 1–3 og 7 på #347 (USD uden omregning; indlæses i hver installation for sig; alle med Se på
  Fornyelsesoverblik ser listeprisen, kun administratoren importerer og laver udtræk; listepriser aldrig til kunder; licenser får ingen
  listepris endnu – valg A). Designspec og v1.65.0 godkendt 26-11-2026 (AFL-I347-8), også overskriften "Cisco-prisstigning ·
  varslede prisændringer". Ejerens valg 26-11-2026: kun de SKU'er, programmet bruger, gemmes. Ejerens valg A 27-11-2026 (PR #350, fund 3):
  overskrifter genkendes på indholdet, og prisen skal have samme form som på første fane.
- **Bygget:** PR A #350 (serveren: `gpl.py`, tabellerne `gpl_lists`/`gpl_items`) og PR B #352 (fanen Indstillinger → Prisliste, kolonnen
  "Listepris (GPL, 12 mdr.)"). Lagt sammen 28-11-2026 på ejerens besked ("ja, merge #350 og #352"). Ejerens lokale test af test-ZIP'en med
  Ciscos rigtige fil: bestået (AFL-I347-10).
- **Ikke med:** Service til produkt og serviceforslag på udækkede enheder (K3, K5) – #348. Listepris på licenslinjer. Listeprisen i
  nøgletal, mål, prognoser eller "dyre fravalg".
- **Opfølgning:** testen `hwcalc_291_ui_test` sammenligner filnavnets danske dato med maskinens UTC-dato (fejler mellem midnat dansk tid og
  midnat UTC), og `qs_214_ui_test` er ustabil (også på main) – begge foreslået som egne opgaver.
- **Udgivelse:** ZIP v1.65.0 bygges fra main; udlevering til teamet kræver ejerens særskilte godkendelse.

## Cisco-prisstigning: "Se alle" og Excel-udtræk – #331 (v1.62.3 godkendt 24-11-2026)

- **Beslutninger:** ejerbeslutning 1 (kun administratoren eksporterer; knappen ved den aktive prisfil), 2 (v1.62.3 + "Se alle" på kortet)
  og 3 (fortolkning a–h), alle 24-11-2026 på #331. Kun den aktive prisfil kan eksporteres.
- **Bygget i v1.62.3:** `prisstigning.export_data`/`export_xlsx` (genbruger kortets `_lines`, `_customers`, `_order` og `_pp_map`),
  ruten `/api/prisliste/eksport` (ADMIN_POST) og `order` i kortets svar til "Se alle" (kun `_pub`-felter).
- **Bemærk:** Om udtrækkets "berørte linjer" = fanen Enheder (hovedlinjer, hvis egen pris ændres). Kortets "berørte linjer" tæller også en
  hovedlinje, hvor kun en minor-linje ændres – derfor kan kortets tal være lidt større (fortolkning b).
- **Version:** v1.62.3 godkendt af ejeren 24-11-2026. Merge, udgivelse og ZIP kræver ejerens særskilte godkendelse.

## Cisco-prisstigning på Min uge – #329 (v1.62.2 godkendt 24-11-2026)

- **Krav:** issuet #329 og den samlede spec i AFL-I329-3. Ejerens beslutninger 24-11-2026: ingen beløb (kun antal og %), fire
  sorteringer, prisfilens opbygning (B0), grundlaget (B3), version v1.62.2, én samlet PR og designet (B5). B1 (løbetid) og B2
  (valuta) udgik, fordi ingen beløb vises.
- **Bygget i v1.62.2:** `prisstigning.py` (prisliste, forhåndsvisning, gem, beregning), kortet `pricerise` på Min uge og vinduet
  "Grundlaget for <kunde>" (`/api/home/prisstigning`). Importen kun for administrator (`/api/prisliste/kontrol|gem`).
- **Review AFL-330-2 (rettet):** den vægtede procent = samlet stigning ÷ samlet basis over ALLE kundens vurderede linjer i
  grundlaget (også uændrede priser). En berørt enhed = en hovedlinje, hvis egen pris ændres; minor-linjer tæller kun i stigningen.
  Minor-linjer kobles til hovedlinjen uanset egen slutdato (kun sikker kobling). Dubletter fjernes efter statusafgrænsningen.
  Importen læser kun fanen Services og gemmer priserne uden afrunding.
- **Version:** v1.62.2 godkendt af ejeren 24-11-2026. Merge, udgivelse og ZIP kræver ejerens særskilte godkendelse.

## Se linjerne, før en Cisco-konto placeres – #324 (v1.62.1 godkendt 16-11-2026)

- **Besluttet 16-11-2026 (krav 1–6):** forslaget, vinduet "Placér på …" og listen Uden debitor viser de linjer, der får
  debitoren (instans, serienummer, produkt, slutdato; højst 20 + "og n mere"), grundlaget "x af y linjer" og de andre
  debitorer med antal. "Vis de n linjer i Fornyelsesoverblikket" afgrænser på Cisco-kontoens ID. Design ikke nødvendig.
- **Bygget i v1.62.1:** kun visning (`kundekort._acc_lines`/`_acc_basis`, kolonnefilteret `account` i `renewal.CF_EXPR`).
  Reglerne for forslag og placering er uændrede.
- **Version:** v1.62.1 godkendt af ejeren 16-11-2026. Merge, udgivelse og ZIP kræver ejerens særskilte godkendelse.
- **Anbefaling indtil udgivelse (ejeren):** teamet bruger ikke "Placér"-forslagene.

## Hovedkontrakt pr. linje og forslag til Navision-kladden – #295 afsnit B (v1.62.0 godkendt 13-11-2026)

- **Besluttet 10-11-2026 (krav 13 og 15–17):** QS-filens hovedkontrakt vises pr. linje, kundekortet opdeler debitorens linjer
  pr. hovedkontrakt, og kladde og tilbud foreslår debitorens nyeste hovedkontrakt – også når linjerne ligger på en ældre.
- **Afklaret (ejerens ja 12-11-2026):** "Åben" = Ændringsstatus "Åben". Udløbsdatoen kan være forskellig på linjer med samme
  hovedkontrakt og bruges kun som oplysning. Nyeste = seneste startdato, ved samme startdato det højeste nummer.
- **Besluttet 14-11-2026 (AFL-I295-16):** en spærret debitor får forslaget med en tydelig advarsel. Intet blokeres, og
  debitoren flyttes ikke (krav 11).
- **Aftalt i testplanen (AFL-I295-15):** modstridende startdato, Faktureres til eller Ændringsstatus for samme kontrakt bruges
  ikke. En tom celle sletter ikke en gemt hovedkontrakt.
- **Bygget i v1.62.0:** B1 hovedkontrakten (PR #319: fem nye felter på QS-linjerne, `qs-groups-9`, regelversion `v21`) og B2
  forslaget (PR #320: kun visning, intet gemmes, Navision-udtrækket uændret). Kendt begrænsning (reserveløsningen): kun
  hovedkontrakter med mindst én QS-linje kan blive "nyeste".
- **Version:** v1.62.0 og udviklingsstart B1 → B2 godkendt af ejeren 13-11-2026 (AFL-I295-14). Merge af versions-PR'en,
  udgivelse og ZIP kræver ejerens særskilte godkendelse.

## Takeover-muligheder – #261 (ejerens beslutning 5 på #255, design og v1.61.0 godkendt 12-11-2026)

- **Besluttet:** en række med Ciscos "Potential Takeover" = Yes er en takeover-mulighed. Den tæller ikke, kan findes ved søgning
  og under Kategori "Takeover-muligheder", og rækkens skjulte kundenummer bruges aldrig til kobling.
- **Project Managers afgørelse af designspec afsnit 11 (12-11-2026):** takeover-rækker tæller heller ikke ved automatisk placering
  af aftaler (E4) eller i kundekortets "Linjer". Testplanen i afsnit 11.3 er en del af krav 7.
- **Bygget i v1.61.0:** PR A serveren (PR #312) og PR B brugerfladen (PR #317), regelversion `v20`. Gemte placeringer, regler og
  tildelinger på en konto kun med takeover-linjer slettes ikke, men er uden virkning og mærket.
- **Version:** v1.61.0, godkendt af ejeren 12-11-2026 kl. 10:28. Merge af versions-PR'en, udgivelse og ZIP kræver ejerens
  særskilte godkendelse.

## Navisions nye kolonner i QS-filen – #295 (ejerens svar og godkendelse 12-11-2026, v1.59.3)

- **Fundet (AFL-I295-10/-11):** Navision-holdets QS-fil har 7 nye kolonner med `SP_`-navne. `SP_KoncernRelation` og `SP_Spærret`
  blev ikke læst (programmet kendte kun navnene uden `SP_`), så kundekortet viste ingen Navision-forslag.
- **Besluttet (ejerens svar 12-11-2026):** Spærret har værdierne Alle, Nej og N/A. "Nej", tom og "N/A" = ikke spærret; alt andet
  = spærret. KoncernRelation = debitornummeret på relationen (ellers tom). Datoerne står som Excel-datoer. Ændringsstatus har
  "Åben" og andre værdier.
- **Bygget sådan (v1.59.3):** begge navne genkendes (`qs.ALT_HEADERS`; det gamle navn vinder, hvis begge står i filen), Spærret
  læses med `kundekort.blocked_value`, `qs.CALC` = `qs-groups-8`. Version v1.59.3 godkendt af ejeren 12-11-2026 kl. 11:21; lægges sammen efter v1.59.2 (#308, PR #310).
- **Afsnit B:** placeret i v1.62.0 og bygget – se afsnittet "Hovedkontrakt pr. linje og forslag til Navision-kladden" ovenfor.
  Spørgsmålet om spærret debitor er besluttet 14-11-2026. Punkt 20 (Service An.) er stadig åbent og blokerer ikke.

## CCW-R-forhåndsvisningen låser ikke databasen – #292 (ejerens godkendelse 11-11-2026, v1.59.1)

- **Besluttet (de 5 acceptkriterier):** kort lås under forhåndsvisningen, kun én forhåndsvisning ad gangen med en dansk besked,
  en opgivet forhåndsvisning stopper på serveren, "database is locked" vises aldrig rå, og testene (to samtidige, gem af status
  imens, stor fil).
- **Bygget sådan (v1.59.1):** mellemlageret skrives i bidder à 2.000 rækker (én kort skrivning pr. bid) og ryddes i bidder;
  en ny forhåndsvisning afvises (409), mens browseren bag den igangværende venter – er den browser væk, stopper den gamle, og den
  nye venter højst 20 sekunder; serveren ser, at browseren har opgivet, ved at forbindelsen er lukket; en låst database giver
  en dansk besked (503).
- **Ikke med (hører til #29):** den generelle importlås, "Ændret af en anden" og selve importen (Bekræft), som stadig er én
  lang skrivning ved en stor fil. Heller ikke aktivitetslog (#287) og kvitteringstekst (#294).
- **Til #29:** en efterladt forhåndsvisning (hverken bekræftet eller annulleret) fjernes stadig i én skrivning, når den næste
  starter (ca. 3 sek. ved 800.000 rækker). I bidder kræver det, at Bekræft og forhåndsvisning ikke kan køre samtidig (importlåsen).
- **Ikke bygget:** en knap "Annullér" mens filen læses (kræver design først). Annullering sker ved at lukke fanen eller vælge en ny fil.

## Ciscos egen kobling til en ny instans – #257 del 2 (ejerens beslutning 3 på #253 og svaret 09-11-2026)

- **Beslutninger:** beslutning 3 (#253 issuecomment-6672009867), AFL-I253-6 afsnit 1–3, svaret på afsnit 7 (#257
  issuecomment-6745480035: Booket (Cisco) · ny instans), designspec del 2 (issuecomment-6745997077) og godkendelsen inkl.
  afsnit 8 (issuecomment-6746685022: Servicetilstand følger #207 uændret). Udviklingsstart 09-11-2026 (issuecomment-6748994629).
- **Bygget:** `renewal._renewed_pairs` (kaldt af `_next_pairs` efter del 1): automatisk kun når alt passer – begge instanser har
  netop én række, ingen anden række peger på samme gamle/nye, felterne modsiger ikke hinanden, samme kontrakt, samme End Customer
  ID og navn, ingen takeover-række, og den nye starter dagen efter. SIGNED → `cisco_next` 'start|slut||instans'
  (`renewal.cisco_next_instance`); ikke SIGNED → et "superseded"-par. Periodeskift under den gamle instans (`renewal._link_shift`:
  Booket (Cisco) med meta `renewed_to`, eller linjens egen status/kommentar for den gamle periode). Den nye linje får `cisco_from`,
  når koblingen er dokumenteret (`renewal._cisco_links`) og den gamle instans ikke selv er en linje; PMC-rækken følger via Ciscos
  kobling (`in_pmc='renewed'`) forud for serienummeret. Søgning: `next_n` og søgeteksten. Linjeoplysninger:
  `/api/renewal/cisco-link`. Datakontrol bruger parringen uden del 2 (`_pair_periods(..., links=False)`).
- **Maskeret kunde-ID:** der findes endnu ingen regel for at genkende et maskeret ID (#261). Del 2 kræver derfor samme End Customer
  ID **og** navn, udfyldt kontrakt og SIGNED, og afviser rækker med "Potential Takeover" = Yes. Takeover-rækker (uden kontrakt og
  status) kan dermed ikke kobles.
- **Review AFL-293-2 (rettet):** opgradering (regelversion v16 + skemakontrol), dokumenteret kobling bevares uanset hvordan den
  gamle periode endte, den gamle EXPIRED-række vises ikke igen, Servicetilstand følger PMC-rækken via Ciscos kobling, og
  konkurrerende henvisninger forhindrer koblingen.
- **Review AFL-293-4 (rettet):** den gamle linje fjernes kun, når periodeskiftet er gennemført efter periodereglen. Ved ændret
  slutdato gemmes intet, og den gamle linje bliver stående med status, kommentar og PMC-række (ingen ny perioderegel).
- **Ikke bygget:** forslag med bekræftelse, afvisning og fortryd (del 3), forsvundne linjer (#260) og delt ident (se nedenfor).

## Booket (Cisco) på ny kontrakt, sikkert periodeskift og genskabelse – #257 del 1 PR B (ejerens beslutning 2 på #255)

- **Beslutninger:** beslutning 2 på #255 (05–06-11-2026); kun entydig parring (#257 issuecomment-6735021221); ny værdi bliver
  stående ved genskabelse (issuecomment-6735042112); testkrav AFL-I257-5 (genimport af identisk fil, co-term < 12 mdr.).
- **Bygget:** `renewal._new_contract_pairs` (kaldt af `_next_pairs`): én aktuel linje, ellers samme serviceniveau, ellers intet;
  flere rækker mod samme linje = intet. `cisco_next` = 'start|slut|kontrakt' ved ny kontrakt (`renewal.cisco_next_contract`).
  `renewal._old_period_present` (krav 2) i både PMC- og egen-rettelse-sporet. `renewal._restore_plan`/`_restore_write` (krav 3)
  med hændelsen `period_restored`; kun når fejlens årsag findes (en anden, ikke-parret række med senere periode, eller en nu
  parret SIGNED-række på ny kontrakt). Datakontrol bruger samme parring (med serviceniveau).
- **Delt ident (undersøgt efter AFL-I257-4):** `history.ident` = instansnummeret, så to samtidige kontrakter på samme instans deler
  `renewal_edits` og `period_history`. Parringen bruger ikke ident (kontrakt, instans, serviceniveau). Periodeskiftet tjekker nu
  den anden rækkes periode (krav 2), og genskabelsen kræver netop én linje med periodens dato. Tilbage står: uden PMC-række deler
  to samtidige kontrakter én egen rettelse (status/kommentar) – en rettelse på den ene vises også på den anden, når periodernes
  datoer ligger inden for 30 dage. Det er uændret fra før #257 og kræver en ny regel (nøgle pr. linje) – ikke bygget.

## Kobling af PMC-/QS-rækker på instans + serviceniveau (+ slutdato) – #257 del 1 (ejerens beslutning 08-11-2026)

- **Beslutning 08-11-2026 (issuecomment-6726693411):** en PMC-/QS-række kobles til den Cisco-linje med samme instansnummer og
  serviceniveau; er der flere, bruges slutdatoen; stadig flere eller ingen = usikker (som i dag) – intet gættes. Uden serviceniveau
  gælder den hidtidige regel. #207 og #252 uændret. **09-11-2026:** reglen ligger i #257 del 1 (v1.55.3, PR A).
- **Bygget (PR A):** reglen står kun i `level_link.pick` og bruges af `renewal._pmc_binding` (PMC-koblingen og Servicetilstand pr.
  linje via `navstate.lookup_line`) og `qs.classify` (QS-matchet peger på Cisco-linjens `line_key`). En SIGNED-række, der lægges på
  en anden linje (#204, `renewal._next_pairs`), kan ikke få PMC-rækken. Regelversion `v15`, `qs.CALC` = `qs-groups-6`.
- **Tolkning af "usikker (som i dag)":** giver reglen intet entydigt valg, bruges præcis den hidtidige regel – PMC-rækken følger
  instansnummeret til de linjer, der ikke har fået en koblet række (Datakontrol 3 viser det), og QS er matchet ved én Cisco-linje og
  "Kræver afklaring" ved flere. Dermed mister ingen linje en kobling, den har i dag.
- **Ikke ændret (instansniveau som før):** `navstate.lookup` i Find enhed, KAM-pakken, EA Finder og QS' sammenligning af
  Servicetilstand; `qs.line_info`/`qs.kam_map` slår stadig op på ident.

## Do Not Renew: EA-migrerede, SBP og L0SPT tæller ikke som fornyelser – #258 (ejerens beslutning 4 på #255 og 08-11-2026)

- **Beslutning 4 (05–06-11-2026):** linjer, som Cisco har markeret "Do Not Renew" i "Reason for ineligibility", fordi de er flyttet
  til en EA (fx CXEA-TOV) eller fornyes via en subscription (SBP, "brug Subscription ID Sub…"), tæller ikke længere i grundlaget,
  men kan stadig findes ved søgning. **Tillæg 08-11-2026:** L0SPT-rækker med Related Subscription ID behandles som SBP; den
  klassiske kontrakt på samme enhed tæller som før; L0SPT uden Related Subscription ID er uændret.
- **Design:** AFL-I258-2 godkendt 08-11-2026 inkl. "Vis aftalen" (kun med adgang til Subscriptions).
- **Bygget i v1.55.3:** reglen pr. linje i `recon.classify` (`recon.inelig_kind`, `recon.via_sub`; nye regel `viasub` uden for
  `period_status.LINE_RULES` og `recon.COUNTS`), Sub-ID'erne i `renewal_rows.via_sub`, regelversion `v14`. Kun Ciscos tekst – "Do
  Not Renew" alene, "SBP" uden "Do Not Renew" og "Migrated to EA" uden "Do Not Renew" genkendes ikke.
- **Ikke afklaret (forelagt i PR'en):** en SBP-/L0SPT-linje tæller ikke, også når den nævnte aftale ikke findes i de importerede
  Subscriptions-data. Mærkerne står i kolonnerne Mærker og Statuskategori, som ikke er standardkolonner (#158).
- **Version:** v1.55.3, udviklingsstart godkendt af ejeren 09-11-2026 (AFL-I258-3). Merge, ZIP og udgivelse kræver ejerens
  særskilte godkendelse.

## QS-filen: Architecture-opdelinger med samme Architecture flere gange – #253 (ejerens beslutning 08-11-2026)

- **Baggrund:** i en rigtig QS-fil blev ingen opdelinger lagt sammen. 198 grupper fordelte én enhed, men samme Architecture stod
  to gange (og i nogle PYRR-grupper var OTRR Adjusted Renewed forskellig, afrundet pr. række). 19 grupper var rigtige dubletter.
- **Beslutning (ændrer R2.2):** en gruppe er en Architecture-opdeling, også når samme Architecture står flere gange. OTRR
  Adjusted Renewed må være forskellig; den lægges ikke sammen og står kun på delrækkerne. Alt andet er uændret: et andet felt
  forskelligt = konflikt, tom Architecture/ulæseligt tal = konflikt, og R3 gælder (Quantity = 1 er ingen kontrol).
- **Bygget i v1.55.2:** `qs.SPLIT_VARY`/`qs.SPLIT_KEEP`, delrækkernes OTRR i `qs_line_parts.otrr_adjusted` (kun tilføjelse),
  beregningsmarkøren `qs-groups-5`. Genimport af samme fil tager de tidligere konfliktgrupper med (R5).
- **Version:** v1.55.2, godkendt af ejeren 08-11-2026 (#255). Merge, ZIP og udgivelse kræver ejerens særskilte godkendelse.

## "Ingen svar fra kunden" tæller som Fravalgt – #234 (ejerens beslutning 03-11-2026)

- **Beslutning:** "Ingen svar fra kunden" flyttes fra I gang til Fravalgt i den fælles statusdefinition (`statuses.py`). Erstatter
  mappingen for netop denne status i #18. Statusteksten, kommentarer og historik bevares; kun kategorien er ændret.
- **Virkning:** gælder straks for eksisterende linjer og tidligere perioder. Linjerne tæller som Fravalgt og færdigbehandlet, bliver
  i grundlaget (formlen er uændret) og vinder over Booket (Cisco) (#204). Overblikket bygges om én gang (regelversion v13).
- **Følger af den fælles definition:** statussen står nu også blandt fravalgsårsagerne (sidst i listen), og et tilbud kan ikke bookes
  for en tilvalgt linje med denne status, før status er rettet – som for de andre Fravalgt-statusser.
- **Udviklingsstart:** godkendt af ejeren 08-11-2026. Version v1.55.1 (ejerens ja 04-11 og 07-11-2026).

## Slutkundevalg ved CCW-R-tilbudsimport – #272 (ejerens beslutning 06-11-2026)

- **Fejlen:** en CCW-R-tilbudsfil med linjer for flere selskaber i samme koncern (samme End Customer GU, flere End Customer
  Name) gav kun linjerne for ét navn i tilbuddet. Det korteste navn stod øverst i listen og lignede hele kunden. Ikke en fejl i
  Atea Premium.
- **Beslutning (kl. 13:51):** valget "Alle slutkunder i koncernen <GU> (N linjer)", når alle linjer har samme GU, og antal linjer
  ved hvert navn. Mangler GU, eller er der flere GU'er, gælder reglen fra v1.11.7 (én slutkunde pr. tilbud) uændret.
- **Ikke med:** tilbud fra gentegningskladde (eget slutkundevalg), Navision-debitor pr. tilbud (#76).
- **Version:** særskilt versions-PR; placeringen afgøres af ejeren.

## Subscriptions: kolonnevalg, Fornyelse-dato og udfoldede detaljer – #161 (ejerens beslutninger 28-10-2026)
- **Besluttet:** de 11 standardkolonner som teamets ark; kolonnevalget gemmes pr. medarbejderprofil som #158 (visning `subs`,
  nøgle `cols.subs`). Dette udvider #158-reglen til Subscriptions og erstatter den tidligere browserlagring (`crm_cols_subs`)
  for denne skærm. Design C · Kompakt arbejdsfelt til detaljer under rækken.
- **Årsag til tallet i Fornyelse:** Excel-datoceller (tal med datoformat) blev læst som rå tal; kun tekstdatoer kunne læses.
  Nu læses hver celle for sig (celletype og talformat), og et rent tal i en datokolonne (1970–2100) læses som Excel-dato.
  Arkets datosystem (1900 eller 1904) gælder for begge slags celler (review AFL-162-2). CSV og allerede gemte tal bruger 1900.
- **Teknisk valg (eksisterende data):** gemte serietal i `sub_rows`, `sub_lines` og `sub_sheet_rows` omskrives én gang ved
  opstart. Var perioden (`status_period`) sat ud fra slutdatoen, fordi Renewal Date ikke kunne læses, flyttes den til den læste
  dato – samme fornyelse, ingen historikpost, status og kommentar bevares. Kan ændres, hvis ejeren ønsker det.
- **Teknisk valg (detaljer):** en aftale, der efter en ændring ikke længere passer til filtrene, bliver stående med sine
  detaljer, indtil de lukkes (så ikke-gemt tekst ikke forsvinder). Valgte ekstra kolonner: Automatisk fornyelse, Frist for
  ændring/opsigelse og Kilder.
- **Version:** testpakke v1.39.8 (versions-PR #163, også med #158) blev ikke lagt sammen; indholdet udgives samlet med v1.39.9.
- **Ikke med:** ændringer af Fornyelsesoverblikket; andre importer (fx CCW-R, EA) end Subscriptions-filen.

- **Besluttet:** de 13 standardkolonner (Kunde, Produkt, Serienummer, Instansnummer, Service, Startdato, Slutdato, Ansvarlig, KAM,
  Status på kunden, Tilbudsbehandling, Kommentar, Tilbudsnr.); andre kolonner som tilvalg; valget gemmes pr. medarbejderprofil
  på serveren. Kun denne skærm. "Varelinjer" dækkes af Produkt (ingen ekstra kolonne). Ingen nye eksportkrav.
- **Teknisk valg:** fast er kun markeringsfeltet og Kunde (rækkens navn og ＋ for minor-linjer). Valget gemmes i `user_prefs`
  (som teamvalget) og logges ikke i aktivitetsloggen – det er en visningsindstilling, ikke forretningsdata. Et gammelt
  browservalg ignoreres (det kan ikke sikkert knyttes til en profil). Tilbudsbehandling står ikke længere også i cellen
  "Status på kunden". Kan ændres, hvis ejeren ønsker det.
- **Version:** v1.39.7 (bestilt af ejeren 28-10-2026, versions-PR #160 ikke lagt sammen); indholdet udgives samlet med v1.39.9.
- **Ikke med:** kolonnevalg på andre skærme (Subscriptions: se #161 ovenfor; fem kildevisninger: #165, v1.39.9).

## Tilbud fra gentegningskladde – #75 (v1.38.0)

- PR A (bygget 25-10-2026): booking med NEW efter ejerens beslutning 25-10-2026 – rent NEW-tilbud kan bookes og er ikke
  "alle fravalgt"; NEW får aldrig status/lås i overblikket; en booking uden fornyelseslinjer annulleres på tilbuddet.
- PR B (bygget 25-10-2026): Opret tilbud fra gentegningskladde efter designnoten (#75 6396336757) og ejerens afklaring
  25-10-2026 (#75 6399355492): ingen overgangsløsning for sammenholdninger fra før v1.38.0 – sammenhold igen.
- PR C (bygget 25-10-2026, krav 8): tilbud oprettet direkte fra CCW-R vises på kladden, når de entydigt har de samme linjer
  (instans/serie, aldrig kundenavn). Kun aflæsning – intet gemmes, tilbuddet ændres ikke. Visning på tilbudsskærmen er ikke med (mulig opfølgning).

## Tilbudslisten: sortering, filtre og kolonnevalg – #187 (v1.43.0, ejerens beslutninger 31-10-2026)

- Kolonner: alle kan skjules; standard = de nuværende i nuværende rækkefølge undtagen Rabat % (skjult). Nye felter kommer i
  listen, slået fra. Kolonnevalget gemmes pr. profil og gælder alle tilbud; filter og sortering kun mens tilbuddet er åbent.
- Sortering på alle viste kolonner; samme kolonnefiltre som de andre lister (vælg værdier / indeholder). "Fra–til" er ikke med.
- "Markér alle" og massehandlinger rammer kun viste linjer; "X linjer skjult af filter" og advarsel ved skjulte valgte linjer.
- Designspec (6542981705) godkendt med begge anbefalinger: "Rabat <r> %"-mærke i DG-feltet, når Rabat % er skjult, og
  servicetype/linjestatus erstattes af kolonnefiltre. Valget af linjer bevares ved filterskift.
- Version v1.43.0 samlet med #186 (efter v1.42.0, #54). Udviklingsstart 31-10-2026. Merge, release og udlevering kræver
  ejerens særskilte godkendelse.

## Hele programmet i stil B – #190 (v1.41.0, ejerens beslutninger 30–31-10-2026)

- Designspec (6529747852) og tillæg 1 (Atea | Cisco-logo øverst i menuen, placering A) godkendt 30-10-2026.
- Standardknappen er hvid; kun primære handlinger er grønne. Menuens undertekster bliver værktøjstip og sidens undertitel.
- Version v1.41.0 godkendt 30-10-2026. Udviklingsstart 31-10-2026. Bygget i to PR'er: PR #193 (ramme og byggeklodser, lagt
  sammen) og PR B (tilbudssiderne og Indstillinger + versionsnummer).
- Hjælp (?) i toplinjen er en kort vejledning, der kun bruger den eksisterende navigation (ejerens beslutning 31-10-2026).
- TESTVERSION-beskeden står nu kun øverst på tilbudssiderne (designspec afsnit 3), med samme tekst.
- Ikke med: flytbare og skjulbare kort på Min side (#186). Merge, release og udlevering kræver ejerens særskilte godkendelse.

## Lokal login – #183 (v1.40.0, ejerens beslutninger 30-10-2026)

- Login med initialer og adgangskode før al adgang. Første konto = administrator (ingen standardadgangskode).
- Mindst 15 tegn (højst 128). Udløb efter 1 time uden brug (advarsel 2 min. før) og højst efter 8 timer.
- Startkode fra administratoren gælder i 7 dage. Ny startkode kræver administratorens egen kode.
- "Se som …" kun for administrator og kun visning, med "Tilbage til mig". Eksport er tilladt (bekræftet 30-10-2026).
- Design B (delt skærm med mørk Atea-flade) med Cisco-logo på login-siderne.
- Version v1.40.0 (rækkefølgen v1.40.0 login → v1.41.0 stil B (#190) → v1.42.0 EA-sletning (#54)).
- Ikke med: kryptering af databasen, "Se" på den enkelte funktion i lister og søgninger (#27), Entra ID (#31).
- Merge, release og udlevering kræver ejerens særskilte godkendelse.

## Udgivelse v1.55.1 – #234, #265, #270 og #272 (08-11-2026)

- Indhold: #234 ("Ingen svar fra kunden" = Fravalgt), #265 (KAM-pakkens valuta), #270 (Kundematch med "Alle") og #272
  (slutkundevalg ved CCW-R-tilbudsimport). Versionsplacering: #234, #265 og #270 godkendt 04-11-2026 og omnummereret
  v1.54.0 → v1.55.1 07-11-2026 (#255). 08-11-2026: "Ja til #272 og #265 i v1.55.1, og ja til start af #234" (#272) og
  udviklingsstart for #270.
- Lagt sammen efter ejerens udtrykkelige godkendelse: #272 med PR #273 (merge-commit `e5e7c41`), #234 med PR #279 (`9c4df02`),
  #265 med PR #280 (`e2661f4`) og #270 med PR #281 (`0ccca8e`, ejerens godkendelse 08-11-2026 kl. 16:52).
- Ejerens besked 08-11-2026 kl. 16:55: "Opret 1.55.1 nu" – versions-PR'en er godkendt til klargøring.
- Godkendelserne omfatter ikke merge af versions-PR'en, ZIP, udgivelse, udlevering til teamet eller installation.

## Udgivelse v1.55.0 – #253 + #254 QS-grupper og #259 Kundekortets navn (07-11-2026)

- Ejerens beslutninger 05- og 06-11-2026: reglerne R1–R7 for QS-grupper, designspec (inkl. afsnit 8 og 9) og placering af
  #253 + #254 i v1.55.0. Beslutning 8 (06-11-2026): Look-Up Customer Name er kundekortets visningsnavn (#259).
- #253 + #254 er lagt sammen med PR #268 (merge-commit `8e62ccd`) og PR #276 (merge-commit `3af8b11`). #259 er lagt sammen med
  PR #277 (merge-commit `ef8760b`) efter ejerens udtrykkelige godkendelse 07-11-2026.
- Ejerens beslutning 07-11-2026 kl. 17.27 (#255): v1.55.0 = #253 + #254 + #259 nu, uden #257 og #258. Det tidligere v1.54.0
  (#234, #265, #270) bliver v1.55.1, og #257 del 1 + #258 bliver v1.55.2. Milestonen v1.54.0 bruges ikke længere.
  Versions-PR'en er godkendt til klargøring.
- PR #273 (#272) har ingen versionsplacering og kommer ikke med i v1.55.0.
- Godkendelserne omfatter ikke merge af versions-PR'en, ZIP, udgivelse, udlevering til teamet eller installation.

## Udgivelse v1.53.1 – #252 Tommarkører og #256 Små rettelser (06-11-2026)

- Ejerens beslutning 06-11-2026 kl. 00:35 (#255): v1.53.1 = #252 + #256, og udviklingsstarten er godkendt.
- #252 er lagt sammen med PR #263 (merge-commit `4aea2d7`). #256 er lagt sammen med PR #264 (merge-commit `89f1f93`) efter
  ejerens godkendelse kl. 09:42.
- Ejerens beslutning kl. 09:43 (#256): versionsnummeret v1.53.1 sættes i en særskilt versions-PR, når PR #251 (v1.53.0) er lagt
  sammen. Samtidig ja til to nye sager: KAM-pakkens "PMC-værdi" med valuta (#265) og færre testkørsler på GitHub (#266).
- Ejerens beslutning kl. 11:54 (PR #251): versions-PR'en for v1.53.1 testes og reviewes før ejerens næste merge-beslutning.
- Ejerens beslutning kl. 12:21: Kundematch-fejlen med "Alle" + Opdatér (#270 – "Til senere" under v1.53.0) placeres i v1.54.0
  med lav prioritet. Udviklingsstart er ikke godkendt.
- Godkendelserne omfatter ikke merge af versions-PR'en, udlevering af ZIP'en til teamet eller installation.

## Udgivelse v1.53.0 – #235 Flere serviceansvarlige og #244 Uden serviceansvarlig (05-11-2026)

- Ejerens beslutning 04-11-2026: #235 og #244 samles i v1.53.0 som to separate sager med egne krav og tests.
- #244 er lagt sammen med PR #250 (merge-commit `43076d2`). #235 er lagt sammen med PR #249 (merge-commit `546f192`) efter
  ejerens udtrykkelige merge-godkendelse 05-11-2026 og rent genreview AFL-249-8.
- Ejeren bestilte 05-11-2026 versions-PR og ZIP for v1.53.0 fra den aktuelle main: kun versionsnummer og versionsnoter.
- Godkendelsen omfatter ikke merge af versions-PR'en, udlevering af ZIP'en til teamet eller installation.
- Til senere: Kundematch har samme "Alle" + Opdatér-svaghed, som blev rettet i kassen Flere serviceansvarlige (review PR #249).

## Udgivelse v1.52.0 – #229 Ret serviceansvarlig (04-11-2026)

- #229 er lagt sammen i main med PR #247 (merge-commit `1154e03`) efter ejerens merge-godkendelse 04-11-2026 (AFL-247-5) og
  review AFL-247-4.
- Ejeren bestilte 04-11-2026 versions-PR og ZIP for v1.52.0 fra den aktuelle main: kun versionsnummer og versionsnoter.
- Godkendelsen omfatter ikke merge af versions-PR'en, udlevering af ZIP'en til teamet eller installation.

## Udgivelse v1.51.1 – #228 og #241 samlet (04-11-2026)

- v1.51.0 = #228 Ansvarlig på tværs af Cisco-konti (PR #240) og v1.51.1 = #241 Kundeklik fra Min uge (PR #243). Begge er
  lagt sammen i main med ejerens godkendelse 04-11-2026.
- Ejeren besluttede 04-11-2026 én samlet versions-PR: versionsnummer v1.51.1 med begge versionsnoter, så teamet kun skal
  opdatere én gang. Begge versionsnumre bevares i versionshistorikken.
- Godkendelsen omfatter ikke merge af versions-PR'en, bygning og udlevering af ZIP eller installation.

## Udgivelse v1.50.0 – #230 Kundematch (04-11-2026)

- Ejeren godkendte 03-11-2026 krav (beslutning 1–4), versionsplan v1.50.0, designspec og udviklingsstart.
- Funktionen er lagt sammen i main med PR #237. v1.49.0 (PR #233) er lagt sammen i main uden Kundematch i pakken.
- Ejeren bestilte 04-11-2026 versions-PR'en for v1.50.0 fra den aktuelle main: kun versionsnummer og versionsnoter.
- Godkendelsen omfatter ikke merge af versions-PR'en, bygning og udlevering af ZIP eller installation.
- Versions-PR'en er lagt sammen (PR #238, `6dce09a`). Testpakken er bygget 04-11-2026 fra `6dce09a`
  (`Cisco_Renewals_Manager_v1.50.0.zip`, SHA-256 `9a377e4bdcab45845a2f9404d9a96d8996725540bc739e40aff5c44150d04436`).
  Indhold og opdatering fra v1.49.0 er kontrolleret (issue #230, issuecomment-6630406209).
- **Ejerens beslutning 04-11-2026:** v1.50.0 udleveres til teamet som netop denne testpakke (samme SHA-256). Pakken bygges
  ikke igen. Ejeren giver selv pakken videre til teamet; teamet opdaterer via Indstillinger → Opdatér programmet.

## Udgivelse v1.49.0 – #227 Snart fredag (03-11-2026)

- Ejeren godkendte 03-11-2026 design, de 24 acceptkriterier, v1.49.0 som selvstændig version efter v1.48.0 og udviklingsstart.
- Funktionen er lagt sammen i main med PR #232 (review AFL-232-2, -6 og -9 rettet).
- Versionsklargøring og testpakke bestilt 03-11-2026 (AFL-I227-10). v1.48.0-indholdet er uændret.
- Godkendelsen omfatter ikke merge af versions-PR'en, udlevering til teamet eller installation.
- **Ejerens beslutning 04-11-2026:** v1.49.0 udleveres som den allerede godkendte testpakke, bygget fra `240bc94`
  (`Cisco_Renewals_Manager_v1.49.0.zip`, SHA-256 `3f86c72445258d9407ee4ad53fdc5f9f9e2f02614c57ab442f7e6e94fe1350b6`). Den
  indeholder kun Snart fredag. Pakken bygges ikke igen fra main, fordi main nu også indeholder Kundematch (#230, PR #237).
  Kundematch udgives som v1.50.0 med sin egen versions-PR. PR #233 lægges sammen, så versionsnummer og noter står rigtigt
  i main; merge kræver fortsat ejerens særskilte godkendelse.

## Udgivelse v1.48.0 – #222 del 1–4 (03-11-2026)

- Ejeren godkendte 02-11-2026 v1.48.0 = #222 del 1–4 som fire PR'er (PR #223, #224, #225 og #226 – alle lagt sammen).
- Ejeren godkendte 03-11-2026 versionsklargøring og én testpakke til egen afprøvning.
- Kurven "Fremdrift gennem kvartalet" (E2) er ikke med. Ugentlige målinger til kurven er godkendt 03-11-2026, men bygges separat; #222 forbliver åben.
- Godkendelsen omfatter ikke merge af versions-PR'en, udlevering til teamet eller installation.

## Udgivelse v1.44.2 – #210 (01-11-2026)

- Ejeren godkendte 01-11-2026 version v1.44.2 og én samlet testpakke til egen afprøvning.
- Indhold: main efter PR #202 (#200, minor-linjer uden Service SKU) og PR #209 (#207, PMC-koblingen). PR #206 er ikke med.
- Ingen nye funktioner eller ændrede forretningsregler.
- Godkendelsen omfatter ikke merge af versions-PR'en, udlevering til teamet eller installation.

## Udgivelse v1.39.12 – #175 (30-10-2026)

- Del 2 af #173 (hastighed i Cisco-visningerne) godkendt af ejeren 29-10-2026 og lagt sammen i PR #179.
- Versionsnummer v1.39.12 besluttet af ejeren 30-10-2026, fordi v1.39.11 allerede er leveret som testpakke.
- Første opstart bygger indekset `ccwr_slim_idx` én gang (ca. 10 s og ca. 0,4 GB ved 880.000 linjer i testen).
  Store importer (over `SLIM_REBUILD` linjer) bygger det forfra i samme transaktion og tager derfor længere tid.
- Kendte grænser: søgning 4–7 s og sortering 2–3 s ved 800.000 linjer; kolonner kun fra originalrækken kan kun vises.
- Indeholder også v1.39.11 (#178, PR #180) og testrettelserne PR #181 og PR #188.
- Klargøring af versions-PR og testpakke godkendt; merge og udlevering afventer ejerens godkendelse.

## Udgivelse v1.39.11 – installerbar opfølgning (29-10-2026)

- Ejeren bad udtrykkeligt om v1.39.11, da en ny v1.39.10-ZIP blev afvist oven på den allerede installerede v1.39.10.
- Samlede main med Min side-statusfiltrene og Subscriptions-kassen (#178, PR #180) samt #181. Uden PR #179.
- Testpakke leveret 29-10-2026. Versions-PR #182 er ikke lagt sammen; v1.39.12 overtager dens versionshistorik.

## Udgivelse v1.39.10 – #174 (29-10-2026)

- Ejerens beslutninger 29-10-2026 (#173, #174): Cisco Service, Cisco Licenser og Cisco Subscriptions viser kun Ciscos data.
  PMC-/Navision-kolonnerne og -filtrene (R1–R4) er fjernet; R5–R11 og PO er bevaret. Alle CCW-R-kolonner kan vælges i
  Kolonner … pr. profil og visning. Designspec godkendt med to bindende ændringer: Start og Slut er standard i alle tre
  visninger, og "Fravalgt via PMC" i Find enhed er rødt og hverken skjuler eller filtrerer.
- Fornyelsesoverblikket og de øvrige moduler bruger fortsat PMC-arkets fravalg (ingen ændring).
- Kolonner, der kun findes i Ciscos originalrække, kan kun vises i v1.39.10; filtrering og sortering af dem samt den samlede
  hastighed tages i Del 2 (#175), som først startes efter ejerens særskilte svar.
- Lagt sammen i PR #176. Versionsplacering v1.39.10 godkendt af ejeren 29-10-2026. Testpakke til ejerens afprøvning bygget
  29-10-2026 fra versions-PR'ens commit. Merge af versions-PR'en og udlevering til teamet kræver ejerens særskilte godkendelse.

## Udgivelse v1.39.9 – #165, #166, #167 (29-10-2026)

- Samlet version godkendt af ejeren 28-10-2026: Gentegningskladder under Renewal Tilbud (#166), kolonnevalg på de fem
  kildevisninger (#165) og Min menu (#167, erstatter det gamle modulflueben ved valgt profil). Lagt sammen i PR #168, #169 og #170.
- v1.39.9 indeholder også v1.39.7 (#158) og v1.39.8 (#161), fordi deres versions-PR'er (#160 og #163) ikke er lagt sammen.
  Versionsnummeret rulles ikke tilbage: #160/#163 skal ikke lægges sammen efter v1.39.9 (beslutning om lukning: ejeren).
- Testpakke til ejerens egen afprøvning bygget 29-10-2026 fra versions-PR'ens commit. Merge af versions-PR'en og udlevering
  til teamet kræver ejerens særskilte godkendelse.

## Udgivelse v1.39.1 – #131 (26-10-2026)

- Erstatter testkandidaten v1.39.0, som blev sat i bero, fordi "Medtag kostpriser" kunne vise kostpris på kundetilbuddet.
- v1.39.1 = v1.39.0 (nedenfor) + #89-rettelsen "Vis listepris og rabat" (PR #135, lagt sammen 26-10-2026).
- Klargøring af v1.39.1 til ejerens egen afprøvning godkendt 26-10-2026. Merge af #132, udlevering til teamet,
  kundeadgang og kundepilot kræver fortsat ejerens udtrykkelige godkendelse.

## Udgivelse v1.39.0 – #131 (25-10-2026) – erstattet af v1.39.1

- Samlet testpakke: #95 fase B (PR #97 model, afgrænsning og kunde-API; PR #100 fanen Kundeportal og "Vis som kunde").
  Bygger oven på v1.38.0. Ikke med: PR #106 (#54, v1.40.0), #117 og #118.
- Intern demo: ingen kundelogin, ingen åbning mod internettet, ikke godkendt Atea-design (logo er pladsholder).
- Klargøring godkendt (#131). Merge af release-PR'en, ejerens test, udlevering, kundeadgang og kundepilot er separate
  trin, som kræver ejerens udtrykkelige godkendelse.

## Udgivelse v1.38.0 – #127 (25-10-2026)

- Samlet pakke: #75 (PR #123 booking med NEW, PR #124 tilbud fra gentegningskladde, PR #126 sikker kobling af tilbud uden kladde).
  Bygger oven på v1.37.1. Ikke med: PR #97, #100 og #106 samt #91 og #88 del 2.
- Sammenholdninger fra før v1.38.0 kræver en ny sammenholdning, før der kan dannes tilbud (ejerens afklaring 25-10-2026 – ingen migration).
- Klargøring godkendt (#127). Merge af release-PR'en, ejerens test og udlevering til teamet er separate trin, som kræver
  ejerens udtrykkelige godkendelse.

## Udgivelse v1.37.1 – #121 (25-10-2026)

- Samlet pakke: #74 (v1.37.0, PR #101 og #119), #88 del 1 (PR #120) og #34 (PR #114). v1.37.0 blev ikke udgivet for sig selv.
  Ikke med: PR #97, #100 og #106.
- Klargøring godkendt (#121). Merge af release-PR'en, ejerens test og udlevering til teamet er separate trin, som kræver
  ejerens udtrykkelige godkendelse.

## Beslutning: to målemetoder (20-10-2026, efter gennemgang af PR #10)

Programmet skal kunne vise både **fornyelsespipeline** og **faktiske bookinger**. De må aldrig blandes.

- **Fornyelsespipeline – efter udløbsdato:** Fornyelsesoverblik, FYRR/PYRR, prognose, kvartalsmål og (indtil videre)
  konkurrencen. En aftale, der udløber i januar 2027, ligger i FY27 Q2, uanset hvornår den bestilles. Viser udløber,
  booket, mangler at booke og tabt/fravalgt efter de eksisterende regler.
- **Faktiske bookinger – efter bookingdato:** salgsresultater, bookingmål og på sigt konkurrencen. Samme aftale booket i
  oktober 2026 tæller i FY27 Q1. Hver booking tælles kun én gang.
- Status "Booket", udløbsdatoen eller tidspunktet for et statusskift i programmet er **ikke** en bookingdato eller
  bookingværdi. Indtil der er et verificeret datagrundlag, viser programmet "Afventer verificeret datagrundlag" (v1.21.2).

| # | Opgave | Status / afklaring |
|---|---|---|
| 26 | **Datagrundlag for faktiske bookinger:** find en kilde med bookingdato, entydig reference (ordre-/SO-nr.), beløb, valuta, kunde og medarbejder – og hvordan delvise bookinger, ændringer og annulleringer ser ud. Kandidater: Navision-salgsordrer og Ciscos ordreoversigt i CCW (kobles via SO-nummer i CCW-R). | ⚠ Uafklaret: ejeren beslutter kilde, værdi og hvem bookingen tilhører. Undersøgelse: projektdokumentet "Bookingdata_undersøgelse". |
| 27 | **Bookingresultater i Min uge:** eget område "Bookingresultater" (booket i kvartalet, beløb, hvem, mod bookingmål) ved siden af "Fornyelsespipeline". Egne bookingmål adskilt fra pipelinemål. Konkurrencen kan skifte til bookinger. | Forberedt i v1.21.2 (`bookings.py`, felt "Faktiske bookinger"). Bygges først efter punkt 26. |

## Beslutninger fra svar fra data analyst (20-10-2026)

- **B13 Tidsvindue:** PMC-arket dækker de næste 12 mdr. og ingen licenser. Tæller med: FYRR (næste 12 mdr.) og PYRR (seneste 12 mdr., ikke booket). Senere: > 12 mdr. frem. Historik: udløbet > 12 mdr. siden. CANCELLED tæller aldrig.
- **B14 Minor-linjer:** eksport med "Minor Lines"; vises kun under hovedenheden.
- **B15 Værdi:** listepris fra PMC; anslået listepris for service-linjer i vinduet uden PMC-linje; licenser uden beløb.
- **B16 Licenser:** Cisco er eneste kilde – der findes ingen anden liste.
- **B17 Fravalgte dyre enheder:** grænse 1.000 USD til start.
- Nyt instansnummer ved fornyelse findes både i CCW-R og PMC; udfordringen er kun i Navision.
- **FYRR/PYRR fra Cisco:** ja – CCW-R → Coverage End Date → Custom Date (næste/seneste 12 mdr.). Tallene passer med programmet (undersøgt 20-10-2026).
- **Valuta for PMC-priser:** USD. PMC-beløbet er listeprisen for 12 måneder (kontrolleret på én linje).

## Beslutninger i v1.27.0 – #42 (22-10-2026)

- Servicetilstand (E) = Fravalgt giver altid kategorien Fravalgt – også når status på kunden er Booket. Før (v1.24.0)
  vandt Booket. Ændret efter ejerens bestilling i #42, punkt 1.
- Tom status + tilbudsnr. giver afledt status "Tilbud sendt" (I gang). Kildestatus i PMC-arket/programmet ændres ikke.
- "Tilbudsbehandling" = programmets gemte tilbud på linjen (`pmc.link_for_row`): i tilbud, sendt eller godkendt tæller
  som I gang. Afviste/udløbne tilbud tæller ikke.
- Booket procent i fornyelsesdashboardet = bookede linjer / linjer til fornyelse (antal), som i PMC-dashboardet.
- Min uges kort "Mangler status" beholder sin betydning (tom status).
- Uafklaret: skal en statusændring til Booket på en linje, der er Fravalgt i Navision, tælle som booking i streak/
  ugens highlights? I dag tæller hændelsen (uændret).

## Ret serviceansvarlig – #229 (ejerens beslutninger 03- og 04-11-2026, v1.52.0)

- Beslutning 7: manuel ansvarlig er en regel for kunden – gælder nuværende og fremtidige linjer, ligger øverst i rækkefølgen for
  ansvarlig (over PMC, QS, #228 og tilbud), import overskriver den ikke, og den kan fjernes med "Brug automatisk ansvarlig".
- Beslutning 8: rettighed = Se og rette på Fornyelsesoverblikket (ikke administrator), kontrol på serveren, spærret under
  "Se som …", hver rettelse og fjernelse i aktivitetsloggen med tidligere og ny ansvarlig.
- Valg A (04-11-2026): kan kunden ikke afgøres sikkert, rettes kun den ene Cisco-konto; reglen gemmes på kontoen. Kobles kontoen
  senere til et kundekort, gælder kortets regel, hvis kortet har én; ellers bliver kontoens regel stående.
- Designspec issuecomment-6639214565 godkendt 04-11-2026. Kun Service og Licenser; Subscriptions og flere ansvarlige (#235)
  er ikke med.
- Implementeringsvalg (forelagt i PR'en): "Vælger man den, der allerede står på alle linjer, er Gem grå" (designspec afsnit 3)
  gælder også, når der endnu ingen regel er – så gemmes der ingen regel for en kunde, hvor alle linjer allerede har personen
  automatisk. Aktivitetsloggen har én hændelse pr. rettelse for kunden (ikke én pr. linje).

## Kundekort på Navision-debitorer – #295 (ejerens beslutninger 10-11-2026, v1.58.0)

- Krav 1–30 godkendt 10-11-2026 kl. 09:37 (issuecomment-6762885074). Beslutningerne E1–E9 (10-11-2026) og designet (spec + tillæg 1–3,
  godkendt kl. 14:18). Version v1.58.0 = afsnit A i tre PR'er (A1 model/import/opgradering → A2 kundekortet → A3 Min uge, kolonner og
  kladde), godkendt kl. 14:32. Afsnit B (hovedkontrakt) venter på kolonnerne fra Navision-holdet.
- Afløser: #230 Kundematch (importen træffer ingen beslutninger; gemte afgørelser bevares), #259 (kortets navn = den øverste debitors),
  #228 (samme kunde → samme debitor og samme Navision-koncern), #270 (Kundematch med "Alle"). #229 og #235 bygger nu på koncernen.
- E1: ingen adresser fra Cisco; adresse, Party ID og Party Name bruges aldrig til match eller forslag.
- E2: kontakter, noter og ansvarlig hører til debitoren. Gamle kort med debitornumre → hoveddebitoren; gamle kort uden debitornummer
  vises ikke (slettes ikke).
- E3: fast ansvarlig = "Hele koncernen" (standard) eller "Kun debitor"; rækkefølge Kun debitor → Hele koncernen → Cisco-konto. Kortregel
  → Hele koncernen; øvrige gamle kortregler ophører uden sletning.
- E4: en aftale placeres kun automatisk, når det er entydigt; ellers "Aftaler uden sikker kunde" med forslag. "Knyt til debitor" pr. aftale.
- E5: rækkefølgen for ansvarlig – trin 5 Samme debitor, trin 6 Samme Navision-koncern; GU bruges ikke. Antallet af linjer med anden
  ansvarlig vises i PR'en og kan aflæses efter opgraderingen (`kundekort.upgrade_owner_changes`).
- E6 (kladde med flere debitorer), E8 (Læg alle under) og E9 (standardkolonner): server i A1 for E8; brugerfladen i A2/A3.
- E7: placering af linjer uden debitor gælder hele Cisco-kontoen (også nye linjer); QS vinder for den enkelte linje.
- Implementeringsvalg i PR A1 (forelægges i PR'en):
  - "Samme Navision-koncern" (trin 6) bruger samme uafgjort-regel som trin 5 (flest linjer → seneste startdato → tom) i stedet for
    "flest linjer" alene, så der aldrig gættes ved lige mange.
  - En kontoregel (valg A) gælder fortsat for kontoens linjer, når hverken "Kun debitor" eller "Hele koncernen" gælder. Den bevares, når
    koncernen får en regel, og vises/fjernes med "Brug automatisk ansvarlig" (AFL-247-2).
  - "Linjer, der skifter debitor ved seneste QS-fil" = Cisco-linjer, hvis QS-linje får et andet Debitor Nummer med filen (samme tal i
    forhåndsvisningen og efter gem).
  - Mulig dublet: to ikke-spærrede debitorer med samme navn (uden forskel på store/små bogstaver og mellemrum) i samme koncern.
  - Samme Look-Up Customer Name: forslaget lægger de øvrige koncerner under den koncern, der har flest debitorer (ved lige mange det
    laveste nummer); brugeren vælger selv, hvem der er øverst (A2).
  - Kundematchs afgørelsesruter svarer 410 i A1; kassen afløses af Kundestruktur i A2.
- Implementeringsvalg i PR A2 (forelægges i PR'en):
  - "Linjer" og "Åbne" på kortet tæller Ciscos hovedlinjer (ikke minor-linjer); Åbne = Ikke behandlet + I gang efter den fælles regel i
    arbejdsvinduet. Fanen Uden debitor og Kundestruktur tæller også hovedlinjer.
  - "Vis fornyelser" brugte i A2 kolonnefilteret Kunde; fra A3 mærket "Koncern: …" (og pr. debitor "Debitor: …").
  - Søgefeltet nævner ikke hovedkontrakt, fordi afsnit B ikke er bygget.
  - Fanen Uden debitor viser alle konti/aftaler på én side (filtreret af søgefeltet) – uden "Linjer pr. side".
  - Har en koncern Cisco-konti under flere Cisco-koncerner (GU), vælges GU'en i fanen Kundeportal (tillæg 1 H6); "Vis i EA Finder" og EA-tallet
    bruger kun GU'en, når der er netop én.
- Implementeringsvalg i PR A3 (forelægges i PR'en):
  - Min uge samles pr. koncern, når overblikket har mindst én linje med debitor – afgjort af hele overblikket, ikke af den enkeltes linjer
    (review AFL-303-2), så Mine tal og Teamets tal altid vises ens.
  - **Ejerens beslutning 11-11-2026 ("ja, som nu"):** et overblik helt uden debitorer (ingen QS-fil) vises pr. Cisco-kunde som før i stedet
    for én stor række "Uden debitor". Gælder kun, indtil QS-filen er indlæst; derefter samles altid pr. koncern.
  - Koncernens række tæller linjer på koncernens debitorer (Ciscos hovedlinjer, samme grundlag som før). Top-12 og "Vis alle koncerner" gælder
    koncernerne; "Uden debitor" står altid nederst og tæller ikke med i de 12.
  - "Mine største åbne kunder" viser kun koncerner (top 5); linjer uden debitor står i "Kunder at tage fat i" under "Uden debitor".
  - Kolonnefilteret Koncern viser "navn (debitornummer)", så to koncerner med samme navn kan skelnes.
  - Tilbuddets advarsel finder linjens debitor på instans, ellers serienummer; en linje, der kan høre til flere debitorer, tæller som uden debitor.
  - Afsnit B (hovedkontrakt) er ikke med.

## Kundematch – #230 (ejerens beslutninger 03-11-2026, v1.50.0)

- Beslutning 1–4 (issue #230): nyt debitornummer uden mulig kunde → nyt kundekort automatisk; flere debitornumre pr. kort,
  ét kort pr. nummer, intet flyttes automatisk; ændret Debitor Navn på kendt nummer → nyt hovednavn automatisk, gammelt navn
  som alias, logget; køen er sektionen Kundematch i Datakontrol under Data og import, Kundekartoteket viser antal og link.
- Designspec (issuecomment-6616944396) godkendt; spørgsmål 1: første debitornummer = hoveddebitor, "Brug som hovednavn"
  skifter; spørgsmål 2: se = Se på Kundekartotek, afgøre = Koncernstruktur (se og rette).
- Implementeringsvalg (forelagt i PR'en):
  - Kundekortet = koncernen/den manuelle kunde i Kundekartoteket. Hovednavnet er kun det viste navn; kortets nøgle ændres
    aldrig, så kontakter, noter og navnekoblinger (også koncern) følger med ved et navneskift.
  - Ligner det nye navn på et kendt nummer PRÆCIS en anden kunde, skiftes intet automatisk (rækken "Nummer på en anden
    kunde"). Ellers gælder beslutning 3.
  - "Ligner": samme navn uden juridisk form (A/S, ApS …), æ/ø/å og store/små bogstaver – eller hvert ord ligner et ord i
    det andet navn (mindst 80 %). Kun forslag.
  - Linker en afgørelse det første debitornummer til et kort, bliver Debitor Navn hovednavn (spec-svar 1). Dialogen siger det.
  - Et nummer, der har været knyttet til et kort (fjernet eller fortrudt), eller hvis forslag er afvist, får aldrig et nyt
    kort automatisk – det står i køen som "Ingen kunde valgt".
  - Data fra QS-importer før v1.50.0 behandles ved den næste QS-import (læsning skriver aldrig). Kundematch viser imens,
    hvor mange der får et nyt kundekort ved næste import.
- Ikke med (#228/#229/#235): ansvarlig på tværs af konti og manuel ansvarlig bygger på denne kundeidentitet senere.
- **Ejerens beslutning 04-11-2026 (udgivelse):** Kundematch er lagt sammen i main med PR #237, men indgår ikke i v1.49.0.
  v1.49.0 udleveres som den godkendte testpakke fra `240bc94` (kun Snart fredag, se "Udgivelse v1.49.0"). Kundematch
  udgives som v1.50.0 med sin egen versions-PR, pakke og godkendelse.

## Datakontrol – #208 (ejerens beslutninger 01-11-2026, v1.46.0)

- Første version: kontrol 1, 2, 3, 4 og 6. Kontrol 5 (subscriptions, hvor kilderne er uenige) udsat – kræver, at hver kildes
  værdi gemmes særskilt.
- Placering A: kassen Datakontrol øverst i fanen Data og import; fanen vises også for alle med Se-adgang til Fornyelsesoverblik
  eller Subscriptions (uden administrator kun Datakontrollen). Fanen "Skal rettes" er uændret.
- Kun aflæsning, ingen egne regler: tallet = listen efter klik. CCW-R-forhåndsvisningen advarer om kontrol 1 og 6 hver gang
  (ingen grænse) og standser ikke importen.
- Implementeringsvalg (forelagt i PR'en): minor-linjer er ikke med i kontrol 1 og 2 (tæller ikke selv).
- Kontrol 6 (rettet efter review AFL-212-2 og -4): de linjer, den seneste komplette import med forsvundne linjer markerede
  "Ikke i seneste eksport", fordi hele kunden manglede – læst af importens egen historik (`ccwr_history` 'gone', som kun en
  komplet import skriver), uanset hvilken import der sidst så linjen. Partielle importer flytter ikke fundet; det står, indtil en
  ny komplet import markerer linjer. Forhåndsvisningen bruger præcis de rækker og kendte kunder, importen regner med (Line
  Category, #200-frasortering af filen og af gemte nul-linjer uden brugerdata). Ingen ny lagring.
- Set under review (ikke rettet her, uden for #208): forhåndsvisningens eksisterende felt "partial" ("Filen ser ud til kun at dække
  enkelte kunder …") tæller kunder fra Services' minor-linjer uden Service SKU, som importen frasorterer (#200). Importen selv
  og Datakontrollens advarsel bruger de rækker, der faktisk indlæses.

## Booket (Cisco) – #204 (ejerens beslutninger 01-11-2026, v1.45.0)

- Valg A: en SIGNED-række for næste periode i Ciscos eksport gør linjens nuværende periode til Booket, vist som
  "Booket (Cisco)". Afledt – Status på kunden overskrives ikke. Fravalgt vinder; booking via tilbud eller manuel Booket uændret.
- Match: samme kontrakt og instans, start 1–30 dage efter den nuværende slutdato. Ingen kontrol af Contract Bill To – CCW-R viser
  kun Ateas egne kontrakter (ejerens svar).
- Én linje i tallene; SIGNED-rækken vises altid under hovedlinjen (også med lukket ＋) og tæller aldrig selv. Designspec godkendt.
- Periodeskift: den gamle periode gemmes som Booket (Cisco) i periodehistorikken (kun tilføjelse). Forsvinder SIGNED-rækken
  før skiftet, forsvinder markeringen.
- Kendte begrænsninger: fornyelse under nyt kontraktnummer eller ny instans findes ikke automatisk ("Kræver handling" gælder);
  Booket (Cisco) er ikke bookingomsætning.

## Navision-journal – #137 (fejl meldt 26-10-2026, høj prioritet)

- Udviklingsstart og høj prioritet godkendt af ejeren 26-10-2026 (#137). **Versionsplacering v1.39.2 godkendt af ejeren
  26-10-2026** (v1.39.2 = v1.39.1 + #137; PR #138 bygger på release-grenen for #132). Merge og udgivelse er ikke godkendt.
- Afprøvning i Navisions testmiljø: `NAVISION_TEST_137.md` (antal 1 og 2, datoer, salgsbeløb og kostprisens betydning).
- Fra- og Tildato eksporteres som Excel-datotal (`app.journal_date`, samme entydige formater som `ccwr_date`). Tom eller
  tvetydig dato stopper eksporten med en liste over linjerne – datoen gættes ikke.
- Kolonne L "Salgspris i kundens valuta" = linjens samlede salgspris (`sales_dkk`, som kundetilbuddets linjetotal).
  Grundlag: ejerens observerede import i #137 (Navision ganger ikke med Antal). Navisions masterskabelon er ikke set.
- **Uafklaret:** kolonne J "Kostpris i Leverandør Valuta" er uændret pr. enhed. Ejeren kontrollerer med en testimport
  med antal 2, om Navision forventer pr. enhed eller linjebeløb. Ændres først efter den kontrol.

## Listepris og rabat i kundetilbud – #89 (ejerens korrektion 26-10-2026)

Erstatter afsnittet "Kostpriser i kundetilbud" herunder.
- Ateas kostpris, Ciscos indkøbsrabat, DB og DG vises **aldrig** i en kundeleverance. Kun interne.
- Fluebenet "Vis listepris og rabat" (kun Renewal, gemt på tilbuddet, bekræftelse, ny version arver, kopi starter fra)
  viser pr. linje Prorated List Price og Rabat % i kundens Excel og PDF. Intet rabatbeløb.
- Kunderabat pr. linje: salgspris = Prorated List Price × (1 − rabat %). Intern DG/DB genberegnes ud fra kostpris og
  salgspris. **Tom kunderabat bruger den eksisterende DG-beregning – også på nye linjer med listepris (ejerens beslutning
  26-10-2026, PR #135-kommentar 6413505617).**
- Listeprisen læses fra CCW-R-tilbudsfilens kolonne "Prorated List Price". **Enhed – bekræftet 26-10-2026:** linjens
  samlede listepris for perioden inkl. antal (som Extended Net Price). Kontrolleret lokalt på en rigtig CCW-R-tilbudsfil med
  antal over 1 (PR #135-kommentar 6413487181; filen og priserne er ikke lagt på GitHub). Intern kostpris kommer fortsat
  direkte fra Extended Net Price – aldrig genskabt fra Ciscos afrundede rabat. Ciscos CCW-R-vejledninger nævner feltet ved siden af
  "unit list price" og "extended net price", men definerer det ikke.
  **Kontrolmetode (brugt 26-10-2026; intet lægges på GitHub):** find en linje med antal over 1 og en linje
  med samme produkt og serviceniveau med antal 1. Er Extended Net Price ÷ Prorated List Price (Ciscos rabat) ens på de to
  linjer, er feltet en linjetotal (resultatet 26-10-2026). Havde den været ca. antal gange større, ville feltet være pr. stk. Opdigtet eksempel: antal 3, Prorated List Price 1.494,93, Extended Net Price 433,53 → Ciscos
  rabat 71 % som ved antal 1 (498,31 / 144,51); kunderabat 60 % → salgspris 597,97 for linjen (199,32 pr. stk.).
- Rabat: 0–99,99 % med højst to decimaler; intervallet kontrolleres på den gemte værdi (review AFL-135-2).
- Fejl ved ejerens test 26-10-2026 (AFL-I89-7): direkte træk-og-slip af en rigtig CCW-R-fil gav "–" på alle linjer. Rettet ved
  at læse Prorated List Price robust (tal som tekst med komma/valuta; overskrift med usynlige tegn/linjeskift/"(USD)") og ved at
  vise en tydelig besked, når kolonnen mangler eller ikke kan læses, eller når den kørende server er ældre end siden.
  Den præcise årsag i ejerens fil er ikke set (filen lægges ikke på GitHub) – ejeren kontrollerer på sin fil.
- Review AFL-136-2 fandt hovedårsagen: CCW-R-tilbudsfiler med "End Customer GU Name" blev læst af EA-parseren (uden
  listepris). Rettet: EA-fil kun ved IB Assessment/CX EA Proposal-oplysninger øverst (`app._is_ea_file`); ellers CCW-R, når
  række 27 har Product Number i A og Extended Net Price i Z. Listeprisen skrives altid uden eksponent (idempotent), og
  ugyldige grupperinger ("1,49.83", "1USD2") afvises. Åbent til ejeren: brugte EA-teamet CCW-R-tilbudsfiler med GU-kolonne
  som EA-tilbud? De læses nu som CCW-R.
- Overgang: `quotes.include_cost` læses og skrives aldrig; nyt felt `quotes.show_list` (standard fra). Ingen sletning.

## Kostpriser i kundetilbud – #89 (ejerens beslutninger 24-10-2026) – ERSTATTET 26-10-2026

- Kundetilbud Excel og PDF; kun Renewal (EA aldrig); valget gemmes på tilbuddet, indtil det slås fra (erstatter
  anbefalingen "pr. eksport"). Fra som standard, bekræftelse (Annullér = fra), markering, mens det er til.
- Kolonner "Kostpris pr. stk. (USD)" = net_usd/antal og "Kostpris i alt (USD)" = net_usd; ingen omregning, ingen DG.
- Ny version arver; kopi til et andet kladdenummer starter fra. Navision-journalen er uændret.
- Log: tilbudsfeltet "medtag kostpriser" (QUOTE_LOG_FIELDS) og "med kostpriser: ja/nej" på eksporten.
- Version: v1.36.1 (PR C, sammen med #99 og #102).

## Toplinje, Min profil og Ugens postmand – #102 (ejerens beslutninger 24-10-2026)

- Klokke og profilbillede i toplinjen ("TESTSIMULERING – ikke login"); Min profil: kun eget billede (serveren kontrollerer).
  Senere (ikke bygget): nulstil adgangskode (når login kommer, #31) og notifikationer på mail.
- Ugens postmand til højre; deltagelse på brugerprofilen (administrator); rækkefølge med træk/knapper; 8 uger før/efter;
  +/− folder kun indstillingerne.
- Rotation: alle ændringer gælder fra næste mandag; denne uges postmand ændres aldrig; næste uge = efter denne uges postmand
  i den nye rækkefølge (regler 1–7 på #102). Konsekvens: også den første postmand ved en ny opsætning starter næste mandag.
- Version: v1.36.1 (PR B oven på PR A).

## Samlet brugeradministration – #99 (ejerens beslutninger 24-10-2026)

- Al brugeradministration under Brugere og adgang → Brugere: Opret bruger, ret profil, deaktivér/genaktivér på profilen
  med visning af åbne ansvar (#30 – ingen automatisk omfordeling eller blokering), aktiv/inaktiv-filter. Den gamle
  sektion "Brugere / medarbejdere" er fjernet, efter at alle funktioner (inkl. aliaser og overdragelse af subscriptions)
  er flyttet.
- Matrix: klik på cellen → Ingen adgang / Se / Se og rette (kun gyldige niveauer) + Følg roller. Personændring = personlig
  undtagelse med årsag; kladde → før/efter → Gem/Annullér. "Alt" hedder Administrator og styres kun på profilen (med
  bekræftelse). Import/eksport/sletning udvides ikke.
- Version: v1.36.1 (PR A = #99, PR B = #102), før #74 PR 1.

## Brugere, teams, roller og adgang – #55 (ejerens beslutninger 23-10-2026)

- **Version:** #55 = **v1.36.0** (to PR'er: A model og server, B brugerflade; udgives samlet). #74 → v1.37.0, #75 → v1.38.0.
  Ikke med i uge 44-pakken, medmindre begge PR'er er gennemgået og lagt sammen før.
- **Team ≠ rolle ≠ undtagelse.** Medlemskab giver ingen adgang. Adgang = højeste niveau fra rollerne; en personlig undtagelse
  kan give og fjerne adgang til én funktion, vinder over rollerne og vises altid som undtagelse.
- **Undtagelser kræver altid en årsag** (kontrolleres på serveren).
- **Teamansvarlig** (første udgave): samme rettigheder som medarbejderrollen; ingen administration, ingen ret til at ændre andres roller.
- **Import, eksport og sletning** vises med den nuværende regel og kan ikke tildeles i første udgave. Tildelbar importret = særskilt opgave.
- **Migration:** eksisterende brugere får rollen for deres nuværende team; afvigelser bliver personlige undtagelser – ingen får mere
  eller mindre adgang. Kontrolleres for hver bruger før gem; ellers rulles alt tilbage.
- **Administratoren må oprette og rette roller** ud fra eksisterende funktioner; før Gem vises de brugere, der får mere eller mindre adgang.
- **Begge teams er normalt.** Én Min side ad gangen, valgt i hjørnet (teamskifteren bevares). "Tilføj medlemskab" er standard og
  fjerner aldrig det første team. "Flyt medlemskab" foreslår rolleskiftet med før/efter – intet skifter tavst.
- **Tilbagevej:** efter hver gemning skrives den effektive adgang også i de gamle kolonner. Efter en nedgradering gælder
  rettighederne fra seneste gemning; nye teams uden moduler og rollestrukturen kendes ikke af ældre versioner.

## Foreløbigt fravalg – #74/#59/#75 (ejerens beslutninger 24-10-2026)

- Fravalg i en gentegningskladde eller et **ubooket** tilbud er **foreløbigt**. Gem og sammenholdning skriver ikke Fravalgt.
  Erstatter v1.28.0-reglen "fravalg ved gem" og #74's ældre formulering "Fravælg ændrer straks overblikket".
- Foreløbigt fravalgt linje tæller som **I gang** (afledt, ingen status) med markeringen "Foreløbigt fravalgt i tilbud KL-… vN".
  EA-tilbud er undtaget; en udløbet frist (#64) fjerner det foreløbige I gang.
- Det **endelige** fravalg ("Kunden har fravalgt") skrives ved booking eller "alle fravalgt" – med de samme værn som før
  (Navision-fravalg, Booket/låst, tilvalgt i andet tilbud, allerede Fravalgt, rettighed) og eget handlingsnavn
  (`declined_booking`). Genåbn bevarer det.
- **A:** en manuel tilbudsstatus (Afvist, Fravalgt, Udløbet) gør ikke fravalgene endelige.
- **2/B:** "Annullér booking…" kan fortryde bookingens fravalg pr. linje (standard "Behold Fravalgt", kun når status stadig
  er handlingens egen) – også efter "alle fravalgt".
- **3 (#75):** en foreløbigt fravalgt kladdelinje, der ikke er med i Ciscos eksport, gøres endeligt fravalgt ved booking af
  tilbuddet fra kladden; bookes der intet tilbud, forbliver den foreløbig (bygges i #75/v1.38.0).
- Ingen migration: fravalg skrevet ved gem før v1.37.0 bevares og mærkes "Fravalgt ved gem (før v1.37.0)"; genvalg bruger
  den hidtidige sikre tilbagerulning.
- Versionsplacering: v1.37.0 – PR 1 foreløbigt fravalg i tilbud (start godkendt 24-10-2026), PR 2 sammenholdning efter PR 1.
- **PR 2 – Sammenhold med CCWR-eksport (bygget 25-10-2026, i PR):** `basket_compare.py` (tabellerne `basket_compares` og
  `basket_compare_lines`, kun tilføjelse). Fire grupper, valg pr. linje, foreløbigt fravalg uden status, flere runder (den
  nyeste gælder), alt eller intet. Rører ikke tilbud, booking, bookinglås eller "Annullér booking".
  **Ejerens beslutning 25-10-2026 (#74):** "Ændret dato" = CCWR-linjens startdato ligger mere end 1 dag fra dagen efter
  Ciscos nuværende slutdato (±1 dag = Stemmer). Eksempel: Cisco slutter 31-12 → start 31-12, 01-01 og 02-01 = Stemmer;
  30-12 og 03-01 = Ændret dato. Kun en markering – Ciscos data ændres ikke.
  Efter review (AFL-119-2): NEW (ny dækning) holdes adskilt fra fornyelsesmatch og dubletnøgler; kontrolnøglen omfatter
  kladdens seneste sammenholdning (en ny runde gør andre forhåndsvisninger forældede → 409); dialogen bruger en generation
  pr. dialog og filvalg, så sene svar ikke kan overtage en ny dialog eller gemme på en anden kladde.
- **Åbent (spørgsmål til ejeren, ikke bygget):** et tilbud med kun ny dækning (NEW) tilvalgt og fornyelseslinjer fravalgt
  kan hverken bookes eller afsluttes som "alle fravalgt" (NEW tæller som tilvalgt). Fravalgene forbliver foreløbige, indtil
  status sættes i Fornyelsesoverblikket.

## Gentegningskladde – #73 (ejerens beslutninger 23-10-2026)

- Mellemleddet ("fornyelseskurv", `baskets.py`) hedder **Gentegningskladde** i alle brugerrettede tekster:
  "Gentegningskladde", "Gentegningskladder", "Opret gentegningskladde". Arbejdsgang: Gentegningskladde → Tilbud → Booking.
- Feltet "Navision Gentegningskladde nummer" hedder **Navision-kladdenummer** (kun teksten; felt, data og eksport uændret).
- Nye kladder får **GK-** + fem cifre. FK-numre ændres aldrig; rækken fortsætter efter det højeste FK/GK, intet genbruges;
  søgning finder begge.
- Erstatter reglen om, at "gentegningskladde" kun bruges om Navisions nummer (AGENTS.md, ROADMAP.md).
- Tekniske navne bevares (`baskets`, `basket_lines`, API-ruter, kolonner, hændelsestyper). EA-teamets tilbudsflow røres ikke.
- Versionsplacering: v1.35.4 (godkendt), før #74.

## Fornyelseskurv – leverance 3 og 4 (#63, #64)

| # | Emne | Status / afklaring |
|---|---|---|
| 44 | **#63 Bookinglås, manuel Booket med årsag, alle fravalgt.** | Bygget (PR #68). Versionsplacering godkendt 23-10-2026: v1.32.0. Beslutning 22-10-2026 har forrang over v1.28.0: en låst linje kan ikke skifte væk fra Booket ad almindelig vej; manuel markering ophæves med "Ophæv manuel Booket" (årsag). Tilbudsbookinger kan ikke frigives (uafklaret – ikke bygget). |
| 45 | **Frigivelse af en tilbudsbooking (fx annulleret Cisco-ordre).** | ✅ Besluttet af ejeren 23-10-2026 (#77, v1.35.0): "Annullér booking…" for alle med ret til at rette tilbud; årsag påkrævet; programmet spørger, om linjerne skal fravælges (med årsag) eller tilbage til ikke behandlet; intet automatisk. Bygget i særskilt PR. |
| 46 | **#64 Frister og notifikationer.** | Bygget (PR #71 oven på #63). Versionsplacering godkendt 23-10-2026: v1.34.0 (v1.33.0 = #66 QS-import). Tre kalendermåneder; tilbud fra dokumenteret oprettelsesdato, ellers aktiveringsdatoen (registreret som sådan); allerede overskredne frister får én overgangsperiode på 21 dage fra aktivering (gemt særskilt). Forlængelse: tre måneder oven i nuværende frist, senere og fremtidig dato, årsag. Varsler 21/14 dage + overgang; klokke på Min side. |
| 47 | **#64: frist ved flytning, genplacering og flere kurve.** | ✅ **Besluttet af ejeren 23-10-2026:** samme linje i samme fornyelsesperiode beholder sin interne behandlingsfrist ved flytning, fjernelse/genplacering og tilføjelse til en anden kurv. Ingen af dem giver tre nye måneder; kun aktiv Forlæng med obligatorisk årsag og aktivitetslog gør fristen senere (forlængelsen følger linjen). Ciscos udløbsdato for dækning/licens er separat og ændres aldrig af den interne frist. Efter booking bevares Booket og bookinglåsen, også mens Cisco i nogle dage stadig viser den gamle udløbsdato; nye Cisco-data afgør den faktiske dækningsperiode. Bygget i PR #71 (`baskets._new_deadline`). Gennemgang af f3d1168: også ved flytning til en kurv, hvor linjen allerede ligger, overføres den senere frist til den eksisterende tilknytning (hændelse `deadline_carried`). |
| 48 | **Teknisk valg (#64): den fælles "Uden ansvarlig"-liste.** | Alle med se-ret til funktionen ser beskederne; kun profiler med redigeringsret kan markere/slette dem (de deles af alle). Klokkens tal = egne ulæste + ulæste på den fælles liste. Modtager = ansvarlig, når navnet/initialerne svarer til en aktiv medarbejder. |
| 49 | **Teknisk valg (#64): læs/ulæst/slet logges ikke** i aktivitetsloggen (det er beskedens tilstand, ikke forretningsdata). Forlængelser logges. | Kan ændres, hvis ejeren ønsker det. |
| 50 | **#80 Koblingsresultat: overskrifter og Excel-eksport.** | ✅ Besluttet af ejeren 23-10-2026 (v1.35.1). Ciscos Line Type `NEW` = ny dækning: kobles ikke, ingen advarsel, blokerer ikke booking. Vinduet viser en sektion pr. årsag med forklaring og linjer; "Eksportér til Excel". Ældre tilbud uden Line Type: gem ny version fra en ny Cisco-fil. |
| 51 | **#82 Søgning i Subscriptions-overblikket finder kun subscriptions i tidsvinduet.** | ✅ **Besluttet af ejeren 23-10-2026:** en søgning i standardvinduet finder subscriptions i alle tidsvinduer (samme regel som Fornyelsesoverblikket), og tal og statuskort følger søgningen. Et bevidst valgt vindue respekteres; Min uge, prognose og konkurrence er uændrede. Versionsplacering godkendt: v1.35.2 (særskilt patch efter v1.35.1). Bygget i særskilt PR. |
| 52 | **#84 Forsiden tager over 20 sekunder.** | ✅ **Besluttet af ejeren 23-10-2026:** trin 1 (måling) og trin 2 (rettelse) som v1.35.3. Rettet uden at ændre tal: PMC-arkets liste hentes først, når PMC-siden eller Indstillinger åbnes; forsiden springer PMC-gennemløbet og EA-opslaget over alle Cisco-linjer over, når Fornyelsesoverblikket bruges; linjer uden tilbud og kurv springer koblingsopslaget over. Målet (hovedindhold 2 sek., hele forsiden 5 sek.) er et mål, ikke en garanti. Ikke rettet her (forslag): daglig sikkerhedskopi ved første opstart (ca. 40 sek. ved 1,7 GB) og PMC-siden (EA-opslaget køres to gange pr. visning). |
| 53 | **#95 Kundeportal fase B: version, datagrundlag og adgangsenhed.** | ✅ **Besluttet af ejeren 24-10-2026 kl. ca. 06:30:** v1.39.0, efter #75, i to PR'er (B1 model og kunde-API, B2 brugerflade). Datagrundlag: Ciscos data (CCW-R) for de tildelte kundekonti; intet ekstra filter på Atea-leverance i fase B (afgøres før en eventuel kundepilot). Adgang pr. Cisco-kundekonto, valgt aktivt; GU'en giver aldrig adgang, og nye konti tilføjes ikke af sig selv. Flere kundebrugere under samme GU med hver sine konti. EA kun via subscription-ID på en tildelt konto (kun rigtige aftaler, ikke demo). Faste rammer: ingen "Fornyelse booket" eller booket ny slutdato for kunden (først med #88); kun opdigtede kundebrugere; loggen gemmer kun ID'er; "sidst set i Ciscos data". Kundens selvadministration er ikke en del af fase B. |
| 54 | **#95: kun "Vis som kunde" i kundekartoteket.** | ✅ **Besluttet af ejeren 24-10-2026 kl. 06:30:** interne brugere ser kundevisningen kun via "Vis som kunde" i kundekartoteket – ingen særskilt portal-adresse, intet kundelogin og ingen menupunkter andre steder. Det viste er serverens kundesvar for den valgte kundebruger; det kræver den nye ret og logges. Fase C (rigtigt kundelogin) planlægges særskilt med IT. |
| 55 | **#95: flyttede konti.** | ✅ **Besluttet af ejeren 24-10-2026 kl. 06:50:** en kundebruger flyttes ikke med til en ny Cisco GU; skifter kundens GU, oprettes en ny kundebruger. En tildelt konto, der i Ciscos data ligger under en anden GU end kundens eller under flere GU'er, giver ingen adgang ("i bero"), indtil kontoen igen ligger under kundens GU, eller adgangen fjernes. Ingen "bekræft" på tværs af GU'er. |
| 56 | **#95: kontakt på kundens forside.** | ✅ **Besluttet af ejeren 24-10-2026 kl. 06:52:** kunden ser en fælles teamadresse – aldrig en navngiven medarbejder. Sættes af en medarbejder med retten "Kundeportal"; kræver gyldig adresse og årsag og logges. Uden indstilling er kontakten tom. |
| 57 | **Teknisk valg (#95 B1): "Vis som kunde" logges højst én gang pr. 10 minutter** pr. medarbejder og kundebruger, så filtrering og bladring ikke fylder loggen. Kundeportalens ret er en særskilt ret (følger ikke Renewal-rollen); administrator har den altid. | Kan ændres, hvis ejeren ønsker det. |
| 58 | **Teknisk valg (#95 B1, review AFL-97-1): dækning og kontaktlog.** En Cisco-periode med kendt start efter i dag vises for kunden som **"Ikke startet"** (ikke "Dækket"); mangler startdatoen, vurderes kun på slutdatoen. Tællerne "udløber inden for 30/60/90/180 dage" følger fortsat slutdatoen. Ingen bookingoplysninger (#88). Ændring af kundeportalens kontakt logges med tid, person og årsag, men **uden** adresserne ("sat/ikke sat" → "ændret"); den aktuelle adresse står kun i indstillingen. | Kundeteksten "Ikke startet" kan ændres, hvis ejeren ønsker en anden formulering. |
| 59 | **Teknisk valg (#95 B2): brugerfladen.** Kundeportalen er en fane **"Kundeportal"** i kundekartoteket – kun for en Cisco-koncern (GU) og kun for profiler med retten "Kundeportal" (se: "Vis som kunde"; rette: opret, adgang, tilbagekald, kontakt). Ingen menupunkter andre steder. "Vis som kunde" åbner en dialog med serverens kundesvar (tal, filtre, enheder, enhedsopslag, EA, kontakt) og et gult bånd, der viser, at det er en forhåndsvisning. Adgang: vælg konti → "Vis ændringen" → årsag → "Gem adgang". Udseende: programmets nuværende stil og Atea-tokens; **logoet er en pladsholder – brandet er ikke valideret**. | Skærmforslagene hos ejeren er brugt som retning, ikke som godkendt design. |

## Fornyelsesarbejdsgang (ejerens roadmap 22-10-2026)

Alle 10 funktioner er gemt i `ROADMAP.md`. Første fase (retning): 1, 2, 3, 6, 9 og 10. Senere: 4, 5, 7 og 8.

| # | Emne | Status / afklaring |
|---|---|---|
| 38 | **Etape 1 – fælles aktivitetslog (v1.30.0, #28).** | Besluttet af ejeren 22-10-2026: (1) kun administratoren ser hele loggen; historikken (🕘) på en linje, subscription eller et tilbud følger se-rettigheden. (2) Intet slettes, før Atea fastsætter en opbevaringstid. Kontaktpersoners navn og e-mail logges ikke. |
| 39 | **Sagsbegrebet.** | Delvist afklaret af ejeren 22-10-2026 (#59): **fornyelseskurven** er mellemleddet før tilbuddet. Forslaget "koncern + udløbsperiode" er ikke valgt, og der er ingen automatisk gruppering efter kunde og periode. Et særskilt sagsbegreb og en datamodel er ikke godkendt. Stadig åbent: hvordan opgaver, kontrolpunkter og risici knyttes til kurv, linje, tilbud eller en eventuel sag. Se afsnittet "Fornyelseskurv". |
| 40 | **Kundeaccept, ordre og ny dækning (punkt 9).** | Delvist afklaret af ejeren 22-10-2026 (#59): kundeaccept og booking er **én samlet registrering**, Tilbud → Booket (Booket-knappen fra v1.28.0). Ingen særskilt registrering af kundeaccept. Stadig åbent: ordre-/SO-reference (afventer Navision-data, TODO 26) og visning af bekræftet ny dækning. |
| 41 | **Fravalgsårsag i målinger.** Roadmappen kræver, at forkert data/dublet adskilles fra reelt tab, og at fravalg ikke fjernes fra nævneren. | ⚠ Uafklaret. Forslag: de eksisterende detaljerede statusser grupperes én gang i `statuses.py` i "reelt tab" (fx Kunden har fravalgt, Anden partner) og "ikke et tab" (fx Linje annulleret). Ejeren og den PMC-ansvarlige kollega skal godkende grupperingen. |
| 42 | **Roller pr. kunde (punkt 6).** | ⚠ Afventer #55. Renewal-ansvarlig, sælger, CSM og EA-specialist er roller på kunden/sagen – ikke adgangsroller. De bruger brugerne fra #55. FocalScope-referencen gemmes som et link/nummer på opgaven. Ingen integration. |
| 43 | **Rækkefølge med PR #56.** | Løst 22-10-2026: #56 er lagt sammen som v1.28.0 (ejerens beslutning), og v1.30.0 er opdateret med `main`. Status og kommentar logges nu i den fælles skrivevej (`renewal.write_c`, `renewal.follow_pmc_row_c`), så flueben, masseændring og tilbud logges ét sted. Fravalg, booking og genvalg fra tilbud logges med tilbuddets reference; genvalg som én hændelse. Booking og genåbning står også på tilbuddet (`quote_booked`, `quote_reopened`); `quote_events` bevares. |

## Beslutninger i v1.28.0 – #50 (22-10-2026)

- Gemt Renewal-tilbud: tilvalgte linjer er I gang (afledt – ingen status skrives); ~~fravalgte får "Kunden har fravalgt"~~
  (**erstattet 24-10-2026, #74/v1.37.0:** fravalget er foreløbigt og bliver Fravalgt ved booking – se "Foreløbigt fravalg").
- Booket: én serverhandling bag knappen i oversigten og knappen i tilbuddet. Kun sikkert koblede, tilvalgte linjer bliver
  Booket for den aktuelle periode. Overlap med andre tilbud kræver aktiv bekræftelse. Tilbuddet får status Godkendt.
- Genåbn: alle med redigeringsadgang til Renewal tilbud. Linjerne beholder Booket; ændring sker i Fornyelsesoverblikket.
- Ansvarlig (ejerens beslutning 22-10-2026): tilbuddets ansvarlige kun som sidste udvej efter PMC, samme Cisco-konto,
  samme koncern og kundekartotek. Eksisterende ansvarlige bevares. Tomme ansvarlige må udfyldes fra eksisterende, sikkert
  koblede tilbud ved opdateringen.
- Tilbuddets periode = linjens slutdato hos Cisco, da tilbuddet blev gemt. Kun nyeste version uden for papirkurven tæller.
- Ingen automatisk engangsoverførsel af eksisterende tilbuds fravalg eller booking (ejerens beslutning 22-10-2026).
  Fravalg kræver gem; booking kræver aktiv handling.
- Booking sætter tilbudsstatus til Godkendt (ejerens beslutning 22-10-2026).
- Versionsplan (ejerens beslutning 22-10-2026): v1.28.0 = #50/PR #56, v1.29.0 = Mac/PR #53, v1.30.0 = aktivitetslog/PR #57.
  Mac-testpakkerne "v1.28.0"/"v1.28.1" var testpakker, ikke udgivelser.

## Fornyelseskurv – #59 (ejerens afklaring 22-10-2026)

Kun krav. Ingen implementering, datamodel eller version godkendt. Detaljer, genbrug og konflikter: `ROADMAP.md` →
"Fornyelseskurv før CCWR og tilbud".

- **Navn:** ~~fornyelseskurv (kan omdøbes senere). "Gentegningskladde" = kun Navisions nummer~~ – erstattet 23-10-2026 (#73, se "Gentegningskladde – #73"); "Kladde" = kun tilbudsstatus.
  Kurven er en ny, selvstændig ting – ikke et tilbud med status Kladde.
- **Nummer:** `FK-` + fem cifre, fx `FK-12345` (ejerens beslutning 22-10-2026).
- Kunder findes via enheder med udløb i en valgt periode; på kunden kan perioden udvides og flere enheder vælges.
  Linjerne markeres i oversigten → knappen **"Flyt til fornyelseskurv"**.
- Forskellige start- og udløbsdatoer i samme kurv; ingen automatisk afgrænsning efter måned, kvartal eller dato. Kurven
  vises på linjerne, også før der er et tilbudsnummer, og regnes ikke som sendt tilbud.
- **Status (ejerens beslutning 22-10-2026):** en kurvlinje tæller som I gang, også før der er et tilbud, og viser sin kurv.
  Ikke "Tilbud sendt". Eksisterende statusforrang bevares.
- **Flere kurve (ejerens beslutning 22-10-2026):** tilladt. Gul ⚠; ved musen over: "Linjen ligger også i fornyelseskurv
  FK-12345 og FK-12346." Flytning fjerner fortsat linjen fra den oprindelige kurv.
- **Kundeaccept og booking (ejerens beslutning 22-10-2026):** én samlet registrering, Tilbud → Booket. Ingen særskilt
  kundeaccept (besvarer TODO 40).
- Arbejdsgang: kurv → CCWR (konfiguration, pris, evt. fælles udløbsdato) → Cisco-quoten eksporteres og importeres i
  samme kurv og sammenholdes → tilbud → godkendelse og booking → eksisterende Navision-/Excel-eksport → faktura.
  Ingen beslutning om integration med CCWR.
- GU = samlet overblik; tilbud og faktura knyttes til Navision-debitornummer og kundenavn. Flere kurve/tilbud pr. GU.
  Valgfri opdeling pr. kundekonto uden dubletter. Debitornummer vælges pr. tilbud. Ingen antagelse om én-til-én mellem GU,
  Cisco-kundekonto og debitor. Navision-debitornummer og kundenavn er det besluttede grundlag for tilbud og faktura.
  **Stadig åbent:** om QS-filen indeholder debitoroplysningerne og koblingen – undersøges under #58.
- Afsluttet fornyelse bevares med kurv, tilbud og historik; ny udløbsdato flytter den ikke. Næste udløb = ny kurv.
- Sagsbegreb er fortsat uafklaret. Automatisk gruppering efter kunde + periode er **ikke** valgt som grundlag for kurve
  (se TODO 39).
- **Ejerens spørgsmål (a)–(e) er besvaret 22-10-2026** (se ovenfor). Tilbage står kun undersøgelsen af debitorkilden (#58).

## P2 – derefter

| # | Opgave | Status / afklaring |
|---|---|---|
| 5 | **v1.22.0 – Subscriptions-overblik:** samme model som Fornyelsesoverblik. Ciscos subscription-data er hoveddata, krydstjekkes mod teamets subscription-Excel (ansvarlig, status, notice) på Subscription ID. Samme regel: Excel vinder, tom celle overskriver ikke. **Besluttet 21-10-2026:** placering efter **Renewal Date** (mangler den: End Date) – samme regel som Subscriptions-modulet i dag; samme 12-måneders vindue som Fornyelsesoverblikket (FYRR/PYRR); subscriptions tæller med i Min uge. Fristen "Subscription End of Change/Renew Date" vises som ekstra kolonne og mærke (fx "Frist om 12 dage"), men afgør ikke placeringen. | Bygget i v1.22.0: tidsvindue efter Renewal Date (ellers End Date) med kort pr. vindue, frist som mærke under Renewal Date, subscriptions i Min uge (prognose, kvartaler, konkurrence – som antal). Kundekartoteket viser stadig alle subscriptions. |
| 6 | **Cisco CX Audit – MVP (CX-1 til CX-6b):** aktør "bruger på denne pc", central append-only aktivitetslog med hash-kæde, logning af ændringer der i dag overskrives (tilbud, PMC, subscriptions, EA, kundekort, importer), fast hændelseskatalog, eksportlog, historik-faner. | ⚠ Uafklaret: planen er ikke godkendt. Hvem må vælges som "bruger på denne pc"? Retention for loggen? |
| 7 | **Cisco EA Team – tilbud som Tilbudsskema:** kundetilbud i samme opsætning som EA-teamets Excel (Suite, Land, Commit Level, pris pr. asset pr. måned, USD+DKK, subtotal pr. Suite), hovedfelter fra Cisco-filen, valgfrit felt "Licenskontakt e-mail", måneder pr. linje, skjul linjer med pris 0. | ⚠ Uafklaret, afventer EA-teamet: dagskurs (ECB) eller fast kurs med buffer? DG 15 % som standard? Skal kunden se månedspris? Kun DKK eller også USD? Hvordan sættes "Pris gældende til"? Excel og/eller PDF? Egen titel på PDF/Excel? |
| 8 | **Atea-design del 3:** tabeller og filtre (D-3), knapper/formularer/modaler (D-4), Atea-ikoner i menu og knapper (D-5). | Planlagt, ikke prioriteret i tid. |
| 9 | **Advarsel når en anden version allerede kører** (port 8765 optaget) i stedet for at programmet lukker uden besked. | ⚠ Uafklaret: foreslået, ikke bestilt. |

## P3 – senere / afventer data

| # | Opgave | Status / afklaring |
|---|---|---|
| 10 | **Fælles database for teamet** (i dag én pr. pc i testfasen) + Entra ID-login, rollebaseret adgang, retention, godkendelse hos Atea IT/security (CX-14 til CX-17). Krav før programmet bliver master. | ⚠ Uafklaret: teknisk løsning og IT-godkendelse. |
| 11 | **Skæringsdato** for, hvornår programmet bliver master for status og kommentar i stedet for PMC-arket. | ⚠ Uafklaret: fastsættes senere af ejeren. |
| 12 | **Navision-data (SP/SØ):** fravalgsregister, sporing af ny instans via salgsordre/PO, debitornr. pr. selskab i kundekartoteket, datakvalitet "Ikke i Navision". | Afventer adgang til Navision-lister. |
| 13 | **CX fase 2 (CX-7 til CX-13):** krav-matrix, manuelle aktiviteter (kontaktet, rykket, eskaleret), at-risk-register, T-90/60/30-opgaver, renewal-sag, KPI-dashboard, CX-auditrapport. | Efter MVP (punkt 6). |
| 14 | **Instans-sporing via "Renewed To Instance"** og anslået årligt Cisco-forbrug pr. EA-type ud fra "Monthly Cost". | ⚠ Uafklaret: foreslået, ikke godkendt. |
| 15 | **EA-forbedringer i EA Opportunity Finder.** | ⚠ Uafklaret: afventer møde med EA-teamet. |
| 16 | **Afprøvning med rigtige data:** kundekartotek ("Ikke koblet"), Under EA, KAM-pakke, konkurrence, valutakurser på brugerens pc, Price Protection fra CCW-R. | Afventer ejerens test. |
| 17 | **Navision-journal og tilbudsvaluta.** | ⚠ Uafklaret. |
| 18 | **Signerede opdateringer** (pakker signeres, så programmet kun installerer godkendte versioner). | Planlagt sammen med punkt 10. |

## Idéer (ikke besluttet)

Ændringsrapport ved ny import · fravalgsårsag og statistik · opfølgningsdato pr. kunde/linje · gemte visninger ·
co-term-beregner · overdragelse ved ferie · datakvalitets-tjek · kundeportal via My Atea (kræver punkt 10).

## Afsluttet (seneste)

| Version | Indhold |
|---|---|
| v1.19.0 | Nyt samlet Fornyelsesoverblik (Cisco Service + Licenser krydstjekket med PMC), "Kræver handling", sammenfoldelig menu, Subscriptions-ark og Cisco Subscriptions, PMC-regel: Excel vinder, tom celle overskriver ikke |
| v1.18.0 | Historik ved Cisco-import, afstemning PMC ↔ Cisco, ny menustruktur |
| v1.17.0 | Cisco EA Team: forenklet tilbudsgenerering |
| v1.16.0 | Udækkede enheder (NEVER COVERED) og sikker import af delvise eksporter |
| v1.15.x | Find enhed, kundekartotek pr. koncern/konto, pakkefejl (assets) rettet |
