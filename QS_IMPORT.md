# QS-import (#66) – feltmapping og adfærd

Status: under gennemgang (PR #69). **Versionsplacering er et forslag (v1.33.0 – efter bookinglåsen #63/PR #68 som v1.32.0)** og er ikke godkendt.
Dette er ikke den fulde PMC-overdragelse (#58, fase 2/3).

## 1. Filgrundlag (verificeret)

QS-filen blev verificeret 22-10-2026 mod overskriftsrækken i en QS-fil fra ejeren. Filen indeholdt kun
overskrifter og ingen datarækker, så der er ikke læst kundedata.

- **Fane:** én synlig fane, `Sheet1`. Programmet afhænger ikke af navnet. Skjulte faner gennemsøges også.
- **Overskrifter:** række 1, 29 kolonner (A–AC).
- **Sammenligning med PMC-arket:** overskrifterne er de samme som i PMC-arkets fane `Data`. Kun teamets egne
  kolonner **"Kommentar"** og **"Status på kunden"** mangler.
- **Datoer:** ingen datarækker var med. Kolonnen `ContractExpirationDate` er formateret som dato (`dd/mm/yyyy`).
  - Programmet læser Excel-datoer (tal) og tekstdatoer som `19-10-2026`, `19/10/2026` og `2026-10-19`, ligesom
    PMC-importen.
  - Ugyldige datoer markeres som fejl i linjen.
- **Tommarkører (#252, ejerens beslutninger 05- og 06-11-2026):** `-`, `--`, `–` og `N/A` (uanset store/små bogstaver og
  mellemrum) betyder en tom celle i alle felter – også datoer, Debitor Nummer, KAM og Tilbuds nr. En markør i et datofelt er
  en manglende dato, ikke en ugyldig. En markør sletter aldrig en gemt værdi. Allerede gemte markører læses som tomme.
- **Debitornummer:** findes ikke i filen fra 22-10-2026. Nyere QS-filer (ejerens tomme kopi 30-10-2026) har kolonnen
  `Debitor Nummer`. Fra v1.44.0 (#185) gemmes den som særskilt QS-felt, når den findes. Den kræves ikke, og der bygges
  ingen debitorkobling (afventer #58).

### Genkendelse

PMC-arket og QS-filen bruger samme felt. Filnavnet bruges ikke til at genkende filtypen.

| Filen har … | Læses som |
|---|---|
| fanen `Data` med "Kommentar" eller "Status på kunden" | **PMC-ark** – uændret som i dag |
| præcis én fane med QS-kendetegnene i række 1 og uden PMC-kolonnerne | **QS-fil** – forhåndsvisning først |
| flere faner med QS-kendetegnene | afvises med forklaring |
| alt andet | sendes uændret til PMC-importen, som giver sine egne fejlbeskeder |

QS-kendetegnene er overskrifterne Servicetilstand, [D Item Name], SerieNummer, InstansId, [D Item End Date], Service Ansvarlig, KAM og Tilbuds nr.

**Ændret adfærd:** en fane `Data` uden "Kommentar" og "Status på kunden" blev før læst som PMC-ark. Nu læses den
som QS-fil. Det forhindrer, at en QS-fil, der er gemt med fanenavnet Data, erstatter PMC-snapshottet.

## 2. Feltmapping

"Bruges" betyder, at feltet påvirker noget uden for QS-lageret. Alle felter gemmes som de står i filen.

| Kolonne | Internt navn | Bruges | Bemærkning |
|---|---|---|---|
| TableName | source_table | nej | Betydningen er ikke verificeret |
| [D Install-Site Global Name] | site_global | nej | Kun visning. Bruges aldrig til match |
| D Install-Site Name | site | nej | Kun visning |
| Architecture | architecture | nej | |
| Servicetilstand | selection | **konflikt** | PMC-arket gælder i testfasen (afsnit 4) |
| [D Item Name] | product | match | Sammen med serienummer, når instansnummer mangler |
| SerieNummer | serial | match | |
| InstansId | instance | match | Foretrukken nøgle |
| D Service Level | service | nej | |
| [D End of Support Date] | eos_date | nej | Datokontrol |
| [D Item Begin Date] | begin_date | nej | Datokontrol |
| [D Item End Date] | d_item_end | **periode** | Skal ligge højst 30 dage fra Ciscos slutdato |
| [N Item End Date] | n_item_end | nej | Datokontrol |
| Expiration Month | exp_month | nej | |
| Quantity | quantity | nej | |
| [Adjusted Opportunity] | adj_opportunity | nej | **USD** (ejerens afklaring: $ = USD). Vises som "Adj. Opportunity (USD)". Det er **ikke** listepris og indgår ikke i værdi, mål eller prognoser |
| [Adjusted Include in Calcs] | include_calcs | nej | |
| [Adjusted Renewal Status] | renewal_status | nej | |
| OTRR Renewed Status | otrr_status | nej | |
| OTRR Adjusted Renewed | otrr_adjusted | nej | |
| Look-Up Customer Name | lookup_customer | nej | Kun visning |
| Debitor Navn | debitor_name | nej | Kun visning. Bruges aldrig til match |
| Debitor Nummer | debitor_no | nej | #185 (v1.44.0): særskilt QS-kildefelt pr. linje. Kræves ikke. Bruges aldrig til match eller kundekobling. Tom celle sletter ikke et gemt nummer; ændringer står i `qs_field_log` |
| KoncernRelation eller SP_KoncernRelation | koncern_rel | nej | #295: debitornummeret på Navisions koncernrelation (tom = ingen). Registreres pr. debitor og giver kun forslag på kundekortet. v1.59.3: begge navne genkendes; står begge i filen, bruges navnet uden SP_ |
| Spærret eller SP_Spærret | blocked | nej | #295: kun oplysning. v1.59.3: "Nej", tom og "N/A" = ikke spærret; alt andet (fx "Alle") = spærret. Begge navne genkendes |
| Service Ansvarlig | owner | **ja** | Serviceansvarlig på sikkert matchede linjer |
| KAM | kam | **ja** | KAM-pakke og EA Finder på sikkert matchede linjer |
| Tilbuds nr. | offer | reference | Særskilt QS-reference med historik. Oprindelsen (Navision) er ikke verificeret |
| Status | qs_status | nej | Betydningen er ikke verificeret. Bruges **aldrig** som status |
| Beskrivelse | description | nej | |
| ContractExpirationDate | contract_expiry | nej | Datokontrol |
| Line Cancelled | cancelled | nej | |
| SP_MainContractNo | main_no | nej | #295 B1: hovedkontraktens nummer (tekst – foranstillede nuller bevares). Kolonnen Hovedkontrakt, søgning og kundekortets opdeling |
| SP_MainContractBilltoCustomerNo | main_billto | nej | #295 B1: Faktureres til (tekst) |
| SP_MainContractStartingDate | main_start | nej | #295 B1: startdato (Excel-dato eller dd/mm/åååå). En ulæselig dato gør ikke linjen ugyldig; den bruges blot ikke |
| SP_MainContractExpirationDate | main_expiry | nej | #295 B1: udløb – hører til linjen (kan være forskellig på samme kontrakt), kun oplysning |
| SP_MainContractChangeStatus | main_status | nej | #295 B1: Ændringsstatus. "Åben" = åben hovedkontrakt (afklaret 12-11-2026) |

**Hovedkontrakten (#295 afsnit B, B1).** De fem `SP_MainContract…`-kolonner er ikke krævet; uden dem virker alt som før.
- Første gang en gemt QS-linje får et hovedkontraktfelt (linjens seneste import havde ikke kolonnen), tæller det ikke som
  "ændret" i forhåndsvisningen. En senere ændring tæller. En tom celle sletter ikke en gemt værdi (som for alle QS-felter).
- Rækker med samme enhed og forskellig hovedkontrakt i filen bliver ikke en konflikt; den gemte linje får ingen hovedkontrakt.
- En Cisco-linje får hovedkontrakten fra den QS-linje, den er sikkert koblet til – aldrig ud fra navn eller debitornummer.
- Kontraktens startdato, Faktureres til og Ændringsstatus regnes af QS-linjerne i den nyeste import. Står der forskellige værdier
  for samme kontrakt, bruges feltet ikke. Nyeste = blandt de åbne den seneste startdato, ved samme startdato det højeste nummer.
  Reglen står kun i `hovedkontrakt.py`.

QS-filen har ingen kolonne med listepris. Der er derfor intet at forveksle i QS-filen. Programmet bruger dog i dag
PMC-arkets `[Adjusted Opportunity]` som "listepris" i værdi og anslået listepris (se afsnit 7).

## 3. Matchning og perioder

Kundenavn bruges aldrig. Programmet gætter ikke, og en usikker linje vises frem for at blive koblet til den første
og bedste række.

| Tilstand | Hvornår | Virkning |
|---|---|---|
| Sikkert matchet | Instansnummeret findes præcis én gang hos Cisco (eller serie + produkt, hvis instans mangler), og QS' slutdato ligger højst 30 dage fra Ciscos | Ansvarlig og KAM fra QS. Tilbudsnr. som reference |
| Kræver afklaring: modstridende numre (instans ↔ serie) | Instansnummeret peger på én Cisco-linje, men QS' serienummer er et andet end Cisco-linjens – eller Cisco-linjen har intet serienummer, og serie + produkt peger på en anden linje. Et serienummer, der ikke findes hos Cisco, er ingen modstrid | Ingen |
| Kun i QS – ikke afstemt | Nummeret findes ikke i Ciscos seneste data | Ingen. Tæller ikke i mål, prognoser eller booking. Gemmes til senere match |
| Kræver afklaring: flere mulige | Flere Cisco-linjer, eller flere QS-linjer på samme Cisco-linje | Ingen |
| Kræver afklaring: modstridende numre | Instansnummeret er ukendt, men serienummeret findes med et andet instansnummer – eller instans passer og serie ikke | Ingen. Ingen automatisk kobling |
| Kræver afklaring: anden periode | Slutdatoerne ligger mere end 30 dage fra hinanden | Ingen |
| Kræver afklaring: slutdato mangler | QS eller Cisco har ingen slutdato | Ingen |
| Fejl i linjen | Ugyldig dato, eller hverken instans- eller serienummer | Ingen |

- **Grupper i filen** (#253 + #254, regler R1–R7, ejerens beslutninger 05- og 06-11-2026): en gruppe er rækker
  med samme enhed (instansnummer, ellers serienummer + produkt) og samme [D Item End Date]. Datoer sammenlignes som
  datoer (2027-01-31 = 31-01-2027). Gruppenøglen og den gemte linjes nøgle er uændrede. Fire slags (`qs.groups`; den fjerde fra v1.63.0):
  - **Ens gentagelse:** alle felter ens → tælles som én QS-linje.
  - **Architecture-opdeling:** kun Architecture, Quantity, [Adjusted Opportunity] og OTRR Adjusted Renewed er forskellige
    (listen står ét sted: `qs.SPLIT_VARY`), hver række har en udfyldt Architecture – samme Architecture må stå flere gange
    (v1.55.2, ejerens beslutning 08-11-2026) – og Quantity/[Adjusted Opportunity] kan læses som tal → én samlet QS-linje. Quantity og [Adjusted Opportunity] er summen af delrækkerne (eksakte decimaltal; antal
    decimaler = den delrække med flest; regnet med egen præcision, så intet afrundes). Architecture sættes ikke på den
    samlede linje (ingen række vælges). OTRR Adjusted Renewed lægges ikke sammen: den samlede linje får en tom værdi (som
    overskriver intet gemt), og hver delrække beholder sin egen (`qs.SPLIT_KEEP`). Delrækkerne gemmes uændret i `qs_line_parts`.
    Teknisk grænse (`qs.NUM_DIGITS`, review AFL-268-2): et tal med flere end 30 cifre før eller efter kommaet (fx 1e400)
    lægges ikke sammen – gruppen bliver en konflikt med årsagen "… er for stort eller har for mange decimaler …", og resten
    af filen behandles som normalt.
  - **Tilbudsalternativer** (v1.63.0, ejerens beslutninger B1 og B3 17-11-2026, krav T1–T8): kun Tilbuds nr., Beskrivelse og
    Status (listen står ét sted: `qs.OFFER_VARY`) – og eventuelt Architecture-felterne inden for et tilbud – er forskellige.
    Rækker med samme Tilbuds nr., Beskrivelse og Status er ét alternativ (tomme felter er også et alternativ, B3; tommarkører
    er tomme, #252). Hvert alternativ følger de uændrede regler for ens gentagelse og Architecture-opdeling; summen regnes kun
    inden for alternativet. Gruppen bliver én QS-linje med den hidtidige nøgle: tilbudsfelterne er tomme på linjen (intet
    vælges; en tom værdi overskriver intet gemt), og Quantity/[Adjusted Opportunity] står én gang, når de er ens i alle
    alternativer – ellers kun på alternativerne. Antal og beløb lægges aldrig sammen på tværs. Alle rækker gemmes som delrækker
    med alternativnummer og tilbudsfelter. Fejler ét alternativ opdelingsreglen (fx tom Architecture), er hele gruppen en
    konflikt. Et ændret antal alternativer ved en ny import tæller ikke som "ændret" (afsnit 15.1). QS-tilbudsnr. giver som før
    ingen status, "Tilbud sendt", booking eller bookinglås.
  - **Konflikt:** alt andet (fx forskellig TableName, ansvarlig, KAM, Servicetilstand, startdato,
    [N Item End Date], fornyelsesstatus, Line Cancelled eller debitornummer, tom Architecture, eller et
    antal/beløb, der ikke kan læses som tal eller er uden for grænsen). Gruppen gemmes ikke og giver ingen ansvarlig eller KAM. Forhåndsvisningen
    viser rækkenumrene, nøglen, årsagen og kun de felter, der er forskellige. Er et tilbudsfelt også forskelligt, står det
    efter årsagsfelterne uden "Årsag" (v1.63.0).
  - At Quantity summerer til 1, beviser intet og bruges ikke som kontrol (R3). PYRR og FYRR med hver sin slutdato er to
    grupper og to linjer – ingen sum på tværs (R6). Samme slutdato under PYRR og FYRR er en konflikt.
  - Mangler kolonnen Architecture i filen, kan rækker med samme enhed og slutdato ikke lægges sammen og står som konflikter.
- **Matchningen regnes ud på ny** mod Ciscos aktuelle data, hver gang overblikket bygges. En ny Cisco-fornyelse
  gør derfor den gamle QS-linje "anden periode".
- **En QS-fil til den nye fornyelse** bliver en ny QS-linje. Den gamle bevares.

### Licenser med nyt instansnummer

Et nyt instansnummer uden dokumenteret forbindelse vises som "Kun i QS" eller "modstridende numre".
Gammel historik bevares, og status og kommentar overføres ikke.

Hvad programmet ved om en gammel/ny-relation i CCW-R:

- **I eksporten:** CCW-R-importen gemmer alle eksportens kolonner (rå række). Programmet læser i dag kolonnerne
  "Renewed To …" og "Replacement Instance Number" (`history.renewed_to`), men kun til signalet "Kræver handling" og
  til historikken.
- **Ikke verificeret:**
  - om kolonnerne findes i teamets aktuelle Custom Report
  - om de udfyldes, når en licens gentegnes
- **Brugerfladen:** hvad CCW-R viser i brugerfladen, er ikke undersøgt. Der findes intet eksempel.
- **Automatisk sammenkobling:** bygges ikke, før relationen er verificeret med et eksempel.

## 4. Kildeprioritet (ejerens beslutninger 22-10-2026)

| Felt | Regel |
|---|---|
| **Serviceansvarlig** | QS sætter den sikkert matchede Cisco-linjes ansvarlig (kilde "QS"), også over PMC-arket. Det gælder uanset om PMC-arket eller QS-filen indlæses først. Tom QS-celle ændrer intet. Udledt ansvarlig (konto/koncern/kundekartotek) og tilbudsansvarlig ("sidste udvej") gælder fortsat for linjer uden ansvarlig. Tilbud og kurve beholder deres egne ansvarlige og ændres aldrig – overdragelse sker manuelt |
| **KAM** | QS' KAM bruges i KAM-pakken og EA Finder for sikkert matchede linjer – bundet til den matchede Cisco-linjes identitet (`qs.kam_map`: ident → KAM). Et delt serienummer fører aldrig KAM videre til en anden instans. Tom celle ændrer intet (PMC-arkets KAM bruges). Tilbud og kurve ændres ikke |
| **Tilbudsnr.** | Gemmes kun som QS-reference på QS-linjen. Ændringer logges (tidligere numre kan spores). Bruges aldrig af `statuses.classify` – giver ikke "Tilbud sendt", I gang, booking eller bookinglås. PMC-arkets tilbudsnr. og tilbudskoblingerne er uændrede |
| **Servicetilstand** | PMC-arket gælder i testfasen (`navstate` læser fortsat kun PMC). Begge har en værdi, og de er forskellige: **uenighed**, vist med begge værdier og begge importdatoer. QS siger Fravalgt, og PMC-arket har ingen værdi: **kræver afklaring**, og QS-værdien bruges ikke. Tom QS-celle ophæver aldrig Fravalgt |
| **Status / kommentar** | QS-filen har dem ikke. QS skriver aldrig status, kommentar, `pmc_edits`, `field_overrides` eller `renewal_edits` |
| **Kun i QS** | Kommer ikke i Fornyelsesoverblikket og tæller derfor ikke i antal, værdi, kort, mål, prognoser eller booking |

### Arbejdsgang til aktiv afklaring af Servicetilstand (beskrevet – ikke bygget)

Forslag til et senere trin:

1. Under QS-data vælger man "Servicetilstand: uenighed med PMC / Fravalgt kun i QS".
2. En bruger med ret til at rette i Fornyelsesoverblikket vælger for én linje:
   - "Behold PMC-arkets værdi" (markeres som afklaret), eller
   - "Brug QS-værdien" (kræver en årsag).
3. Valget gemmes pr. linje og fornyelsesperiode og skrives i aktivitetsloggen med person, tid, begge værdier og årsag.
4. Valget gælder kun den aktuelle fornyelse. En ny Cisco-periode kræver et nyt valg.
5. Fravalg fra QS bruges aldrig automatisk.

Indtil da er PMC-arket det eneste, der kan gøre en linje Fravalgt.

## 5. Lager, forhåndsvisning, backup og rollback

- **Tabeller** (`qs.py`):
  - `qs_imports`: fil, SHA-256, tid, person, antal
  - `qs_lines`: én linje pr. enhed og fornyelse, med seneste ikke-tomme værdier
  - `qs_field_log`: feltændringer mellem importer
  - `qs_stage`: midlertidig forhåndsvisning, slettes efter 2 timer
  - `qs_line_parts` (#253): delrækkerne i en Architecture-opdeling pr. import (filens rækkenummer, Architecture,
    Quantity, [Adjusted Opportunity], OTRR Adjusted Renewed (fra v1.55.2, kolonnen tilføjes i `qs._setup`), TableName), koblet til den samlede linje.
    Fra v1.63.0 også alle rækker i en gruppe med tilbudsalternativer med alternativnummer (`alt_no`), Tilbuds nr., Beskrivelse
    og Status (`qs.OFFER_PART_FIELDS`, kolonnerne tilføjes i `qs._setup`; ældre delrækker får tomme værdier). Summen regnes altid kun af delrækkerne
    i den nyeste fil – aldrig oven i en tidligere import (R5). En ændret sum logges som en almindelig feltændring.
- **Kan ikke slettes:** `qs_lines`, `qs_imports`, `qs_field_log` og `qs_line_parts` beskyttes af databasetriggere.
  `qs_field_log` og `qs_line_parts` kan heller ikke ændres.
- **Kildeadskillelse:** QS-importen skriver aldrig i PMC-, Cisco-, status-, tilbuds- eller kurvtabellerne.
  `pmc.save_import` er uændret.
- **Forhåndsvisning:** viser nye, ændrede, uændrede, matchede, Kun i QS, kræver afklaring, fejl,
  ændret ansvarlig, KAM og tilbudsnr., Servicetilstand-uenighed og gemte linjer, der ikke er i filen. Der vises
  eksempler med før og efter. Samme fil igen giver 0 nye og 0 ændrede.
  - **Samme enhed og slutdato i flere rækker** (#253 + #254): rækker og grupper for ens gentagelser,
    Architecture-opdelinger, tilbudsalternativer (v1.63.0: gruppekort med én række pr. alternativ og fodrækken "QS-linjen")
    og konflikter, regnestykket (rækker i filen → QS-linjer) og gruppekort med 25 grupper ad
    gangen. "Vis 25 grupper mere" (`/api/qs/groups`, kun administrator) læser den gemte forhåndsvisning og skriver intet.
    Tallene i forhåndsvisningen = det, der gemmes (samme funktion). En forhåndsvisning lavet af en ældre udgave af
    programmet (uden den rigtige beregningsmarkør `qs.CALC`) afvises ved Gem og "Vis flere" – indlæs filen igen.
  - "Anden fornyelsesperiode end Ciscos nuværende" (ejerens ja 06-11-2026, kun tekst): eksemplerne forklarer
    "Tidligere fornyelse (PYRR): QS <dato> · Cisco <dato>." / "Senere fornyelse (FYRR): …". Tilstand og tal er uændrede.
- **Forældet forhåndsvisning:**
  - Bekræftelsen sammenligner en kontrolnøgle inde i skrivelåsen.
  - Nøglen dækker QS-lageret, PMC-import, CCW-R-import og overblikkets udgave.
  - Er noget ændret, afvises bekræftelsen (HTTP 409), og intet skrives.
- **Backup:** serveren laver en sikkerhedskopi af databasen lige før bekræftelsen. Lykkes den ikke, stoppes
  importen.
- **Atomisk:** QS-linjer, feltændringer, importen og hændelsen `import_qs` i aktivitetsloggen skrives i én
  transaktion. Fejler noget, rulles alt tilbage. Hændelsen indeholder antal og SHA-256, ikke kundenavne.
- **Rollback af en gennemført import:** gendan sikkerhedskopien fra lige før importen.
  - Der er ingen "fortryd"-knap.
  - En QS-import ændrer kun QS-lageret, ansvarlig/KAM-visningen og ikke status. En forkert fil kan derfor også
    rettes ved at indlæse den rigtige fil.
- **Migration:**
  - nye tabeller (`CREATE TABLE IF NOT EXISTS`)
  - ny kolonne `qs_id` i den afledte tabel `renewal_rows` (bygges om én gang, fingeraftryk v8)
  - eksisterende data ændres ikke

## 6. Rettigheder og visning

- **Indlæsning og bekræftelse:** kræver administrator, som PMC- og CCW-R-import i dag.
- **QS-oversigt og linjeoplysninger:** kræver se-ret til Fornyelsesoverblikket.
- **Visning:**
  - Indstillinger → Data og import: feltet "PMC-ark eller QS-fil" og blokken "QS-data (testfase)" med importoplysninger
    og links med antal (Uenig med PMC / Kræver afklaring / Kun i QS / Sikkert matchet), der åbner QS-listen
  - Fornyelsesoverblik → QS-liste (#214, v1.46.0): alle QS-linjer med matchtilstand og forklaring, søgning, filtre,
    sortering og kolonnevalg pr. profil. Kun visning – samme matchregler som importen
    - Samlede linjer (#253, designspec afsnit 8): mærket "Samlet af N delrækker" og "Vis delrækker" i Matchtilstand.
      Delrækkerne fra linjens seneste import foldes ud under rækken med "Sum på QS-linjen"; delrækker fra tidligere
      importer kan vises til sporbarhed og tæller ikke med i summen (`qs.line_parts`, `GET /api/qs/parts`, se-ret til
      Fornyelsesoverblikket, kun læsning). Quantity og Adjusted Opportunity viser summen med "sum af N"; Architecture viser
      "Opdelt på N" og har filterværdien "Opdelt på flere" (`qs.SPLIT_LABEL`). Tilvalgskolonnen "Delrækker" (1 for en
      almindelig linje). Importlinjen: "… · N linjer · heraf M samlet af flere delrækker" (QS-linjer i den seneste import).
      Nøgletallene er uændrede.
    - Forklaringen for anden fornyelsesperiode: "Tidligere fornyelse (PYRR): QS <dato> · Cisco <dato>. Tæller ikke med." /
      "Senere fornyelse (…)" (ejerens ja 06-11-2026 – kun tekst).
  - Datakilder: PMC-arket og QS-filen vises hver for sig
  - Linjens historik i Fornyelsesoverblikket: QS-ansvarlig, KAM, QS-tilbudsnr. (kun reference), Servicetilstand
    i QS og tidligere QS-værdier

## 7. Kendte begrænsninger og åbne punkter

1. **Datarækker:** ingen ægte eller anonymiserede QS-datarækker er set. Datoformater, beløbsformat og om samme
   instans kan stå flere gange, er derfor testet med opdigtede rækker i samme format som PMC-arket.
2. **Ubrugte kolonner:** betydningen af kolonnerne `Status` og `TableName` i QS er ikke verificeret. De gemmes,
   men bruges ikke.
3. **Ingen debitorkobling** (#58). Debitornummeret gemmes fra v1.44.0 (#185), men bruges ikke til kobling.
4. **Ingen automatisk sammenkobling af licenser** med nyt instansnummer.
5. **Afklaring af Servicetilstand:** arbejdsgangen i afsnit 4 er beskrevet, men ikke bygget.
6. **Ordet "listepris":** programmet kalder i dag PMC-arkets `[Adjusted Opportunity]` "listepris" (værdi,
   anslået listepris og PMC-dashboard med "kildevaluta ikke verificeret"). Ejeren har afklaret $ = USD og ønsker
   listepris og Adjusted Opportunity holdt adskilt. Det er ikke ændret her, men bør afklares særskilt.
