# Fornyelseskurv del 1 (v1.31.0) – forslag til løsning

**Status (opdateret 22-10-2026 aften):** Issue #59. Krav, versionsplacering og opdeling i leverancer er godkendt af
ejeren. Det samlede løsningsforslag er **ikke** godkendt.

| Leverance | Indhold | Status |
|---|---|---|
| 1 – grundfunktioner | Kurve og kurvtilknytninger med periodeanker, opret via "Flyt til fornyelseskurv", `FK-00001`…, liste og kurvside, tilføj/fjern/flyt (ingen forvalgte kilder, opsummering), afledt I gang med statusforrang, gul ⚠, rettigheder, aktivitetslog i samme transaktion, tidligere periode bevares | **Kodning godkendt 22-10-2026** – kode-PR #65 til gennemgang (ikke lagt sammen, ikke pakket) |
| 2 – afslut, annullér, genåbn | Afsnit 3.4 og 3.4a | Krav besluttet – issue #62. **Løsningsforslag i 3.4a** – skal gennemgås |
| 3 – bookinglås, manuel Booket med årsag, alle linjer fravalgt | Afsnit 3.6 | Krav besluttet – issue #63. Løsning og version skal gennemgås |
| 4 – behandlingsfrist, forlængelse og notifikationer | Afsnit 3.2 | Krav besluttet – issue #64 (tre kalendermåneder). Løsning og version skal gennemgås |
| Del 2 – Cisco-quoteimport og tilbud fra kurven | – | Foreslået v1.32.0, ikke godkendt |

**Hvad står hvor:**
- **Beslutning** = ejeren har besluttet det.
- **Forslag** = Claudes forslag, som ejeren skal godkende.
- Åbne punkter står samlet i afsnit 10.

---

## 1. Kort fortalt

- En **fornyelseskurv** er en navngivet samling linjer fra Fornyelsesoverblikket med eget nummer, fx `FK-00042`.
- **Oprettelse:** man markerer linjer i overblikket og trykker **Flyt til fornyelseskurv**. Derefter vælges en ny eller en åben kurv.
- **I gang:** en linje tæller som I gang via kurven, så længe kurven er åben, og der ikke er en stærkere status. Fra leverance 4 gælder det kun indtil behandlingsfristen (regnet fra den dag, linjen blev lagt i kurven – længden, se 3.2).
- **Ingen status:** kurven **skriver aldrig en status**. Fjern, flyt, afslut og annullér er aldrig et kundefravalg.
- **Låsning:** **den første booking låser linjen** for fornyelsesperioden. Et andet tilbud kan ikke bookes med samme linje.
- **Intet slettes:** en kurv slettes aldrig, og numre genbruges aldrig. Alt står i aktivitetsloggen.

## 2. Skærmbilleder

Skitserne bruger opdigtede data. Billederne ligger i `docs/fornyelseskurv/`.

**A. Fornyelsesoverblikket**
- **Ny knap:** **🧺 Flyt til fornyelseskurv** står ved de markerede linjer.
- **Kurvnummer på linjen:** står i kolonnen "Tilbudsnr. / kurv" ved siden af tilbudsreferencerne fra v1.28.0. Et klik åbner kurven.
- **Flere kurve:** ligger linjen i flere aktive kurve, vises en **gul ⚠** med de øvrige numre ved musen over.
- **Statuskategori:** viser "I gang" med "I fornyelseskurv". Booket og Fravalgt vinder som i dag.
- **Nyt filter "Kurv":** alle / i en kurv / ikke i en kurv. Det er et forslag.

![Overblikket](docs/fornyelseskurv/a_overblik.png)

**B. Dialogen "Flyt til fornyelseskurv" (fra overblikket)**
- **Mål:** ny kurv eller en åben kurv.
- **Eksisterende kurve:** ligger nogle af linjerne allerede i andre kurve, står hver af dem med et afkrydsningsfelt "Fjern linjerne fra FK-…".
  - **Ingen er krydset af på forhånd** (beslutning). Brugeren vælger aktivt.
- **Opsummering før bekræftelse:**
  - hvor linjerne **tilføjes**
  - hvor de **fjernes**
  - hvor de **bevares**
  - hvilke der **allerede ligger i målet** (de ændres ikke)

![Dialog](docs/fornyelseskurv/b_dialog.png)

**C. Fornyelseskurve – liste og en kurv**
- **Listen:**
  - nummer, navn, koncern og ansvarlig
  - antal linjer og fordeling pr. kategori
  - første og sidste udløb
  - status: Åben, Afsluttet eller Annulleret
- **Kurven selv:**
  - **Hoved:** navn, ansvarlig og note.
  - **Linjer:**
    - kurvens periode og lagt-i-dato
    - status og kategori
    - mærker: "Booket i RT-1187 v2" (låst, gråtonet), "Behandlingsfristen er udløbet", "Tidligere fornyelse"
  - **Handlinger på markerede linjer:**
    - Fjern fra kurv
    - Flyt til anden kurv
    - Kopiér serie-/instansnumre til CCWR
    - genvejen "Flyt kundekonto til ny kurv"
  - **Knapper:** Afslut / Genåbn og 🕘 historik.

![Kurv](docs/fornyelseskurv/c_kurv.png)

Ejeren beskrev, at man skal kunne **udvide perioden for en kunde**. Det klares i del 1 med overblikkets eksisterende filtre: søg på kunden og ret Fra/Til. Der bygges ikke et nyt kundeskærmbillede.

## 3. Regler

### 3.1 Hvornår giver en kurv "I gang"?
En **kurvtilknytning** (én linje i én kurv, fra den blev lagt i, til den blev fjernet) giver behandlingen "I fornyelseskurv", når alle fire er opfyldt:
1. Kurven er **åben**.
2. Linjen er **ikke fjernet** fra kurven.
3. Linjens **nuværende periode** er den periode, der blev gemt, da linjen blev lagt i (afsnit 3.5).
4. Fra leverance 4: behandlingsfristen fra lagt-i-datoen er ikke udløbet (afsnit 3.2).

Rækkefølgen i `statuses.classify()` er uændret:
1. Servicetilstand (E) = Fravalgt → **Fravalgt**.
2. Udfyldt status på kunden (Booket, Kunden har fravalgt, Afventer kunden …) → den status' kategori.
3. Tom status + tilbudsnr. i PMC-arket → "Tilbud sendt" (I gang).
4. Tom status + tilbudsbehandling i programmet (tilbud **eller en aktiv kurvtilknytning**) → **I gang**.
5. Ellers Ikke behandlet.

Kurven skrives aldrig som status og registreres aldrig som "Tilbud sendt". Samme regel gælder overalt:
- Fornyelsesoverblikket, dashboardet og Excel-eksporten
- Min uge, prognose, konkurrence og KAM (`renewal.work_lines`)
- PMC-arket og Min side (`home.py`)

### 3.2 Behandlingsfrist og forlængelse (leverance 4 – ikke bygget i leverance 1)
- **Fristen regnes fra lagt-i-datoen** (beslutning). Når den er udløbet, holder netop **denne tilknytning** op med at give
  I gang. Linjen og historikken bliver i kurven med mærket "Behandlingsfristen er udløbet – tæller ikke længere som I gang".
  Kategorien følger derefter den almindelige rækkefølge (skreven status, tilbud, andre aktive tilknytninger). Booket,
  Fravalgt og manuelle statusser overskrives ikke, og der skrives intet – fristen beregnes, når der vises data.
- **Tre kalendermåneder** (ejerens beslutning 22-10-2026, erstatter seks måneder – se kommentarerne på PR #61 og #64).
  Er der ikke en tilsvarende dag, bruges månedens sidste dag. Eksempler: lagt i 22-10-2026 → frist 22-01-2027; lagt i
  30-11-2026 → frist 28-02-2027.
- **Aktiv forlængelse** (beslutning): programmet foreslår **tre kalendermåneder oven i den nuværende frist** – ikke fra den
  dag, der klikkes (eksempel: frist 22-01-2027 → forslag 22-04-2027). Brugeren kan vælge en anden dato, men den skal ligge
  **efter** den hidtidige frist. En kort, ikke-tom årsag er obligatorisk. Tidligere og ny frist, årsag, person (sat af
  serveren) og tid står i aktivitetsloggen sammen med ændringen. Den oprindelige lagt-i-dato bevares. Forlængelse af en
  kurv gælder dens aktuelle, uafsluttede linjer – ikke bookede, fravalgte eller tidligere perioder. Princippet er fælles for
  kurve og tilbud.
- **Randtilfælde (forslag til leverance 4, #64):** en overskreden frist kan forlænges (forslaget regnes stadig fra den
  overskredne frist; ligger det i fortiden, skal brugeren vælge en dato i fremtiden); forlængelse sker på kurven samlet
  (udvalgte linjer forlænges ikke hver for sig i første version); genåbning af en kurv forlænger ikke fristen.
- **Interne frister er adskilt fra eksterne datoer:** en intern frist ændrer aldrig Ciscos kontrakt-/dækningsudløb,
  prisbeskyttelse, tilbuddets eller Cisco-quotens gyldighed eller opsigelsesfrister.
- **Notifikationer (#64, første version):** 21 dage før den interne frist for kurve og tilbud og **14 dage før
  prisbeskyttelsen udløber** (beslutning). Prisbeskyttelsen følger sin egen dato (feltet `price_protection` på tilbuddet)
  og udsættes ikke af en intern forlængelse. Modtager er kurvens/tilbuddets ansvarlige – ellers en fælles "Uden
  ansvarlig"-liste. Én besked pr. kurv/tilbud/deal og frist. Klokke med antal ulæste på Min side; læs, markér ulæst og
  slet ændrer aldrig status, frister eller låse. Oversete varsler vises ved næste start (det lokale program kører ikke,
  når det er lukket). Detaljeret løsningsforslag leveres særskilt for #64.
- **Forslag – "Læg i igen":** er fristen udløbet, kan linjen lægges i kurven igen som ny tilknytning (den gamle afsluttes
  med årsagen "Lagt i igen"). Ikke godkendt – forlængelse (ovenfor) er den besluttede vej.

### 3.3 Flere kurve og flytning (beslutning)
- **Flere kurve:** samme linje må ligge i flere kurve. Så vises den gule ⚠ med de øvrige kurvnumre ved musen over.
- **Fra en bestemt kurv** ("Flyt til anden kurv" på kurvsiden): linjen fjernes **kun fra denne kurv**. Andre tilknytninger bevares.
- **Fra Fornyelsesoverblikket:** ingen eksisterende kurv er valgt til fjernelse på forhånd. For hver kurv, de markerede linjer ligger i, står et afkrydsningsfelt "Fjern fra FK-…", og brugeren vælger aktivt.
- **Før bekræftelse vises:**
  - **Tilføjes til** FK-C: n linjer
  - **Fjernes fra** FK-A: n linjer (kun de krydsede kurve)
  - **Bevares i** FK-B: n linjer
  - **Ligger allerede i** FK-C: n linjer – ingen ændring
- **Ingen dobbelt tilknytning:** ligger linjen allerede i målkurven, oprettes den ikke igen.
  - Gentages handlingen (fx dobbeltklik), sker der intet nyt, og der skrives ingen ekstra hændelser i loggen.
- **Én handling:** alt sker i **én transaktion**, også loggen. Fejler en del, rulles det hele tilbage, og intet er ændret.

### 3.4 Fjern, flyt, afslut, annullér og genåbn – hvad sker der med linjens status?

| Handling | Linjen i kurven | Status på kunden | Kategori bagefter |
|---|---|---|---|
| Tilføj | Ny aktiv tilknytning | Uændret | I gang, hvis der ikke er en stærkere status (3.1) |
| Fjern fra kurv | Tilknytningen markeres fjernet (tid, person, årsag) – **slettes ikke** | Uændret – **aldrig "Kunden har fravalgt"** | Som om denne kurv ikke var der: skreven status, tilbud eller anden aktiv kurv – ellers Ikke behandlet |
| Flyt | Fjernet fra de valgte kildekurve, ny i målet (én transaktion) | Uændret | Uændret (stadig i en aktiv kurv) |
| Afslut / annullér kurv | Alle tilknytninger bevares som afsluttet historik | Uændret – **aldrig Fravalgt** | Kurven giver ikke længere I gang. Linjen bliver Ikke behandlet, medmindre en anden aktiv kurv, en skreven status eller et tilbud giver andet. **Bookede linjer forbliver bookede og låste** |
| Genåbn kurv | Tilknytningerne er aktive igen – med deres oprindelige lagt-i-dato og periode | Uændret | Som ved Tilføj, men **kun** for tilknytninger, hvis periode stadig er den aktuelle, og hvis behandlingsfristen ikke er udløbet (genåbning forlænger ikke fristen). Gamle perioder bliver ikke aktive igen |

**Afslutning (beslutning + forslag):**
- **Beregning (forslag):** før bekræftelsen beregner programmet hver linjes kategori **som om netop denne kurv ikke længere bidrager**. Den fulde statusforrang bruges, også andre kurve og tilbud. Optællingen viser de faktiske tal, fx: "Efter afslutning: 12 Booket · 2 Fravalgt · 4 I gang (skreven status, tilbud eller anden kurv) · 3 Ikke behandlet."
- **Bekræftelse (beslutning):** der kræves en årsag. Er der linjer, der hverken er Booket eller Fravalgt, skal man også bekræfte. Årsager:
  - Færdig
  - Oprettet ved en fejl (vises som **Annulleret**)
  - Andet (fritekst)
- **Rettigheder (beslutning):** alle med redigeringsret til Fornyelsesoverblikket må afslutte, annullere og genåbne.
- **Ingen sletning (beslutning):** fejloprettede kurve annulleres med årsagen "Oprettet ved en fejl". De slettes ikke.
- **Ansvarlig:** kurvens ansvarlige ændrer ikke linjernes ansvarlige. Reglen fra v1.28.0 gælder uændret.

### 3.4a Leverance 2 – afslut, annullér og genåbn: løsningsforslag (#62)

**Kurvens tilstande:** `open` (Åben), `closed` (Afsluttet) og `cancelled` (Annulleret). Felterne findes allerede fra
leverance 1 (`state`, `closed_at`, `closed_by`, `close_reason`), og kun åbne kurve giver "I gang" (`active_map`). Der
kræves derfor ingen ny tabel og ingen datamigrering.

**Én samlet tabel – handling, tilstand, efter-kategori og historik:**

| Handling (fra → til) | Hvem / krav | Kurvens tilknytninger | Status på kunden | Efter-kategori pr. linje | Historik (aktivitetslog, samme transaktion) |
|---|---|---|---|---|---|
| **Afslut** (Åben → Afsluttet) | Redigeringsret. Årsag: "Færdig" eller "Andet" + fritekst. Ekstra bekræftelse, hvis en aktuel linje hverken er Booket eller Fravalgt | Bevares uændrede (ingen fjernmarkering) | Uændret – aldrig Fravalgt | Beregnes, som om denne kurv ikke bidrager: Servicetilstand Fravalgt → Booket/skreven status → tilbud → **anden åben kurv** → ellers Ikke behandlet. Bookede linjer forbliver Booket (og låste fra leverance 3) | `basket_closed` på kurven: årsag, før/efter-tilstand og optælling før og efter. Ingen linjehændelse, fordi linjens status ikke ændres |
| **Annullér** (Åben → Annulleret) | Redigeringsret. Årsagen er altid "Oprettet ved en fejl" (+ valgfri note). Samme bekræftelse som ved afslut | Bevares uændrede | Uændret – aldrig Fravalgt | Som ved afslut | `basket_cancelled` på kurven: årsag, note og optælling |
| **Genåbn** (Afsluttet/Annulleret → Åben) | Redigeringsret. Kort årsag påkrævet | Kun tilknytninger, der **ikke** er fjernet eller flyttet, bliver aktive igen – med **oprindelig** lagt-i-dato og anker. **Fjernede/flyttede tilknytninger genoplives aldrig** | Uændret | Som ved tilføj – men **kun** tilknytninger i linjens nuværende periode. Tidligere perioder bliver ikke aktive. Fra leverance 4: en udløbet behandlingsfrist forbliver udløbet (genåbning forlænger ikke) | `basket_reopened` på kurven: årsag og tidligere tilstand/årsag |
| Samme handling igen (fx Afslut på en afsluttet kurv, dobbeltklik) | – | Ingen ændring | Ingen ændring | Ingen ændring | **Ingen hændelse** – svaret siger "Kurven er allerede afsluttet" |
| Afsluttet → Annulleret (eller omvendt) | – | – | – | – | Ikke direkte (forslag): genåbn først. Det holder overgangene enkle og sporbare |
| Tilføj/fjern/flyt/ret i en afsluttet eller annulleret kurv | – | Afvises (409) – intet ændret | – | – | Ingen hændelse |

**Afslutningsdialogen (forslag):**
- Viser **faktiske antal pr. kategori efter handlingen**, beregnet med hele statusforrangen som om netop denne kurv ikke
  bidrager. Eksempel: "Efter afslutning: 12 Booket · 2 Fravalgt · 4 I gang (skreven status, tilbud eller anden kurv) · 3 Ikke
  behandlet · 2 tidligere fornyelse (uændret historik)". "Uafsluttet" betyder ikke automatisk Ikke behandlet.
- **Uafsluttede linjer** = aktuelle linjer, hvis kategori nu (med kurven) hverken er Booket eller Fravalgt. Er der nogen,
  skal brugeren sætte et flueben: "Jeg har set, at N linjer ikke er Booket eller Fravalgt."
- **Manglende linjer** (findes ikke længere i Ciscos data/overblikket) vises på **en særskilt linje** i opsummeringen, fx
  "2 linjer findes ikke længere i overblikket", og forsvinder aldrig fra optællingen. De tælles som uafsluttede, fordi
  programmet ikke kender deres resultat, og de udløser derfor samme flueben-bekræftelse. Tidligere fornyelser vises også
  for sig (uændret historik) og kræver ingen bekræftelse.
- **Kontrol ved bekræftelse (opdager ændringer, også når totalerne er uændrede):** dialogen får et **kontrolnøgle** fra
  serveren, beregnet af alle berørte data – kurvens aktive tilknytninger (id og fjernmarkering) og for hver linje: nøgle,
  anker, Ciscos aktuelle dato, status på kunden, Servicetilstand, tilbudsbehandling, linjens øvrige aktive kurve og den
  beregnede efter-kategori. Ved bekræftelse beregner serveren nøglen igen inde i skrivelåsen. Er den anderledes (fx er én
  linje skiftet fra Booket til Ikke behandlet og en anden omvendt, eller en tilknytning er fjernet og en anden tilføjet),
  afvises handlingen (409) med den nye opsummering – intet er gemt.

**Visning efter afslutning (forslag):**
- Listen har filtrene **Åbne / Afsluttede / Annullerede / Alle**. En afsluttet kurv viser linjernes **aktuelle** status
  (uden kurvens bidrag), og hændelsen gemmer optællingen på afslutningstidspunktet, så det historiske billede kan findes.
- Tidligere perioder vises som i 3.5: kurvens periode adskilt fra Ciscos aktuelle dato, resultat fra periodehistorikken
  eller bookingposter, ellers "Ukendt – ikke registreret".
- Genåbning nulstiller `closed_*`-felterne. Den forrige afslutning findes i aktivitetsloggen.

**Overgange for allerede afsluttede eller annullerede kurve:**
- En linje i en afsluttet kurv kan lægges i en ny eller anden åben kurv som normalt. Den afsluttede kurv bevarer sin
  tilknytning som historik.
- Viser Cisco senere en ny periode, ændres intet i en afsluttet kurv.
- Ved genåbning bliver kun tilknytninger i nuværende periode aktive (tidligere perioder er historik).

**Rettigheder og sikkerhed:**
- Serveren kræver redigeringsret til Fornyelsesoverblikket (`FUNC_POST` → `renewal`). Se-ret giver ikke knapperne.
- Alt sker i én transaktion med loggen. Fejler loggen, rulles alt tilbage.

**Tests (planlagt, jf. acceptkriterierne i #62):**
- Afslut med: en helt tom linje alene, en linje i en anden åben kurv, en linje i et aktivt tilbud, en skreven åben status,
  Booket, Fravalgt og Servicetilstand Fravalgt. Optælling og kategori skal stemme med statusforrangen.
- Afslut, annullér og genåbn efter en ny Cisco-periode: historikken bevares, og den gamle periode bliver ikke aktiv.
- Gentaget handling skriver ingen hændelse.
- Forældet optælling afvises (409), også når totalerne er uændrede (to linjer bytter kategori; én tilknytning fjernet og en anden tilføjet).
- Manglende linjer vises særskilt og kræver bekræftelse.
- Genåbning genopliver aldrig fjernede eller flyttede tilknytninger.
- Tilføj/flyt/fjern/ret i en lukket kurv afvises.
- Manglende rettighed afvises på serveren, og en logfejl giver fuld rollback.
- Skærmtest af knapper, årsag, bekræftelse og historik med opdigtede data.
- Fra leverance 4: genåbning efter udløbet frist forlænger ikke.

**Versionsplacering (forslag):**
- **v1.31.0 = leverance 1 + 2.** Kurve, der ikke kan afsluttes, ophobes og giver "I gang" for evigt. Afslut/annullér/genåbn
  bør derfor med, før teamet får kurvene i hænderne.
- Det bygges som en **særskilt kode-PR** oven på PR #65, når #65 er lagt sammen. #65 bliver dermed ikke større.
- Først derefter pakkes v1.31.0, efter ejerens godkendelse.

### 3.5 Nye udløbsperioder og tidligere resultat (én fornyelse ad gangen, v1.23.0)

**Når linjen lægges i (ét anker pr. linje og fornyelse – gennemgang af PR #65):**
- Tilknytningen får linjens **anker for den nuværende fornyelse**: har linjen allerede tilknytninger (i alle kurve, også
  fjernede/flyttede og lukkede), der hører til den nuværende fornyelse, arves det tidligste af deres ankre. Ellers er ankeret
  Ciscos aktuelle slutdato (eller PMC-arkets udløbsdato for "Kun i PMC"). En flytning eller en ny kurv flytter derfor aldrig
  ankeret, og alle kurve vurderer samme fornyelse ens (bygget i PR #65, commit 031e589).

**Hvis Cisco forlænger:**
- Viser Cisco senere en slutdato **mere end 30 dage** senere (`periods.is_new`), hører tilknytningen til den **tidligere** fornyelse:
  - Den giver ikke I gang i den nye periode.
  - Linjen bliver i kurven som historik med mærket "Tidligere fornyelse".
  - Intet flyttes eller slettes automatisk.
  - Den nye periode starter forfra i en ny kurv.
- En ændring på 30 dage eller mindre er den samme periode. Der sker ikke noget.

**Visning af en tidligere fornyelse i kurven (rettet efter gennemgangen):**
- **Kurvens periode:** den gemte periode vises som "Kurvens periode: 14-01-2027".
- **Aktuelt hos Cisco:** de aktuelle oplysninger vises adskilt, fx "Aktuelt hos Cisco: ny slutdato 14-01-2028". Næste periodes status bruges aldrig som den gamle periodes resultat.
- **Tidligere resultat, i denne rækkefølge:**
  1. **`period_history`** for linjen og den gemte periode (status og kilde, gemt af v1.23.0, når perioden blev lukket).
  2. **Bookinglåsen** (3.6): er linjen booket via et tilbud for den periode, vises "Booket i RT-…".
  3. **Aktivitetsloggen** (`period_closed` og statushændelser for perioden) som supplement.
  4. **Er intet registreret**, vises **"Ukendt – ikke registreret"**. Programmet gætter ikke.
- **Optælling:** kurvens optælling bruger det tidligere resultat for disse linjer. Ukendt tælles for sig.
- **Genåbning:** genåbning af en kurv gør ikke gamle perioder aktive igen.
- **Ingen ny historiktabel:** opslaget bruger de eksisterende `period_history`, `quote_line_sync` og `activity_log`.

### 3.6 Første booking låser linjen (beslutning)

**Reglen:**
- Den **første booking** af en linje for en fornyelsesperiode låser linjen til den booking.
- Låsen ligger på linjen og perioden (`ident` + periode). Den ejes af det tilbud, der bookede (tilbudsnummeret, så nye versioner af samme tilbud hører med).
- **Andre tilbud:**
  - Et andet tilbud kan ikke bookes, så længe det indeholder den låste linje som tilvalgt.
  - Bookingen stoppes med beskeden "Linjen FOC… er allerede booket i RT-1187 v2 (22-10-2026). Fjern den fra dette tilbud først."
  - Det gælder også, selv om man bekræfter et overlap.
- **Dette erstatter v1.28.0's mulighed** for at booke trods overlap med en advarselsbekræftelse, når linjen allerede er booket for samme periode.
  - Overlap mellem tilbud, hvor ingen af dem er booket, giver stadig kun ⚠ og en bekræftelse som i dag.
- **Fjernelse fra det andet tilbud:** linjen kan fravælges i tilbuddet eller tages ud i en ny version.
  - Den oprindelige booking og Booket-status ændres ikke.
  - Det virker allerede sådan i v1.28.0: en fravalgt linje, der står som Booket, overføres ikke som fravalg. Den regel bevares og testes igen.

**Låsen holder (forslag):**
- Når tilbuddet genåbnes (v1.28.0: linjerne beholder Booket).
- Når en kurv afsluttes eller annulleres.

**Låsen ophører (forslag):**
- Når Cisco viser en ny periode (>30 dage). Den nye periode er ikke låst.
- Når nogen **manuelt ændrer linjens status væk fra Booket** i overblikket. Det er den samme regel som v1.28.0's "tilbuddet ejer kun statussen, så længe ingen har ændret den" (`_still_ours`). Bookingposten markeres afsluttet ("status ændret manuelt"), og det står i loggen.

**Gråtoning (beslutning):** en låst linje gråtones med reference i:
- **andre kurve:** "Booket i RT-1187 v2". I del 2 kommer kurvnummeret med.
- **tilbuddets bookingdialog og linjeliste:** "Booket i RT-1187 v2 – fjern linjen fra dette tilbud".

**Manuel Booket uden tilbud (beslutning 22-10-2026):**
- En linje, der markeres **manuelt** som Booket i Fornyelsesoverblikket, låser også mod booking af samme linje og periode
  gennem et tilbud.
- Brugeren **skal** skrive en årsag – tom årsag afvises uden ændring. Person, tid og årsag gemmes i aktivitetsloggen
  sammen med ændringen.
- I andre kurve og tilbud vises "Manuelt markeret Booket" – uden en opfundet tilbudsreference og ikke som en automatisk
  bekræftelse fra Cisco. Årsagen findes i historikken.
- **Forslag (#63):** eksisterende manuelle Booket-markeringer fra før ændringen vises som "Manuelt markeret Booket (årsag ikke
  registreret)" – programmet opfinder ingen årsag eller person. En kontrolleret rettelse af en fejlagtig manuel markering
  beskrives i løsningsforslaget til #63; den er ikke besluttet.

**Alle linjer fravalgt (beslutning 22-10-2026):**
- Brugeren skal kunne **gennemføre** Booket-handlingen, selv om alle linjer aktivt er fravalgt. Alle linjer forbliver
  Fravalgt; ingen bliver Booket, og der oprettes ingen bookinglås og ingen bookingomsætning.
- I dag stopper handlingen med "Ingen linjer kan bookes" – det følger **ikke** den besluttede adfærd og skal ændres i
  `quote_sync.book` (leverance 3, #63).
- **Forslag:** handlingen afsluttes uden booking: tilbuddet får status "Afvist" (kunden har fravalgt alt), `booked_at`
  sættes ikke, og kvitteringen siger "0 linjer booket – alle N linjer er fravalgt og forbliver Fravalgt. Tilbuddet er
  markeret Afvist." Det står i tilbuddets historik og i aktivitetsloggen. Slutstatus og tekst skal godkendes.

**Hvad kræver det?**

| | Del 1 (v1.31.0) | Del 2 (v1.32.0, foreslået) |
|---|---|---|
| Låseregel | Leverance 3 (#63) – ikke i leverance 1. `quote_sync.book`: en linje, der er booket i et **andet** tilbud for samme periode, blokerer bookingen med en tydelig besked. Ingen ny tabel – låsen læses af de eksisterende bookingposter (`quote_line_sync`, `action='booked'`, ikke afsluttet) | Tilbud dannet fra en kurv bruger samme regel |
| Visning | Gråtoning med reference i kurven og i tilbuddets bookingdialog og linjeliste | Kurvens tilbudsvisning og import af Ciscos quote markerer låste linjer. De kan ikke vælges til booking |
| Ophør | Ny periode (>30 dage) eller manuel statusændring væk fra Booket | Uændret |
| Tests | Dobbeltbooking afvist, også med overlap-bekræftelse. Fjernelse fra det andet tilbud ændrer ikke Booket. Genåbn holder låsen. Ny periode frigiver. Manuel ændring frigiver. Alle fravalgt → ingen Booket | Tilbud fra kurv med låste linjer |

## 4. Hvilke linjer kan komme i en kurv
- **Hovedlinjer** fra Fornyelsesoverblikket: service, licens og "Kun i PMC".
- **Minor-linjer** følger deres hovedlinje.
- **Ikke med:** subscriptions er ikke med i del 1.
- **Grænse:** højst 2.000 linjer pr. handling.
- **Udgavekontrol:** markeringen skal høre til den udgave af overblikket, linjerne blev vist i. Det er samme kontrol som ved masseændring.
- **Forsvundne linjer:** forsvinder en linje fra Ciscos data, bliver den i kurven med de få gemte oplysninger og mærket "Findes ikke længere i overblikket".

## 5. Datamodel

To nye tabeller. Intet i de eksisterende tabeller ændres eller slettes. Der laves ingen ny historiktabel: historikken er aktivitetsloggen, og tidligere resultater kommer fra `period_history` og `quote_line_sync`.

**`baskets`** – én række pr. kurv

| Felt | Indhold |
|---|---|
| `id` | Intern nøgle |
| `number` | `FK-` + fem cifre (unik). **Genbruges aldrig** (beslutning) |
| `name` | Navn. Standard er koncern- eller kundenavnet fra første linje |
| `gu`, `gu_name` | Koncern fra første linje |
| `owner` | Ansvarlig. Standard er den, der opretter |
| `note` | Fritekst, højst 3.000 tegn |
| `state` | `open` / `closed` / `cancelled` (annulleret = årsagen "Oprettet ved en fejl") |
| `created_at`, `created_by` | Hvornår og hvem |
| `closed_at`, `closed_by`, `close_reason` | Seneste afslutning. Genåbning nulstiller dem, men alt står i loggen |

**`basket_lines`** – én række pr. **tilknytning**

| Felt | Indhold |
|---|---|
| `id` | Intern nøgle |
| `basket_id` | Kurven |
| `ident` | Linjens faste nøgle i overblikket (samme nøgle som programmets statusrettelser) |
| `period` | Linjens periode, da den blev lagt i |
| `added_at`, `added_by` | Lagt-i-dato (starten på behandlingsfristen) og hvem |
| `customer`, `customer_id`, `gu`, `product`, `serial`, `instance` | Mindste visning, hvis linjen forsvinder |
| `removed_at`, `removed_by`, `removed_reason` | Tom = aktiv. Årsag: "Fjernet", "Flyttet til FK-…" eller "Lagt i igen" |

- **Højst én aktiv tilknytning** pr. kurv og linje (unikt indeks på `basket_id, ident`, hvor `removed_at` er tom). Det forhindrer dobbelt tilknytning, også ved gentagne kald.
- **Nummer:** tildeles i samme transaktion, som kurven oprettes, som højeste nummer + 1. Et nummer bruges aldrig igen, fordi kurve aldrig slettes. Ved `FK-99999` stopper oprettelsen med en tydelig besked.
- **Beregnes ved visning:** "Behandlingsfristen er udløbet", "Tidligere fornyelse" og låsen beregnes, når der vises data. De gemmes ikke.

## 6. Hvor det kobles ind (teknisk)

- **`baskets.py` (nyt):** tabeller og handlingerne opret, tilføj, fjern, flyt, afslut, annullér, genåbn og ret. Desuden opslaget "aktive tilknytninger pr. linje" (ident → [(nummer, periode, lagt-i)]), som tager højde for frist og periode.
- **`statuses.py`:** ny behandling `in_basket` i `HANDLING_TREATMENTS`. Etiketten "I fornyelseskurv" står i `pmc.TREATMENT_LABELS`.
- **`renewal.classify_row`, `_dashboard`, `search`, eksport og `work_lines`, samt `home.py` og PMC-arket i `pmc.py`:** bruger kurvopslaget sammen med tilbuddene. Der sker ingen ombygning af overblikket.
- **`quote_sync.book` og `_plan`:** låsen (afsnit 3.6). Den blokerer bookingen. Overlap med ubookede tilbud kræver fortsat kun bekræftelse.
- **`app.py`:** nye `/api/baskets…`-handlinger.
  - Ændringer kræver `need('renewal')`, og visning kræver se-ret.
  - Aktøren sættes af serveren.
  - Hver handling kører i én transaktion med loggen.
- **`activity.py`:** nye hændelser (afsnit 7) og ny enhedstype `basket` med se-ret via `renewal`.
- **`index.html`:**
  - overblikket: knap, dialog, chip, ⚠ og filter
  - den nye side "Fornyelseskurve"
  - gråtoning i tilbuddets bookingdialog og linjeliste

## 7. Aktivitetslog

| Hændelse | Tekst | Skrives på |
|---|---|---|
| `basket_created` | Fornyelseskurv oprettet | kurv |
| `basket_line_added` | Linje lagt i fornyelseskurv | kurv + linje |
| `basket_line_removed` | Linje fjernet fra fornyelseskurv | kurv + linje |
| `basket_line_moved` | Linje flyttet mellem fornyelseskurve (kilder og mål) | alle berørte kurve + linje |
| `basket_updated` | Fornyelseskurv rettet (navn, ansvarlig, note – før/efter) | kurv |
| `basket_closed` | Fornyelseskurv afsluttet/annulleret (årsag og optælling) | kurv |
| `basket_reopened` | Fornyelseskurv genåbnet | kurv |
| `quote_booking_blocked` | Booking afvist – linje allerede booket i et andet tilbud | tilbud |
| `line_booking_released` | Bookinglås ophørt (manuel statusændring eller ny periode) | linje |

- Gentagne kald uden ændring skriver ingen hændelser.
- Ved mange linjer skrives én hændelse pr. linje og én samlet hændelse på kurven.

## 8. Tests (planlagt)

**`tests/basket_test.py` (uden server):**
- **Numre:** format og fortløbende numre. Et nummer bruges aldrig igen.
- **Statusforrang:** I gang via kurv, men Servicetilstand Fravalgt, Booket og en skreven status vinder.
- **Behandlingsfrist (leverance 4, tre kalendermåneder):** dagen før og dagen efter fristen, også ved månedsslut (30-11 → 28/29-02). Forlængelse: tre måneder oven i den nuværende frist, senere dato, tom årsag afvises. Booket, Fravalgt og manuel status røres ikke. En anden aktiv kurv giver stadig I gang.
- **Flytning:**
  - A+B → C, hvor kun A er valgt som kilde (B bevares)
  - målet har allerede linjen, så den oprettes ikke dobbelt
  - gentaget kald giver ingen ændringer og ingen hændelser
  - en fejl i loggen ruller alt tilbage
  - flytning fra en bestemt kurv fjerner kun fra den
- **Afslutning:** optællingen er korrekt for skreven åben status, anden kurv, aktivt tilbud, helt tom linje samt Booket og Fravalgt. Der kræves årsag og bekræftelse. Annullér med "Oprettet ved en fejl". Ingen Fravalgt skrives.
- **Periode:** Booket i gammel periode → ny Cisco-dato (>30 dage). Den gamle kurv viser stadig den tidligere periode og det tidligere resultat, mens overblikket følger den nye periode. Uden registrering vises "Ukendt". Afslut og genåbn efter periodeskift aktiverer ikke den gamle periode. En ændring på 30 dage eller mindre er samme periode.
- **Låsen:**
  - dobbeltbooking afvises, også med overlap-bekræftelse
  - at fjerne linjen fra det andet tilbud ændrer ikke Booket
  - genåbning holder låsen
  - ny periode og manuel statusændring frigiver den
  - alle linjer fravalgt + Booket betyder, at ingen bliver Booket
- **Aktivitetslog og rettigheder:** loggen og kontrollen af kæden, og ingen adgang uden redigeringsret.

**`tests/basket_ui_test.py` (med server, tom database):**
- knappen og dialogen med kildekurve uden forvalg og opsummering
- chip og gul ⚠ med tekst ved musen over
- kurvsiden med mærkerne for udløbet behandlingsfrist, tidligere fornyelse og låst linje
- afslutning med optælling
- gråtoning i tilbuddets bookingdialog
- ingen JS-fejl

**Eksisterende tests køres igen:** tilbud og booking (`quote_booking_test` justeres til den nye låseregel), aktivitetslog, statuskategorier, perioder, rettigheder og overblik. Opdateringen fra v1.30.0 testes med opdigtede data.

## 9. Ikke med i del 1
- Import af Ciscos quote i kurven og dannelse af tilbud fra kurven (del 2, foreslået v1.32.0).
- Valg af Navision-debitor på kurven. Debitorkilden undersøges under #58.
- Opgaver, kontrolpunkter og risici. Tilknytningen er ikke besluttet (TODO 39).
- Subscriptions i kurve.

## 10. Besluttet og åbent

**Besluttet 22-10-2026 (står ikke længere som spørgsmål):**
- nummerering fra `FK-00001`, fem cifre, aldrig genbrug
- frist: **tre kalendermåneder** fra lagt-i-dato (erstatter seks); aktiv forlængelse med tre måneder oven i den nuværende frist, senere dato og årsag
- flytning uden forvalgte kilder og med opsummering; fra en kurv fjernes kun fra den kurv
- første booking låser; **manuel Booket låser også og kræver en årsag**
- **alle linjer fravalgt: Booket-handlingen gennemføres, ingen bliver Booket**
- afslutning og annullering frigiver kurvens behandling, aldrig Fravalgt; bookede forbliver låste
- rettigheder til afslut og genåbn; fejloprettede annulleres
- varsel 14 dage før prisbeskyttelsen udløber

**Åbent:**
1. **Godkendelse af løsningsforslaget til leverance 2** (3.4a), herunder versionsplaceringen (v1.31.0 = leverance 1 + 2).
2. **Forslag til gennemgang:** slutstatus og kvittering ved "alle linjer fravalgt" (3.6), visning af ældre manuelle
   Booket-markeringer og kontrolleret rettelse (#63), samt "Læg i igen" (3.2).
3. **Leverance 3 og 4:** løsningsforslag og versionsplacering for #63 og #64 leveres særskilt.
