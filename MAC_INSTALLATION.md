# Cisco Renewals Manager på Mac

Samme program, samme database og samme opdaterings-ZIP som på Windows. Programmet kører kun på din egen Mac og åbner i
browseren på `http://127.0.0.1:8765`. Intet sendes ud af Mac'en.

Virker på både **Apple Silicon** (M1, M2, M3, M4 …) og **Intel-Mac** med macOS 12 (Monterey) eller nyere.

> **Kun testdata.** Brug en tom database eller testdata. Kopiér ikke rigtige Cisco- eller Atea-kundedata over på Mac'en,
> medmindre ejeren af programmet har sagt god for det.

---

## 1. Installér Python (én gang)

Programmet kræver **Python 3.10 eller nyere**. Den Python, der følger med macOS, er for gammel (3.9).

1. Gå til **python.org/downloads/macos** og hent den nyeste **"macOS 64-bit universal2 installer"**.
   *universal2* betyder, at samme installation virker på både Apple Silicon og Intel.
2. Åbn den hentede `.pkg`-fil, og følg installationen. Mac'en beder om din adgangskode.
   Har du ikke administratorrettigheder på Mac'en, skal IT installere Python for dig.
3. Har du allerede Python 3.10+ fra Homebrew, kan du springe dette trin over.

## 2. Pak programmet ud

1. Pak ZIP-filen `Cisco_Renewals_Manager_v<version>.zip` ud (dobbeltklik på den i Finder).
2. Flyt mappen et fast sted hen, fx **Dokumenter**. Undgå helst iCloud Drive-synkroniserede mapper, mens programmet kører.

## 3. Start programmet

Dobbeltklik på **`START_MAC.command`** i programmappen. Et Terminal-vindue åbner, og programmet åbner i browseren.

**Første gang** viser macOS en advarsel, fordi filen er hentet fra internettet og ikke er fra App Store:

- **macOS 15 (Sequoia) og nyere:** Klik **Udført**. Åbn **Systemindstillinger → Anonymitet og sikkerhed**, rul ned, og
  klik **Åbn alligevel** ud for `START_MAC.command`. Bekræft med din adgangskode, og klik **Åbn**.
- **macOS 12–14:** Højreklik (eller ctrl-klik) på `START_MAC.command`, vælg **Åbn**, og klik **Åbn** i dialogen.

Det skal kun gøres én gang pr. fil. Slå ikke Gatekeeper eller andre sikkerhedsindstillinger fra. Godkend kun netop denne fil.

**Stop programmet:** Luk Terminal-vinduet (eller tryk Ctrl+C i det).
**Start igen:** Dobbeltklik på `START_MAC.command`. Kører programmet allerede, åbnes det bare i browseren.

## 4. PDF-tilbud (valgfrit, én gang)

Alt andet virker uden dette trin. For at kunne lave PDF-tilbud skal PDF-modulet (reportlab) installeres:

1. Dobbeltklik på **`INSTALL_PDF_MAC.command`** (godkend den første gang som beskrevet ovenfor).
2. Den opretter et lille Python-miljø i programmappen (mappen `.venv`) og henter modulet. Det kræver internet.
3. Luk programmet, og start det igen med `START_MAC.command`.

Din Python-installation ændres ikke. Mappen `.venv` røres ikke af opdateringer.

## 5. Opdatering – endnu ikke understøttet til almindelig brug på Mac

> **Vigtigt:** Opdatering og gendannelse er **endnu ikke afprøvet på en rigtig Mac**. Indtil det er sket, er opdatering
> på Mac **ikke understøttet til almindelig brug** og må **kun bruges som test med testdata** – ikke med rigtige data.
> Programmet viser det samme under Indstillinger → System og opdatering og kræver en ekstra bekræftelse på Mac.

**Til almindelig brug på Mac:** installér en ny version som en ny installation (trin 2–3) i en ny mappe, og flyt kun
testdata over. Slet ikke den gamle mappe, før den nye virker.

**Testvej (kun med testdata):**
1. Brug en programmappe med en tom database eller de udleverede testdata.
2. **Indstillinger → System og opdatering → Opdatér programmet**, og vælg den nye ZIP-fil (samme ZIP som til Windows).
3. Bekræft begge spørgsmål. Det andet spørgsmål bekræfter, at det er en test med testdata.

Programmet gør da følgende (afprøvet på Linux, ikke på Mac):
- tager en sikkerhedskopi af databasen i mappen `backups`,
- kopierer de gamle programfiler til `<programmappe>_backup_<tidspunkt>` ved siden af programmappen,
- udskifter programfilerne og starter igen i et nyt Terminal-vindue.

Databasen (`renewals.db`), `backups` og `.venv` røres ikke. Fejler opdateringen, lægges de gamle filer tilbage, og
programmet skriver en vejledning i `OPDATERING_FEJLEDE_LÆS_MIG.txt`. Skriv resultatet i testvejledningen (punkt 15–17).

## Godt at vide

- **Database:** `renewals.db` i programmappen har præcis samme format som på Windows.
- **Browser:** Safari, Chrome og Edge kan bruges. Opstår der et problem i Safari, så prøv Chrome, og skriv det i testrapporten.
- **Valutakurs (ECB):** Hentes med Python og Mac'ens egne certifikater. På et firmanetværk med proxy kan det være nødvendigt
  at angive proxy under Indstillinger. Spørg IT om adressen.
- **Fejlsøgning:** Se beskeden i Terminal-vinduet og filen `renewals-system.log` i programmappen.

---

## Testvejledning til Mac (til kollegaen, der tester)

Brug kun **testdata**: en tom database eller de syntetiske filer, du får udleveret. Skriv **OK** eller **Fejl** ud for hvert
punkt, og tag et skærmbillede ved fejl. Det må kun vise testdata.

**Oplysninger om Mac'en** (skrives øverst i Terminal-vinduet ved start):
- Mac-type: Apple Silicon / Intel – `Mac: arm64` = Apple Silicon, `Mac: x86_64` = Intel
- macOS-version (Apple-menuen → Om denne Mac):
- Python-version (står i Terminal-vinduet):
- Browser og version:

**A. Installation og start**
1. [ ] Python 3.10+ er installeret (trin 1).
2. [ ] `START_MAC.command` kan godkendes og startes (trin 3). Notér, hvilken advarsel macOS viste.
3. [ ] Browseren åbner `http://127.0.0.1:8765`, og der står det rigtige versionsnummer øverst.
4. [ ] Dobbeltklik på `START_MAC.command` igen, mens programmet kører: browseren åbnes, og der kommer ingen fejl.
5. [ ] Luk Terminal-vinduet: programmet stopper (siden kan ikke længere genindlæses). Start igen: det virker.

**B. Funktioner** (med testdata)
6. [ ] Import af en CCW-R-testfil (Indstillinger → Data og import), og Fornyelsesoverblikket viser linjerne.
7. [ ] Subscriptions-overblikket åbner, filtre og søgning virker.
8. [ ] Opret et Renewal-tilbud, gem det, og åbn det igen under Gemte tilbud.
9. [ ] Eksportér tilbuddet som **Excel** (Kundetilbud og Journal). Filerne kan åbnes i Excel eller Numbers.
10. [ ] Kør `INSTALL_PDF_MAC.command`, genstart, og eksportér tilbuddet som **PDF**. PDF'en ser rigtig ud (logo, tabel, totaler).
11. [ ] EA-funktioner: EA-kunder (test) åbner. Indlæs demodata under Indstillinger, og åbn en kunde.
12. [ ] Kopiér-knapper (fx "Kopiér numre") lægger tekst i udklipsholderen. Test i **Safari**.
13. [ ] Træk-og-slip af en fil i et importfelt virker i Safari.
14. [ ] Profilskifteren (TESTSIMULERING-båndet) og Min side virker.

**C. Sikkerhedskopi og opdatering** (kun med testdata)
15. [ ] Indstillinger → System og opdatering: "Tag backup nu" laver en fil i mappen `backups`.
16. [ ] Opdatering med en nyere test-ZIP (udleveres) via testvejen i afsnit 5 gennemføres. Programmet starter igen i et nyt Terminal-vindue med det
       nye versionsnummer, og testdataene er der stadig.
17. [ ] `START_MAC.command` kan stadig dobbeltklikkes efter opdateringen.

**D. Apple Silicon og Intel**
18. [ ] Testen er kørt på Apple Silicon. Kør gerne også på en Intel-Mac, hvis det er muligt.

Send resultatet (og eventuelle skærmbilleder med testdata) til ejeren af programmet.
