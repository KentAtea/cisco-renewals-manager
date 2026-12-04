"""Fælles testkørsel (#70) – samme kommando lokalt og i GitHub Actions.

Brug (fra repo-roden):
    python tools/run_tests.py                 # standard = suite "ci" (det, GitHub kører på hver PR)
    python tools/run_tests.py --suite core    # kun hurtige tests uden server (~45 sek.)
    python tools/run_tests.py --suite full    # alle tests undtagen de store hastighedstests
    python tools/run_tests.py --list          # vis indhold og rækkefølge uden at køre noget
    python tools/run_tests.py --only http_test,fx_test   # udvalgte tests (afhængigheder tages automatisk med)
    python tools/run_tests.py --inject-fail   # bevis: en bevidst fejl skal give exitkode 1
Se TESTING.md for suiternes indhold, afhængigheder og hvad der ikke er dækket.

Sikkerhed og isolation:
- Testene kører i en NY midlertidig mappe. KUN versionsstyrede filer kopieres (git ls-files --cached). Lokale filer,
  git ikke kender (fx en eksport eller et regneark, der ligger i mappen), kommer aldrig med – heller ikke når de ikke
  er nævnt i .gitignore. Links og stier uden for repoet afvises. En ny testfil skal derfor være tilføjet med `git add`.
  Kopien kontrolleres desuden for forbudte filtyper (*.db, *.log, backups/ …) og links, før noget køres.
- Runneren starter selv programmet i den midlertidige mappe og stopper KUN den proces, den selv har startet –
  også ved fejl, timeout og afbrydelse. tests/stop_server.py bruges ikke (den stopper alle app.py-processer).
- Er port 8765 optaget (fx af det rigtige program), stopper runneren med det samme uden at røre noget.
- Den midlertidige mappe slettes til sidst (behold den med --keep).

Exitkoder: 0 = alt bestået · 1 = mindst én test fejlede eller blev ikke kørt · 2 = kunne ikke starte (fx port optaget).
"""
import argparse, os, re, shutil, signal, socket, subprocess, sys, tempfile, time, urllib.request
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
PORT = 8765
URL = f'http://127.0.0.1:{PORT}/'
FEJL_LINE = re.compile(r'^\s*FEJL\b', re.M)   # testenes faste format: "  FEJL <tekst>"

# ---------------------------------------------------------------------------------------------
# Suiter. Hver test: (navn, argumenter, krav). Rækkefølgen er den, testene køres i.
# Krav:
#   'server'   – kræver kørende program (runneren starter det i testmappen)
#   'fresh'    – kræver tom database: runnerens program stoppes, databasen slettes, programmet startes igen
#   'browser'  – kræver Playwright + Chromium
#   'after:X'  – skal køre efter X i samme database. Er X ikke bestået, køres testen ikke ("ikke kørt" = fejlet kørsel).
#   'kunfejl'  – testen kontrollerer ikke selv resultater; kun programfejl/undtagelser opdages (markeres i rapporten)
# Ikke i runneren: tests/stop_server.py (stopper ALLE app.py-processer på maskinen), tests/mac_compat_test.py
# (kan starte START_MAC.command og kalde stop_server.py, når python3.10 findes), tests/deadline_ui_test.py
# (genstarter selv programmet og kalder stop_server.py) og tests/sub_edit_test.py / sub_order_test.py
# (sammenligningsværktøjer, der tager en kodemappe som argument og ikke kontrollerer noget) – se TESTING.md.
# Samme test kan stå flere gange med forskellige argumenter (fx subs_search_ui_test cisco/ark); den vises som
# "navn argument".
# ---------------------------------------------------------------------------------------------
S, F, B = 'server', 'fresh', 'browser'
CORE = [  # hurtige tests uden server (~45 sek.). Hver bruger sin egen database i tdb/.
    ('history_test', [], ()), ('uncovered_test', [], ()), ('fx_parse_test', [], ()),
    ('users_test', [], ()), ('home_subs_access_test', [], ()), ('override_test', [], ()),
    ('subs_window_test', [], ()), ('period_test', [], ()), ('status_category_test', [], ()), ('ingen_svar_234_test', [], ()),
    ('journal_optout_test', [], ()), ('journal_137_test', [], ()), ('minor_sku_200_test', [], ()), ('renewal_v127_test', [], ()), ('jokes_postman_test', [], ()),
    ('ea_accounts_test', [], ()), ('ea_fy27_import_test', [], ()), ('quote_booking_test', [], ()),
    ('activity_test', [], ()), ('activity_quote_test', [], ()), ('basket_test', [], ()),
    ('basket_close_test', [], ()), ('ccwr_view_test', [], ()), ('minor_rules_test', [], ()),
    ('modules_switch_test', [], ()), ('renewal_rules_test', [], ()), ('update_runner_test', [], ()),
    # Tilføjet efter main v1.35.3 (#63, #64, #66, #77, #80, #82, #84)
    ('booking_lock_test', [], ()), ('cancel_booking_test', [], ()), ('deadline_test', [], ()),
    ('qs_test', [], ()), ('link_report_test', [], ()), ('new_coverage_test', [], ()),
    ('subs_search_test', [], ()), ('home_speed_test', [], ()),
    ('gk_terms_test', [], ()), ('access_model_test', [], ()),   # #73 (v1.35.4) og #55 (v1.36.0)
    ('postman_rotation_test', [], ()),   # #102 (v1.36.1): rotationsregler 1–7
    ('user_admin_test', [], ()),   # #99 (v1.36.1, AFL-103-2): ny bruger uden adgang efter genstart; åbne ansvar med æ/ø/å
    ('pending_decline_test', [], ()),   # #74 del 1 (v1.37.0): foreløbigt fravalg i tilbud
    ('basket_compare_test', [], ()),
    ('new_booking_test', [], ()),   # #75 PR A (v1.38.0): booking med ny dækning (NEW)
    ('basket_match_test', [], ()),   # #75 PR C (v1.38.0): sikker kobling af tilbud uden gentegningskladde
    ('basket_quote_test', [], ()),   # #75 PR B (v1.38.0): tilbud fra gentegningskladde   # #74 PR 2 (v1.37.0): sammenhold gentegningskladde med CCWR-eksport
    ('booked_cov_test', [], ()),   # #88 del 1 (v1.37.1): "Booket til <dato> – afventer Cisco"
    ('portal_scope_test', [], ()),   # #95 fase B1 (v1.39.0): kundeportalens afgrænsning
    ('portal_219_test', [], ()),   # #219 (v1.47.0): login-forhåndsvisning og Overblik – serverdelen
    ('list_price_test', [], ()),   # #89 (rettet 26-10-2026): listepris, rabat pr. linje og ingen kostpris i kundefiler
    ('renewal_b1_test', [], ()),   # #146 Del A (v1.39.3): Fornyelsesoverblik B1 – faner, opgavekort, filterpanel (serverdelen)
    ('subs_b1_test', [], ()),   # #146 Del B (v1.39.4): Subscriptions B1 – Mine aftaler, kilde, nøgletal = liste (serverdelen)
    ('period_status_test', [], ()),   # #153 (v1.39.6, PR A): periodestatus og fælles optælling (Booket % / Færdigbehandlet %)
    ('cols_158_test', [], ()),   # #158: kolonnevalg pr. profil og datakilder for Startdato/KAM (serverdelen)
    ('subs_161_test', [], ()),   # #161: Excel-datoer i Subscriptions (blandede formater, gamle serietal) og kolonnevalg 'subs'
    ('nav_166_test', [], ()),   # #166: Gentegningskladder under Renewal Tilbud efter Gemte tilbud (menuens opbygning)
    ('cols_165_test', [], ()),   # #165: kolonnevalg pr. profil på PMC-ark, Cisco Service/Licenser/Subscriptions og Subscriptions-ark (serverdelen)
    ('menu_167_test', [], ()),   # #167: Min menu – skjulte menupunkter pr. profil (serverdelen)
    ('post_commit_test', [], ()),   # Fejlretning (PR #352): en POST-rute svarer først, når ændringen er gemt (egen server i testprocessen)
    ('cisco_174_test', [], ()),   # #174: rene Cisco-visninger og alle CCW-R-kolonner i kolonnevalget (serverdelen)
    ('ccwr_index_175_test', [], ()),   # #175: det smalle indeks – opstart, hvem bruger det, stor import og fejlet import
    ('ccwr_speed_test', [], ()),   # #175: hastighed og resultat-lighed i Cisco-visningerne (60.000 opdigtede linjer, egen database)
    ('home_178_test', [], ()),   # #178: Min side – statusvalg i "Kunder at tage fat i" og ny Subscriptions-kasse (serverdelen)
    ('home_222_del1_test', [], ()),   # #222 del 1: Vis alle kunder (øvrige kunder i /api/home) og prognosens standard Antal linjer
    ('pagesize_222_test', [], ()),   # #222 del 2: Linjer pr. side – page_limit, gemt pr. profil og liste, alle lister bruger bjælken
    ('fun_222_test', [], ()),   # #222 del 3: konkurrencen – Booket % efter #153, grundlaget bag hver deltager
    ('home_186_test', [], ()),   # #186: Min side – personligt layout pr. profil og side (serverdelen)
    ('home_222_del4_test', [], ()),   # #222 del 4: kortene Kvartalets fremdrift, Hvad mangler jeg? og største åbne kunder (serverdelen)
    ('home_227_test', [], ()),   # #227: kortet Snart fredag – skjult som standard uden "Nyt", Vis/Skjul/flyt, sidens opbygning og skrifterne
    ('quote_187_test', [], ()),
    ('qs_185_test', [], ()),   # #185 (v1.44.0): QS-feltet Debitor Nummer gemmes som særskilt kildefelt (ikke match)   # #187: tilbudslistens kolonnevalg (serverdelen) og sidens faste opbygning
    ('qs_214_test', [], ()),   # #214 (v1.46.0): QS-listen – matchtilstand, Debitor Nummer som tekst, filtre, sortering, intet skrives
    ('qs_214_speed_test', [], ()),   # #214: QS-listens hastighed (50.000 opdigtede QS-linjer, egen database)
    ('takeover_261_test', [], ()),   # #261 (v1.61.0): takeover-muligheder tæller ikke; deres maskerede kunde-ID/GU bruges aldrig (ansvarlig, kontoplacering, #229-kontoregler, E4, kundeportal)
    ('dnr_258_test', [], ()),   # #258 (v1.55.3): Do Not Renew – EA-migrerede, SBP og L0SPT med Related Subscription ID tæller ikke; samme tal overalt
    ('cisco_booked_204_test', [], ()),   # #204 (v1.45.0): Booket (Cisco) – SIGNED-række for næste periode, Fravalgt vinder, periodeskift
    ('firmaklik_213_test', [], ()),   # #213 (v1.46.0): firmaklik – tidligere perioder følger kolonnefilteret Kunde, målingerne gør ikke; sidens opbygning
    ('kundeklik_241_test', [], ()),
    ('prisstigning_329_test', [], ()),   # #329 (v1.62.2): Cisco-prisstigning – prisfil, forhåndsvisning = gem, genimport, grundlag, fire sorteringer, ingen beløb
    ('gpl_347_test', [], ()),   # #347 (v1.65.0, PR A): Ciscos listepriser – filgenkendelse, $-priser uden afrunding, dublet/konflikt, forhåndsvisning = gem, Annullér, kun SKU'er i brug, historik, dækning, alder 30/31, listepris pr. servicelinje med årsager, udtræk, rettigheder, aldrig til kunder, én ad gangen (stor fil: argumentet stor)
    ('stp_348_test', [], ()),   # #348 (v1.66.0, PR A): Service til produkt – forklaringsrækker, priser på placering, markører, gruppefelter, forhåndsvisning = gem, Annullér, 409, én ad gangen (delt med GPL), to programmer side om side (trin 1–6), prisreglen og punkt 1–2, forslag som data uden at skrive, uden priser uden Se (stor fil: argumentet stor)
    ('prisstigning_331_test', [], ()),   # #331 (v1.62.3): "Se alle" og internt Excel-udtræk – samme tal som kortet, kolonner, beløb/%, uden debitor, før ikrafttræden, fil B afløser A, rettighed
    ('prisstigning_336_test', [], ()),   # #336 (v1.64.1): perioden for udløb – standard i dag + 6 mdr., begge grænser med, én dag, udløbne, Mine/Teamets tal, Se alle, grundlag, Excel med egen periode og Om udtrækket, ugyldige datoer, intet gemt
    ('noowner_244_test', [], ()),   # #244: Uden serviceansvarlig på Min uge – tal = klikliste (med/uden udløbne, uden dato), ingen egen ansvarlig-regel, adgang, layout   # #241: kundeklik fra Min uge – "Udløbet eller inden 90 dage", kundemærket = samme linjer som kassen, periode/status adskilt
    ('auth_183_test', [], ()),   # #183 (v1.40.0): lokal login – hash, regler, startkoder, låsning, sessioner, udløb, Se som, nulstil_admin
    ('tommarkoer_252_test', [], ()),
    ('minor_search_308_test', [], ()),   # #308 (v1.59.2): minor-linjer ét sted ved søgning – sider/antal/nøgletal/filterpanel kun hovedlinjer, under hovedlinjen eller i gruppen, eksportkolonnen, intet skrives   # #252: "-", "--", "–", "N/A" = tomt felt i PMC-arket og QS-filen (også gemte værdier)
    ('qs_253_test', [], ()),   # #253 + #254: QS-grupper – ens gentagelser, Architecture-opdelinger (sum, delrækker), konflikter med feltforskelle
    ('qs_alt_253_test', [], ()),   # #253 v1.63.0: tilbudsalternativer – én QS-linje pr. gruppe, alle rækker gemt som delrækker med alternativ og tilbudsfelter, intet vælges/summeres på tværs, konflikter som før, qs-groups-10, genimport, migration
    ('qs_arch_1552_test', [], ()),   # v1.55.2 (#253): samme Architecture flere gange og forskellig OTRR = opdeling (OTRR ikke summeret, på delrækkerne), rigtige dubletter = konflikt, qs-groups-5, genimport, migration
    ('level_link_257_test', [], ()),   # #257 del 1: PMC-/QS-kobling på instans + serviceniveau (+ slutdato); hidtidig regel, når det ikke er entydigt
    ('ny_kontrakt_257_test', [], ()),   # #257 del 1 PR B: Booket (Cisco) på ny kontrakt (kun entydigt), sikkert periodeskift, genskabelse, genimport af identisk fil, co-term
    ('fornyelse_instans_257_test', [], ()),   # #257 del 2: Ciscos egen kobling til en ny instans (Renewed From/To) – entydighed, afviste koblinger, søgning, Kræver handling, Fravalgt vinder, periodeskift under den gamle instans, PMC via Ciscos kobling, gentagen import
    ('pmc_link_207_test', [], ()),   # #207: PMC-række lånes ikke via serienummer af en anden instans; egen rettelse bevares
    ('forsvundet_260_test', [], ()),   # #260: forsvundne linjer i overblikket (PYRR/FYRR, 12 mdr., efterfølger, takeover, #200), forhåndsvisningens datointerval og advarsel, Datakilder
    ('to_filer_260_test', [], ()),   # #260 første skridt: Service som to filer (Active + Signed_Overdue) i begge rækkefølger – ingen markerer eller overskriver den andens linjer; samlet fil som før
    ('laast_db_292_test', [], ()),   # #292 (v1.59.1): CCW-R-forhåndsvisningen låser ikke databasen – korte skrivninger, én ad gangen, opgivet stopper, Annullér i bidder, dansk besked
    ('datakontrol_208_test', [], ()),   # #208 (v1.46.0): Datakontrol – kontrol 1, 2, 3, 4, 6 og CCW-R-forhåndsvisningens advarsler (tal = listen)
    ('kundekort_295_a3_test', [], ()),   # #295 PR A3 (review AFL-303-4): Min uges gruppering afgøres af hele overblikket (også later/ea), Mine = Teamets, helt uden debitorer = pr. kunde
    ('hovedkontrakt_295_b1_test', [], ()),   # #295 B1: hovedkontrakten fra QS (fem felter, første udfyldning ikke "ændret", tom celle sletter intet, modstrid, nyeste), kolonne/søgning/filter i overblikket, kundekortets grupper, QS-listen, krav 22
    ('hovedkontrakt_295_b2_test', [], ()),   # #295 B2: forslaget "hovedkontrakt <nr.> (nyeste)" pr. debitor på kladde og tilbud (B1's regel), spærret debitor med advarsel (AFL-I295-16), ingen Navision-data, intet gemmes, Navision-journalen byte for byte uændret
    ('kundekort_295_test', [], ()),   # #295 (v1.58.0, PR A1): kundekort på Navision-debitorer – import uden beslutninger, forslag, Læg under/sammen/Løsn/Del op/Flyt/Læg alle under, fortryd, ansvarlig (E5), #229 Kun debitor/Hele koncernen (E3), uden debitor (E7), Subscriptions (E4), opgradering og krav 22. Afløser kundematch_230_test, kundekort_259_test og ansvarlig_228_test
    ('kundekort_placering_test', [], ()),   # #324 (v1.62.1): linjerne (instans, serienummer, produkt, slutdato) og grundlaget før en Cisco-konto placeres – højst 20 + og n mere, x af y linjer, andre debitorer, landing på kontoens ID, intet skrives
    ('sp_kolonner_295_test', [], ()),   # #295 v1.59.3: SP_KoncernRelation/SP_Spærret genkendes (begge navne, gamle navn vinder), Spærret "Nej"/tom/N/A = ikke spærret, mulig dublet, gemt "Nej", qs-groups-8
    ('serviceansvarlig_229_test', [], ()),   # #229 (v1.52.0): manuel serviceansvarlig pr. kunde/konto – forhåndsvisning = gem, andre kunder urørte, genimport, Brug automatisk, 409, log
    ('flere_ansvarlige_235_test', [], ()),   # #235: Flere serviceansvarlige – mindst to navngivne, uden ansvarlig særskilt, kun sikkert koblede kunder, tal = liste, intet skrives, #229 tager kunden ud
    ('smaa_256_test', [], ()),   # #256: valuta fra "Valuta for PMC-priser" (ingen omregning), antal rækker ved Subscriptions-import, seneste import, Flere serviceansvarlige uden kundekort, faste tekster
    ('kam_valuta_265_test', [], ()),   # #265: KAM-pakkens Excel viser valutaen fra "Valuta for PMC-priser" (USD/DKK/EUR/Ikke bekræftet) i de tre PMC-kolonner – samme beløb, intet andet ændret
    ('slutkunder_272_test', [], ()),   # #272: slutkundevalget ved CCW-R-tilbudsimport – antal pr. slutkunde, "Alle slutkunder i koncernen" kun ved én fælles GU, serverens kontrol
    ('hwcalc_291_test', [], ()),   # #291 (v1.57.0): Beregning HW Support – faner, kolonner, formler, uplift 10 %/5 % (LibreOffice, hvis det findes), kontrolsum 3.220,00, afvisninger
    ('temaer_275_test', [], ()),   # #275 (v1.60.0, PR A): sæsontemaer – påske og perioder, pakkekontrol (zip-bombe, SVG-hvidliste, mål, PNG/WebP), lagring, Erstat/Fjern, overlap, aktivt tema, Stop, log, Vis sæsonpynt
    ('datoskift_203_test', [], ()),   # #203: kvartalsvalget og subs_window/period_status med fast dato på kvartalsskift og i skudår
    ('run_tests_tool_test', [], ()),   # runnerens egen sikkerhed: filudvælgelse og oprydning (#70, review af PR #72)
]
CI_SERVER = [  # afgrænset udvalg til GitHub (ca. 4–5 min. inkl. installation): import/PMC/subscriptions/tilbud, rettigheder, kurve, kurs
    ('auth_183_http_test', [], (S, F)),
    ('auth_183_ui_test', [], (S, F, B)),            # #183 (v1.40.0, PR B): login-skærmene, Se som, udløb, Skift adgangskode, Login i Brugeradministration – egen tom database            # #183 (v1.40.0): ingen /api/-rute uden login, identitet kun fra session, Se som = kun visning
    ('http_test', [], (S, F)),
    ('renewal_v127_ui_test', [], (S, B, 'after:http_test')),
    ('ea_test', [], (S, F)),
    ('v1105_test', ['fresh'], (S, F)),
    ('access_test', [], (S, F)),
    ('quote_booking_ui_test', [], (S, F, B)),
    ('basket_close_ui_test', [], (S, F, B)),
    ('booking_lock_ui_test', [], (S, F, B)),
    ('cancel_booking_ui_test', [], (S, F, B)),
    ('link_report_ui_test', [], (S, F, B)),
    ('qs_ui_test', [], (S, F, B)),
    ('qs_214_ui_test', [], (S, F, B)),           # #214 (v1.46.0): QS-listen i brugerfladen – egen tom database
    ('qs_alt_253_ui_test', [], (S, F, B)),       # #253 v1.63.0: tilbudsalternativer i QS-forhåndsvisningen (række, gruppekort, konfliktkort, 375 px) – egen tom database
    ('qs_253_ui_test', [], (S, F, B)),           # #253 + #254: gruppen "Samme enhed og slutdato i flere rækker" i QS-forhåndsvisningen – egen tom database
    ('deadline_move_ui_test', [], (S, F, B)),
    ('subs_search_ui_test', ['cisco'], (S, F, B)),
    ('gk_terms_ui_test', [], (S, F, B)),          # #73 (v1.35.4)
    ('access_model_http_test', [], (S, F)),       # #55 (v1.36.0): rettigheder – egen tom database
    ('access_ui_test', [], (S, F, B)),             # #55 (v1.36.0 del B): siden Brugere og adgang – egen tom database
    ('user_admin_ui_test', [], (S, F, B)),         # #99 (v1.36.1): samlet brugeradministration og matrix-dropdown – egen tom database
    ('postman_ui_test', [], (S, F, B)),            # #102 (v1.36.1): toplinje, Min profil, Ugens postmand – egen tom database
    ('booked_cov_ui_test', [], (S, F, B)),         # #88 del 1 (v1.37.1): bookede dækning, Find enhed, afvigelse og "Set" – egen tom database
    ('list_discount_test', [], (S, F, B)),         # #89 (rettet 26-10-2026): "Vis listepris og rabat" – aldrig kostpris i kundetilbud; egen tom database
    ('basket_compare_ui_test', [], (S, F, B)),
    ('new_booking_ui_test', [], (S, F, B)),        # #75 PR A (v1.38.0): booking og annullering med NEW – egen tom database
    ('basket_match_ui_test', [], (S, F, B)),       # #75 PR C (v1.38.0): tilbud uden kladde vist på kladden – egen tom database
    ('basket_quote_ui_test', [], (S, F, B)),       # #75 PR B (v1.38.0): tilbud fra gentegningskladde – egen tom database     # #74 PR 2 (v1.37.0): sammenhold med CCWR-eksport – egen tom database
    ('homepanel_address_ui_test', [], (S, F, B)),  # #34 (v1.37.1): adressen åbner sin egen side ved direkte åbning/genindlæsning – egen tom database
    ('renewal_b1_ui_test', [], (S, F, B)),         # #146 Del A (v1.39.3): Fornyelsesoverblik B1 i brugerfladen – egen tom database
    ('subs_b1_ui_test', [], (S, F, B)),            # #146 Del B (v1.39.4): Subscriptions B1 i brugerfladen – egen tom database
    ('home_b1_ui_test', [], (S, F, B)),            # #146 Del C (v1.39.5): Min side i B1-stil – egen tom database
    ('period_status_ui_test', [], (S, F, B)),      # #153 PR B (v1.39.6): periodestatus i brugerfladen – egen tom database
    ('cols_158_ui_test', [], (S, F, B)),           # #158: 13 standardkolonner og kolonnevalg gemt på profilen – egen tom database
    ('subs_161_ui_test', [], (S, F, B)),           # #161: Subscriptions – 11 standardkolonner, profilgemt valg, datoer og udfoldede detaljer (design C) – egen tom database
    ('nav_166_ui_test', [], (S, F, B)),            # #166: Gentegningskladder i menuen – placering, aktiv, direkte link, tastatur, 375 px, adgang – egen tom database
    ('cols_165_ui_test', [], (S, F, B)),           # #165: kolonnevalg på de fem kildevisninger – egen tom database
    ('menu_167_ui_test', [], (S, F, B)),           # #167: Min menu i brugerfladen – egen tom database
    ('stilb_190_ui_test', [], (S, F, B)),          # #190: stil B – Gå til indhold, skuffe, Se som … fra skuffen (tastatur), Hjælp (?) – egen tom database
    ('stil_333_a_ui_test', [], (S, F, B)),         # #333 PR A (v1.64.0): ny stil – menuikoner (menu B), kasser med farvet hoved, mørk top, statuskort, søjler, kontrast, 375 px – egen tom database
    ('stil_333_b_ui_test', [], (S, F, B)),         # #333 PR B (v1.64.0): mørk top på Min uge og EA – Min side med sæsonbåndet (#275) – Jul, skjult pynt, fem båndfarver, EA, 375 px, uden tema – egen tom database (genstarter med simuleret dato)
    ('stil_333_c_ui_test', [], (S, F, B)),         # #333 PR C (v1.64.0): øvrige sider – Fornyelsesoverblik (top, teal filtre, blå liste), Subscriptions (fuld bredde, grøn venstrekant), Opret tilbud (trin 1–2–3, teal·teal·orange·grøn), mørk top på øvrige sider, 375 px – egen tom database
    ('stil_339_ui_test', [], (S, F, B)),           # #339 (v1.64.1): Min uge efter designet – Dine opgaver i den mørke top (fast, kan skjules), grå baggrund, kasser med hoved 1+3, søjler 28 px, prognose med total og "nu", sne kun på opgavekort, statuskortenes tal i kortets farve, prikker på chips, EA, 375 px, uden tema – egen tom database (genstarter med simuleret dato)
    ('cols_174_ui_test', [], (S, F, B)),           # #174: rene Cisco-visninger, lang kolonneliste, Find enhed, 375 px – egen tom database
    ('home_178_ui_test', [], (S, F, B)),           # #178: Min side – to kasser med statusvalg, klik videre, 375 px – egen tom database
    ('home_222_del1_ui_test', [], (S, F, B)),      # #222 del 1: Vis alle kunder / Fold sammen og prognosens standard – egen tom database
    ('pagesize_222_ui_test', [], (S, F, B)),       # #222 del 2: Linjer pr. side over og under listerne, Alle i bidder, Stop, gemt pr. liste – egen tom database
    ('fun_222_ui_test', [], (S, F, B)),            # #222 del 3: konkurrencen lille/udfoldet, navneklik med dialog – egen tom database
    ('home_186_ui_test', [], (S, F, B)),           # #186: Min side – Tilpas siden (træk, pile, tastatur, skjul/vis, Nyt, forlad-dialog, Se som, 375 px) – egen tom database
    ('home_222_del4_ui_test', [], (S, F, B)),      # #222 del 4: de tre kort, tryk på tal → listen, Tilbage til Min uge, 375 px – egen tom database
    ('home_227_ui_test', [], (S, F, B)),           # #227: Snart fredag – hver ugedag, midnat (åben side og tilbagevenden), sommer-/vintertid, begge sider, Se som, 375 px – egen tom database
    ('quote_187_ui_test', [], (S, F, B)),          # #187: tilbudslisten – sortering, kolonnefiltre, Kolonner …, massehandlinger kun på viste linjer, 375 px – egen tom database
    ('minor_sku_200_ui_test', [], (S, F, B)),      # #200: minor-linjer uden Service SKU i CCW-R-forhåndsvisningen, sikkerhedskopi før sletning, 375 px – egen tom database
    ('kvittering_294_ui_test', [], (S, F, B)),     # #294: CCW-R-kvitteringen bruger Datakilders kategorinavne (Subscriptions, Licenser, Service, Udækkede enheder, Ukendt kategori) – egen tom database
    ('dnr_258_ui_test', [], (S, F, B)),            # #258: mærkerne Under EA / Fornyes via subscription, søgebesked, Kategori, Vis aftalen (med/uden adgang), Find enhed, 375 px – egen tom database
    ('takeover_261_ui_test', [], (S, F, B)),       # #261 PR B: Kategori Takeover-muligheder (antal, forklaring, tom tilstand), mærke, ansvarlig, #229-vinduet, kundekort, Find enhed, Datakontrol 1, 375 px – egen tom database
    ('cisco_booked_204_ui_test', [], (S, F, B)),   # #204: Booket (Cisco) – mærke, SIGNED-række under hovedlinjen, Fravalgt vinder, 375 px – egen tom database
    ('ny_kontrakt_257_ui_test', [], (S, F, B)),    # #257 del 1 PR B: Ny kontrakt i hjælpetekst og SIGNED-række (kontraktnr., aria-label), Fravalgt vinder, ↺ Tidligere for samme periode skjult, 375 px – egen tom database
    ('fornyelse_instans_257_ui_test', [], (S, F, B)),    # #257 del 2: Ny instans i hjælpetekst og Ciscos række (instansnr., aria-label), Fravalgt vinder, søgning på ny instans, ↺ Tidligere med instans, I PMC via, historikboks, rettigheder, 375 px – egen tom database
    ('firmaklik_213_ui_test', [], (S, F, B)),      # #213: klik på firmanavn – præcist firma, side 1, markering nulstilles, øvrige filtre bevares, ✕, tom tilstand, sammen med Datakontrol, tastatur, 375 px – egen tom database
    ('minor_search_308_ui_test', [], (S, F, B)),   # #308: mærkerne, gruppen, ＋/－ uden dubletter, antal, filterpanelets note, markering, Alle, Vis minor-linjer, tastatur, 375 px – egen tom database
    ('kundeklik_241_ui_test', [], (S, F, B)),
    ('prisstigning_329_ui_test', [], (S, F, B)),   # #329: kortet Cisco-prisstigning, import med datofelt, sorteringer, vindue, tomme tilstande, 375 px – egen tom database
    ('prisstigning_331_ui_test', [], (S, F, B)),   # #331: Se alle / Fold sammen, sortering, Mine tal, Excel-knap kun for administratoren, download, 375 px – egen tom database
    ('prisstigning_336_ui_test', [], (S, F, B)),   # #336: periodevalget på kortet, fejltekster, grundlaget, eksportvalget (Data og import og vinduet fra ikonet), tastatur, 375 px – egen tom database
    ('noowner_244_ui_test', [], (S, F, B)),        # #244: kortet Uden serviceansvarlig – felter, Medtag udløbne, landinger, Tilbage, ✕, tastatur, adgang, tom tilstand, 375 px – egen tom database      # #241: kundeklik fra Min uge – kundemærke, synlig periode, periode-/statusskift, ✕, Nulstil, 375 px – egen tom database
    ('forsvundet_260_ui_test', [], (S, F, B)),     # #260: Forsvundet hos Cisco – mærket, Kategori, historik, forhåndsvisningens advarsel, Datakilder, Datakontrol-link, ét udtryk, 375 px – egen tom database
    ('laast_db_292_ui_test', [], (S, F, B)),       # #292 (v1.59.1): to samtidige forhåndsvisninger (409), gem af status imens, annulleret stopper på serveren, låst database = dansk besked (503), ny fil i samme fane, 375 px – egen tom database
    ('datakontrol_208_ui_test', [], (S, F, B)),    # #208: Datakontrol – placering A, adgang pr. modul, Se som, klik/✕/Tilbage, advarsler i CCW-R, 375 px – egen tom database
    ('gpl_347_http_test', [], (S, F)),   # #347 PR A: ruterne for Ciscos listepriser – upload, annullér, gem (410), kun administrator, Se som, listepris kun med Se på Fornyelsesoverblik, Excel uden GPL – egen tom database
    ('stp_348_http_test', [], (S, F)),   # #348 PR A: ruterne for Service til produkt og serviceforslag – uden login 401, kun administrator, Se som 403, upload, annullér, gem (410), samme fil = 0 ændringer, priser kun med Se på Fornyelsesoverblik – egen tom database
    ('gpl_347_ui_test', [], (S, F, B)),   # #347 PR B: fanen Prisliste (kun administrator), flyttet prisstigningskasse, upload med fremdrift, afviste filer, forhåndsvisning, Annullér, Gem, alder 30/31, dækning og vinduet, historik, udtræk, kolonnen i Fornyelsesoverblik og Cisco Service, Sådan regnes tallene, Bo, 375 px – egen tom database
    ('stp_348_ui_test', [], (S, F, B)),   # #348 PR B: kassen Service til produkt (tom tilstand, afviste filer, de seks forhåndsvisningstekster, Gem grå ved samme fil, flere programmer, alder, tidligere filer) og Vis serviceforslag i Find enhed (ét/to programmer, sortering, pris-tilstande, × n, 20 + Vis alle, søgning, intet skrevet, ingen priser uden Se), 375 px – egen tom database
    ('kundekort_295_http_test', [], (S, F)),     # #295: kundekortets ruter – Se/Koncernstruktur, 409, aktivitetslog, Se som, Kundematch afløst (410) – egen tom database. Afløser kundematch_230_ui_test, kundekort_259_ui_test, ansvarlig_228_ui_test og kundematch_alle_270_ui_test (Kundematch-kassen afløses af Kundestruktur i PR A2)
    ('kundekort_295_ui_test', [], (S, F, B)),   # #295 PR A2: kundekortets brugerflade – liste, søgning, kort, forslag, Læg under/alle/sammen/Del op/Flyt/Løsn, afvis, Uden debitor, kontakter pr. debitor (E2), Gælder for (E3), Kundestruktur, rettigheder, 375 px – egen tom database
    ('kundekort_placering_ui_test', [], (S, F, B)),   # #324: Vis linjerne i Uden debitor, forslaget og vinduet Placér på …, grundlaget, landing på Cisco-kontoens ID (to konti med samme navn), intet gemt, 375 px – egen tom database
    ('kundekort_295_a3_ui_test', [], (S, F, B)),   # #295 PR A3: Min uge pr. koncern (＋, Uden debitor, landing), kolonnerne Koncern/Debitor, Vis fornyelser, debitorer i gentegningskladde og Renewal-tilbud (E6), 375 px – egen tom database
    ('hovedkontrakt_295_b1_ui_test', [], (S, F, B)),   # #295 B1: kolonnen Hovedkontrakt (ikke standard) i overblikket og QS-listen, kundekortets grupper pr. hovedkontrakt (fold ud, tastatur, Vis alle n), søgning, Se, 375 px – egen tom database
    ('hovedkontrakt_295_b2_ui_test', [], (S, F, B)),   # #295 B2: kladdens forslag (én/flere debitorer, Kopiér, spærret, uden debitor, Saml alt), tilbuddets hjælpetekst (Debitor nr., EA uden), uden Navision-data, 375 px – egen tom database
    ('serviceansvarlig_229_ui_test', [], (S, F, B)),   # #229: Ret serviceansvarlig – vinduet, forhåndsvisning, gem, usikker konto, ændret imens, Brug automatisk, rettigheder, Se som, 375 px – egen tom database
    ('flere_ansvarlige_235_ui_test', [], (S, F, B)),   # #235: kassen Flere serviceansvarlige – placering, rækker, søgning, #229's vindue, gem, Opdatér, Vis i Fornyelsesoverblik, rettigheder, Se som, 375 px – egen tom database
    ('smaa_256_ui_test', [], (S, F, B)),           # #256: Min uge og PMC-arket med valutaen fra indstillingen, Kritisk uden PMC, aktivitetsloggens antal rækker, seneste Subscriptions-import, Flere serviceansvarlige uden kundekort – egen tom database
    ('hwcalc_291_ui_test', [], (S, F, B)),         # #291: /api/hwcalc/xlsx (rettighed, 400 ved forkert fil, Se som, log uden kundedata, intet gemt), menupunkt, Min menu, Hjælp, trækfelt, tilstande, 375 px – egen tom database
    ('slutkunder_272_ui_test', [], (S, F, B)),     # #272: /api/preview-import og /api/import med koncernvalget, valglisten med antal, Opret tilbud med alle linjer, flere GU'er uden koncernvalg – egen tom database
    ('temaer_275_http_test', [], (S, F)),         # #275 (v1.60.0, PR A): sæsontemaernes ruter – kun administrator, Se som, 409, billedrutens sikkerhedsoverskrift, log, Vis sæsonpynt – egen tom database
    ('temaer_275_ui_test', [], (S, F, B)),        # #275 (v1.60.0, PR B): sæsontemaer i brugerfladen – Jul af sig selv, bånd, menu, sne, figur, hue, Skjul pynt, Min profil, System (kontroldialog, overlap, pladser, Forhåndsvis, Stop, Fjern), 375 px – egen tom database (genstarter med simuleret dato)
    ('portal_http_test', [], (S, F)),             # #95 fase B1 (v1.39.0): kundeportalens ruter og ret – egen tom database
    ('portal_ui_test', [], (S, F, B)),            # #95 fase B2 (v1.39.0): Kundeportal i kundekartoteket og "Vis som kunde" – egen tom database
    ('portal_219_ui_test', [], (S, F, B)),        # #219 (v1.47.0): "Log ind i kundeportal" – login-forhåndsvisning og Overblik, 375 px – egen tom database
    # Fælles gruppe fra tom database: testene herunder tåler hinandens data, men ikke rettighedsændringer fra
    # access_test/teams-testene (de giver 403 "Uden valgt profil …"). Derfor starter gruppen altid med frisk database.
    ('fx_test', [], (S, F, B)),
    ('export_test', [], (S,)),
    ('period_ui_test', [], (S, B)),
    ('status_category_ui_test', [], (S, B)),
    ('journal_error_ui_test', [], (S, B)),
    ('update_ui_test', [], (S, B)),
]
REST_SERVER = [  # resten af servertestene (~6-7 min.) – kun lokalt/manuelt (suite "full")
    # Ustabil (#70-fund): fejler ca. 1 af 3 gange, fordi historikvinduet ikke når at åbne inden for testens faste
    # ventetid på 0,7 sek. Ikke i ci, indtil testen er gjort stabil i en særskilt opgave. Kører stadig i "full".
    ('activity_ui_test', [], (S, F, B)),
    ('renewal_ui', [], (S, B, 'after:renewal_v127_ui_test', 'kunfejl')),
    ('recon_ui', [], (S, B, 'after:renewal_ui', 'kunfejl')),
    ('kam_ui_test', [], (S, B, 'after:ea_test', 'kunfejl')),
    ('teams_ui_test', [], (S, F, B)),
    ('home_access_test', [], (S, F, B)),
    ('ea_accounts_ui_test', [], (S, F, B)),
    ('ea_fy27_ui_test', [], (S, F, B)),
    ('basket_ui_test', [], (S, F, B)),
    ('subs_search_ui_test', ['ark'], (S, F, B)),
    # Ustabil (som activity_ui_test): fejler ind imellem ved "Profil og bruger kan ikke hentes ved opstart"
    # (30 sek. ventetid) – også på main. Ikke i ci, før den er gjort stabil i en særskilt opgave.
    ('home_speed_ui_test', [], (S, F, B)),
    # Fælles gruppe fra tom database (ellers skjuler rettigheder fra testene ovenfor menupunkterne → timeout)
    ('speed_ui_test', [], (S, F, B)),
    ('wait_ui_test', [], (S, B)),
    ('ui_test', [], (S, B, 'kunfejl')),
    ('sidebar_test', [], (S, B, 'kunfejl')),
    ('cf_ui_test2', [], (S, B, 'kunfejl')),
]
SLOW = [  # store datamængder (~5-6 min.) – kun lokalt/manuelt
    ('speed_test', [], ()),
    ('large_import_test', [], (S,)),
]
SUITES = {}


def tid(test):
    """Testens nøgle: navnet, plus argumenterne når den har nogen (fx "subs_search_ui_test ark")."""
    return ' '.join([test[0], *test[1]])


def dep_of(test):
    return next((r[6:] for r in test[2] if r.startswith('after:')), None)


def ordered(tests):
    """Kæder (X → testen efter X → …) placeres samlet lige efter X, så de kører i samme database."""
    deps = {tid(t): dep_of(t) for t in tests}
    children = {}
    for t in tests:
        if deps[tid(t)]:
            children.setdefault(deps[tid(t)], []).append(t)
    out = []

    def add(t):
        out.append(t)
        for c in children.get(tid(t), []):
            add(c)
    for t in tests:
        if not deps[tid(t)] or deps[tid(t)] not in deps:
            add(t)
    return out


def build_suites():
    SUITES['core'] = CORE
    SUITES['ci'] = CORE + ordered(CI_SERVER)
    SUITES['full'] = CORE + ordered(CI_SERVER + REST_SERVER)
    SUITES['slow'] = SLOW
    SUITES['all'] = SUITES['full'] + SLOW


# ------------------------------------------- hjælpere -------------------------------------------
FORBIDDEN_SUFFIX = ('.db', '.db-wal', '.db-shm', '.db-journal', '.sqlite', '.sqlite3', '.log', '.env',
                    '.pem', '.key', '.pfx', '.p12', '.csv', '.xls', '.xlsm', '.pdf')
FORBIDDEN_DIRS = {'backups', 'logs', 'exports', 'uploads', 'files_in', 'kamtest', 'mail_bilag', 'release', '.git'}


def _inside_repo(rel):
    """Sand, når stien er en almindelig fil inde i repoet: ingen link i stien og intet, der peger uden for repoet."""
    root = REPO.resolve()
    p = REPO
    for part in Path(rel).parts:
        if part in ('', '.', '..'):
            return False
        p = p / part
        if p.is_symlink():
            return False
    try:
        p.resolve().relative_to(root)
    except (ValueError, OSError):
        return False
    return p.is_file()


def tracked_files():
    """KUN versionsstyrede filer (git ls-files --cached). Lokale filer, git ikke kender (fx en eksport, der ligger i
    mappen), kommer aldrig med – heller ikke når de ikke er nævnt i .gitignore. Links (også versionsstyrede, mode
    120000) og stier uden for repoet afvises. Returnerer (tilladte, afviste)."""
    try:
        out = subprocess.run(['git', '-C', str(REPO), 'ls-files', '-z', '--cached', '--stage'],
                             capture_output=True, check=True).stdout
    except (OSError, subprocess.CalledProcessError):
        raise SystemExit('STOP: runneren skal køres fra en git-checkout (git ls-files bruges til at vælge sikre filer).')
    ok, rejected = set(), set()
    for entry in out.decode('utf-8').split('\0'):
        if not entry:
            continue
        meta, _, rel = entry.partition('\t')
        mode = meta.split(' ', 1)[0]
        if mode == '160000':          # undermodul – ikke en fil
            continue
        if mode == '120000' or not _inside_repo(rel):
            if (REPO / rel).exists() or (REPO / rel).is_symlink():
                rejected.add(rel)
            continue
        ok.add(rel)
    return sorted(ok), sorted(rejected)


def make_workdir():
    work = Path(tempfile.mkdtemp(prefix='crm-test-'))
    n = 0
    files, rejected = tracked_files()
    if rejected:
        print(f'Springer over (link eller sti uden for repoet): {", ".join(rejected)}', flush=True)
    for rel in files:
        parts = Path(rel).parts
        if any(p in FORBIDDEN_DIRS for p in parts[:-1]) or rel.lower().endswith(FORBIDDEN_SUFFIX):
            continue  # dobbelt sikring – .gitignore dækker det allerede
        if rel.lower().endswith('.xlsx') and parts[0] != 'testdata':
            continue  # kun syntetiske testfiler
        dst = work / rel
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(REPO / rel, dst, follow_symlinks=False)
        n += 1
    bad = [str(p.relative_to(work)) for p in work.rglob('*')
           if p.is_symlink() or (p.is_file() and (p.name.lower().endswith(FORBIDDEN_SUFFIX) or p.name.startswith('renewals.db')))]
    if bad:
        shutil.rmtree(work, ignore_errors=True)
        raise SystemExit(f'STOP: forbudte filer ville komme med i testmappen: {bad}')
    return work, n


def port_busy():
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(0.5)
        return s.connect_ex(('127.0.0.1', PORT)) == 0


def child_env(work=None):
    env = dict(os.environ)
    if work is not None:
        # Samme som app.py's første linjer: den medfølgende xlsxwriter_vendor.zip på stien. Tests, der importerer
        # moduler uden app.py (fx renewal_rules_test), må ikke afhænge af en globalt installeret xlsxwriter.
        env['PYTHONPATH'] = os.pathsep.join(x for x in (str(work / 'xlsxwriter_vendor.zip'), env.get('PYTHONPATH', '')) if x)
    env['PYTHONDONTWRITEBYTECODE'] = '1'
    env['PYTHONIOENCODING'] = 'utf-8'
    env['PYTHONUTF8'] = '1'
    # Forbindelser til det lokale program må aldrig gå via en proxy
    for k in ('NO_PROXY', 'no_proxy'):
        env[k] = ','.join(x for x in (env.get(k, ''), '127.0.0.1', 'localhost') if x)
    # app.py åbner en browserfane ved start – peg den på en kommando, der intet gør
    env['BROWSER'] = f'"{sys.executable}" -c "pass"'
    return env


LOCAL = urllib.request.build_opener(urllib.request.ProxyHandler({}))


def _popen_kwargs():
    if os.name == 'nt':
        return {'creationflags': subprocess.CREATE_NEW_PROCESS_GROUP}
    return {'start_new_session': True}


def _group_alive(pgid):
    """Lever der en (ikke-zombie) proces i runnerens egen procesgruppe? Kun denne gruppe undersøges."""
    proc_dir = Path('/proc')
    if proc_dir.is_dir():   # Linux: læs gruppe og tilstand direkte, så zombier (afsluttede, ikke indsamlede) ikke tæller
        for d in proc_dir.iterdir():
            if not d.name.isdigit():
                continue
            try:
                rest = (d / 'stat').read_text().rsplit(')', 1)[1].split()
            except (OSError, IndexError):
                continue
            if len(rest) > 2 and rest[2] == str(pgid) and rest[0] != 'Z':
                return True
        return False
    try:             # Mac m.fl.: signal 0 til gruppen (zombier kan tælle med – så venter vi blot til fristen)
        os.killpg(pgid, 0)
        return True
    except (ProcessLookupError, PermissionError, OSError):
        return False


def kill_tree(proc, grace=5):
    """Stop netop den proces, runneren selv har startet, OG alle processer i dens egen procesgruppe – også når
    hovedprocessen allerede er afsluttet, og børn, der ignorerer SIGTERM (SIGKILL efter fristen). Rører ikke andre
    programmer: hver test og serveren startes i sin egen nye gruppe (start_new_session), og kun den gruppe signaleres.

    Windows: processen startes i en ny procesgruppe (CREATE_NEW_PROCESS_GROUP), og `taskkill /T /F` stopper den med
    alle børn, mens hovedprocessen lever. Er hovedprocessen allerede afsluttet, kan Windows ikke længere finde dens
    børn ud fra procestræet (der findes ingen procesgruppe at signalere). Det er en kendt begrænsning: runneren rører
    ikke andre programmer for at finde dem. Port 8765 kontrolleres efter kørslen og meldes, hvis den stadig er optaget."""
    if proc is None:
        return
    if os.name == 'nt':
        if proc.poll() is None:
            subprocess.run(['taskkill', '/PID', str(proc.pid), '/T', '/F'], capture_output=True)
        try:
            proc.wait(grace)
        except subprocess.TimeoutExpired:
            proc.kill()
            proc.wait(grace)
        return
    pgid = proc.pid   # start_new_session=True → gruppens id er hovedprocessens pid
    if proc.poll() is None or _group_alive(pgid):
        try:
            os.killpg(pgid, signal.SIGTERM)
        except (ProcessLookupError, PermissionError, OSError):
            pass
        deadline = time.time() + grace
        while time.time() < deadline and (proc.poll() is None or _group_alive(pgid)):
            time.sleep(0.05)
        if proc.poll() is None or _group_alive(pgid):
            try:
                os.killpg(pgid, signal.SIGKILL)
            except (ProcessLookupError, PermissionError, OSError):
                pass
            deadline = time.time() + grace
            while time.time() < deadline and (proc.poll() is None or _group_alive(pgid)):
                time.sleep(0.05)
    try:
        proc.wait(grace)
    except subprocess.TimeoutExpired:
        pass


class Server:
    """Programmet i testmappen. Kun den proces, runneren selv har startet, stoppes."""
    def __init__(self, work, logdir):
        self.work, self.logdir, self.proc, self.n = work, logdir, None, 0

    def start(self, fresh):
        self.stop()
        if fresh:
            for p in self.work.glob('renewals.db*'):
                p.unlink()
        if port_busy():
            raise RuntimeError(f'port {PORT} er optaget af et andet program – runneren rører det ikke')
        self.n += 1
        log = open(self.logdir / f'server_{self.n}.log', 'wb')
        self.proc = subprocess.Popen([sys.executable, 'app.py'], cwd=self.work, stdout=log, stderr=subprocess.STDOUT,
                                     stdin=subprocess.DEVNULL, env=child_env(self.work), **_popen_kwargs())
        log.close()
        deadline = time.time() + 60
        while time.time() < deadline:
            if self.proc.poll() is not None:
                raise RuntimeError(f'programmet stoppede ved start (exitkode {self.proc.returncode}) – se server_{self.n}.log')
            try:
                with LOCAL.open(URL, timeout=2) as r:
                    if r.status == 200:
                        return
            except OSError:
                time.sleep(0.3)
        raise RuntimeError('programmet svarede ikke inden for 60 sek.')

    def running(self):
        return self.proc is not None and self.proc.poll() is None

    def stop(self):
        kill_tree(self.proc)
        self.proc = None


def have_playwright():
    try:
        r = subprocess.run([sys.executable, '-c', 'from playwright.sync_api import sync_playwright as s\n'
                            'with s() as p: p.chromium.launch().close()'], capture_output=True, timeout=120)
        return r.returncode == 0
    except (OSError, subprocess.TimeoutExpired):
        return False


def run_one(work, logdir, name, args, timeout, key=None):
    log = logdir / (re.sub(r'[^\w.-]+', '_', key or name) + '.log')
    t0 = time.time()
    with open(log, 'wb') as fh:
        proc = subprocess.Popen([sys.executable, f'tests/{name}.py', *args], cwd=work, stdout=fh,
                                stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL, env=child_env(work), **_popen_kwargs())
        try:
            rc = proc.wait(timeout)
            status, detail = ('BESTÅET', '') if rc == 0 else ('FEJLET', f'exitkode {rc}')
        except subprocess.TimeoutExpired:
            status, detail = 'FEJLET', f'timeout efter {timeout} sek. (testen er stoppet)'
        finally:
            kill_tree(proc)
    text = log.read_text(encoding='utf-8', errors='replace')
    n = len(FEJL_LINE.findall(text))
    if status == 'BESTÅET' and n:   # ekstra sikring: en test, der skriver FEJL, er fejlet – også med exitkode 0
        status, detail = 'FEJLET', f'exitkode 0, men {n} FEJL i output'
    elif n:
        detail += f' · {n} FEJL i output'
    return status, detail, time.time() - t0, log


def tail(path, n=30):
    try:
        lines = path.read_text(encoding='utf-8', errors='replace').splitlines()
    except OSError:
        return ''
    # #186 (AFL-I186-8): FEJL-linjer før de sidste n linjer skrives også, så jobloggen i GitHub altid viser alle
    # fejlende kontroller (artefaktet med den fulde log kan ikke altid hentes). Hver med sit afsnit (linje med "N) ...").
    early, sect = [], ''
    for line in lines[:-n] if len(lines) > n else []:
        if re.match(r'^\d+\)\s', line): sect = line
        elif FEJL_LINE.match(line): early.append(f'      [{sect.strip()}] {line.strip()}' if sect else '      ' + line)
    head = (['      Fejlende kontroller tidligere i loggen:'] + early + ['      …']) if early else []
    return '\n'.join(head + ['      ' + line for line in lines[-n:]])


# --------------------------------------------- main ---------------------------------------------
def main():
    build_suites()
    ap = argparse.ArgumentParser(description='Fælles testkørsel for Cisco Renewals Manager (#70)')
    ap.add_argument('--suite', default='ci', choices=sorted(SUITES))
    ap.add_argument('--only', default='', help='kommasepareret liste af testnavne (afhængigheder tages automatisk med)')
    ap.add_argument('--list', action='store_true', help='vis suitens indhold og rækkefølge')
    ap.add_argument('--timeout', type=int, default=300, help='maks. sekunder pr. test (standard 300)')
    ap.add_argument('--keep', action='store_true', help='behold den midlertidige mappe til fejlsøgning')
    ap.add_argument('--report', default='', help='skriv en kort rapport (Markdown) til denne fil')
    ap.add_argument('--logs', default='', help='kopiér logs for fejlede tests (kun syntetiske data) til denne mappe')
    ap.add_argument('--inject-fail', action='store_true', help='tilføj en bevidst fejlende test (bevis for at fejl opdages)')
    ap.add_argument('--inject-hang', action='store_true', help='tilføj en test, der hænger (bevis for timeout og oprydning)')
    a = ap.parse_args()

    plan = list(SUITES[a.suite])
    if a.only:
        every = {tid(t): t for t in SUITES['all']}
        asked = {x.strip() for x in a.only.split(',') if x.strip()}
        # Et navn uden argument vælger alle varianter (fx subs_search_ui_test → cisco og ark)
        want = {k for k, t in every.items() if k in asked or t[0] in asked}
        unknown = {x for x in asked if x not in every and not any(t[0] == x for t in every.values())}
        if unknown:
            print('Ukendte testnavne:', ', '.join(sorted(unknown))); return 2
        for name in list(want):   # tag afhængigheder med (fx renewal_v127_ui_test kræver http_test)
            d = dep_of(every[name])
            while d:
                want.add(d); d = dep_of(every[d])
        plan = [t for t in SUITES['all'] if tid(t) in want]
    if a.inject_fail:
        plan.append(('_injiceret_fejl', [], (S,)))
    if a.inject_hang:
        plan.append(('_injiceret_haeng', [], (S,)))

    if a.list:
        print(f'Suite "{a.suite}" – {len(plan)} tests i denne rækkefølge:')
        for i, t in enumerate(plan, 1):
            req = t[2]
            print(f'  {i:2}. {tid(t)}' + (f'   [{", ".join(req)}]' if req else ''))
        return 0

    print(f'Python {sys.version.split()[0]} · {sys.platform} · ' + (f'udvalg (--only)' if a.only else f'suite "{a.suite}"') + f' · {len(plan)} tests · timeout {a.timeout} sek./test')
    needs_server = any(S in r for _, _, r in plan)
    if needs_server and port_busy():
        print(f'STOP: port {PORT} er optaget (kører programmet allerede?). Luk det, eller kør --suite core. Intet er ændret.')
        return 2
    browser_ok = None
    if any(B in r for _, _, r in plan):
        browser_ok = have_playwright()
        print('Playwright/Chromium:', 'fundet' if browser_ok else 'MANGLER – browsertests markeres som fejlet (springes ikke stille over)')

    work, nfiles = make_workdir()
    logdir = work / '_testlogs'
    logdir.mkdir()
    print(f'Midlertidig testmappe: {work} ({nfiles} filer, ingen databaser/logs/eksporter)', flush=True)
    if a.inject_fail:
        (work / 'tests' / '_injiceret_fejl.py').write_text(
            'import sys\nprint("  FEJL bevidst injiceret fejl (--inject-fail)")\nsys.exit(1)\n', encoding='utf-8')
    if a.inject_hang:
        (work / 'tests' / '_injiceret_haeng.py').write_text(
            'import time\nprint("hænger bevidst (--inject-hang)", flush=True)\ntime.sleep(10**6)\n', encoding='utf-8')

    server = Server(work, logdir)
    results = {}   # navn -> (status, detalje, sek., log, krav)
    interrupted = False

    def on_signal(signum, frame):
        raise KeyboardInterrupt
    for sig in (getattr(signal, 'SIGTERM', None), getattr(signal, 'SIGHUP', None)):
        if sig is not None:
            signal.signal(sig, on_signal)
    try:
        for t in plan:
            name, args, req = t
            key = tid(t)
            dep = next((r[6:] for r in req if r.startswith('after:')), None)
            if dep and results.get(dep, ('',))[0] != 'BESTÅET':
                results[key] = ('IKKE KØRT', f'afhænger af {dep}, som ikke bestod', 0.0, None, req)
                print(f'  IKKE KØRT {key:27} afhænger af {dep}'); continue
            if B in req and not browser_ok:
                results[key] = ('FEJLET', 'Playwright/Chromium mangler', 0.0, None, req)
                print(f'  FEJLET   {key:28} Playwright/Chromium mangler'); continue
            try:
                if F in req:
                    server.start(fresh=True)
                elif S in req and not server.running():
                    server.start(fresh=False)
            except RuntimeError as e:
                server.stop()
                results[key] = ('FEJLET', 'server: ' + str(e), 0.0, None, req)
                print(f'  FEJLET   {key:28} server: {e}'); continue
            status, detail, secs, log = run_one(work, logdir, name, args, a.timeout, key)
            if 'kunfejl' in req and status == 'BESTÅET':
                detail = 'kun programfejl kontrolleres'
            results[key] = (status, detail, secs, log, req)
            print(f'  {status:8} {key:28} {secs:6.1f} s  {detail}', flush=True)
            if status != 'BESTÅET':
                print(tail(log), flush=True)
            if S in req and not server.running():
                print('           (programmet stoppede under testen – startes igen ved næste servertest)')
    except KeyboardInterrupt:
        interrupted = True
        print('\nAfbrudt – rydder op.', flush=True)
    finally:
        server.stop()

    not_run = [tid(t) for t in plan if tid(t) not in results or results[tid(t)][0] == 'IKKE KØRT']
    failed = [(n, r) for n, r in results.items() if r[0] == 'FEJLET']
    passed = [(n, r) for n, r in results.items() if r[0] == 'BESTÅET']
    print()
    print(f'OVERSIGT: {len(passed)} bestået · {len(failed)} fejlet · {len(not_run)} ikke kørt (af {len(plan)})')
    for n, r in failed:
        print(f'  FEJLET: {n} – {r[1]}')
    for n in not_run:
        print(f'  IKKE KØRT: {n}' + (f' – {results[n][1]}' if n in results else ' – afbrudt'))

    if a.logs:
        dst = Path(a.logs); dst.mkdir(parents=True, exist_ok=True)
        for n, r in failed:
            if r[3] and r[3].exists():
                shutil.copy2(r[3], dst / r[3].name)
        if failed:
            for p in logdir.glob('server_*.log'):
                shutil.copy2(p, dst / p.name)
    if a.report:
        lines = [f'### Testkørsel – suite `{a.suite}`', '',
                 f'**{len(passed)} bestået · {len(failed)} fejlet · {len(not_run)} ikke kørt** '
                 f'(Python {sys.version.split()[0]}, {sys.platform})', '',
                 '| # | Test | Resultat | Tid | Bemærkning |', '|---|---|---|---|---|']
        for i, t in enumerate(plan, 1):
            n = tid(t)
            r = results.get(n, ('IKKE KØRT', 'afbrudt', 0.0, None, ()))
            lines.append(f'| {i} | {n} | {r[0]} | {r[2]:.1f} s | {r[1]} |')
        Path(a.report).write_text('\n'.join(lines) + '\n', encoding='utf-8')

    if a.keep:
        print(f'Testmappen er bevaret: {work}')
    else:
        shutil.rmtree(work, ignore_errors=True)
        print('Midlertidig testmappe slettet.' if not work.exists() else f'ADVARSEL: kunne ikke slette {work}')
    if needs_server:
        print(f'Port {PORT} efter kørslen:', 'STADIG OPTAGET – undersøg!' if port_busy() else 'fri (runnerens program er stoppet)')
    return 1 if (failed or not_run or interrupted) else 0


if __name__ == '__main__':
    sys.exit(main())
