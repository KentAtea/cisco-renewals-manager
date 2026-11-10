"""v1.24.0 (issue #18, besluttet af ejeren og den PMC-ansvarlige kollega 21-10-2026): fire overordnede statuskategorier.

De detaljerede kundestatusser bevares. De samles her – ÉT sted – i fire kategorier, som alle beregninger bruger
(Min uge, prognose, kvartalskort, konkurrence, Kundekartotek, EA Finder, PMC-ark og rapporter).

Vigtigt:
* Kategorien Booket er en STATUS. Den er ikke dokumenteret bookingomsætning (se "Faktiske bookinger", TODO 26/27).
* Kategorien Fravalgt er en STATUS. Den er ikke det samme som tabt omsætning.
* Navisions "Fravalgt" (Servicetilstand) tæller i kategorien Fravalgt; kilden vises fortsat som Navision.
"""
import blanks   # #252: tommarkører = tomt felt

NONE, IN_PROGRESS, BOOKED_CAT, DECLINED = 'none', 'in_progress', 'booked', 'declined'
LABELS = {NONE: 'Ikke behandlet', IN_PROGRESS: 'I gang', BOOKED_CAT: 'Booket', DECLINED: 'Fravalgt'}
ORDER = (NONE, IN_PROGRESS, BOOKED_CAT, DECLINED)

# #234 (ejerens beslutning 03-11-2026): "Ingen svar fra kunden" tæller som Fravalgt (før: I gang, #18). Statusteksten bevares;
# kun kategorien er flyttet. Den står sidst i DECLINED_STATUSES, så rækkefølgen af de øvrige fravalgsårsager er uændret.
IN_PROGRESS_STATUSES = ('Afventer kunden', 'Afventer salg', 'Cisco Case', 'Kvalificeret', 'Sendt Til Riga', 'Tilbud sendt', 'Udbud',
                        'Cisco Case Vundet')
BOOKED_STATUSES = ('SFC/SEA', 'Booket', 'Booket til EOS')
DECLINED_STATUSES = ('Take Over', 'Tech refresh', 'Anden partner', 'AP’er fravalgt', 'Cisco Case Tabt', 'Kunden har fravalgt', 'Linje annulleret',
                     'Ingen svar fra kunden')

# Mængder til hurtige opslag. Navnene BOOKED og LOST bruges fortsat i koden ("lost" = kategorien Fravalgt).
BOOKED = frozenset(BOOKED_STATUSES)
DECLINED_SET = frozenset(DECLINED_STATUSES)
LOST = DECLINED_SET
CLOSED = BOOKED | DECLINED_SET   # booket eller fravalgt = ikke længere en åben fornyelse

_ALL = {s: IN_PROGRESS for s in IN_PROGRESS_STATUSES} | {s: BOOKED_CAT for s in BOOKED_STATUSES} | {s: DECLINED for s in DECLINED_STATUSES}


# v1.27.0 (issue #42): tilbudsbehandling = programmets egen markering ud fra gemte tilbud (pmc.link_for_row):
# 'in_quote' (kladde), 'sent' (sendt til kunden/afventer svar) og 'approved' (godkendt) er igangværende behandling.
# 'closed' (fx afvist/udløbet tilbud) og 'not_started' er ikke.
# v1.31.0 (#59): 'in_basket' = linjen ligger i en åben fornyelseskurv (nuværende periode). Afledt – skrives aldrig som status.
# v1.37.0 (#74): 'declined_pending' = fravalgt i et ubooket Renewal-tilbud under behandling (foreløbigt fravalgt) – I gang,
# indtil bookingen (eller "alle fravalgt") skriver det endelige fravalg. Afledt – skrives aldrig som status.
HANDLING_TREATMENTS = frozenset(('in_quote', 'sent', 'approved', 'in_basket', 'declined_pending'))
DERIVED_OFFER = 'Tilbud sendt'
# v1.45.0 (#204, ejerens beslutning 01-11-2026, valg A): Ciscos eksport har en SIGNED-række for linjens næste periode (samme
# kontrakt og instans, start 1–30 dage efter den nuværende slutdato) -> den nuværende periode tæller som Booket, vist som
# "Booket (Cisco)". Afledt – skrives aldrig som status. Fravalgt vinder; en registreret Booket-status er uændret.
DERIVED_CISCO = 'Booket (Cisco)'


def is_optout(selection):
    """PMC-kolonne E "Servicetilstand" = Fravalgt. Tomme, ukendte eller blandede værdier er IKKE Fravalgt."""
    return str(selection or '').strip().casefold() == 'fravalgt'


def classify(status, nav_optout=False, offer='', treatment='', cisco=False):
    """(kategori, afledt status) – den ene fælles regel for alle visninger og beregninger (issue #18 + #42).

    Prioritet (issue #42, ejerens bestilling 22-10-2026):
      1. Servicetilstand (E) = Fravalgt → altid Fravalgt – uanset tilbudsnr., tilbudsbehandling og kundestatus
         (også "Booket"; før v1.27.0 gik Booket forud for Navisions fravalg).
      2. Udfyldt kundestatus → den godkendte mapping fra #18 (en ukendt, udfyldt status tæller som I gang, som før).
         #204: en Booket- eller Fravalgt-status vinder over Ciscos SIGNED-række (cisco=True); en I gang-status gør ikke –
         så giver SIGNED-rækken afledt "Booket (Cisco)", kategori Booket.
      3. Tom kundestatus + tilbudsnr. → afledt status "Tilbud sendt", kategori I gang.
      4. Tom kundestatus + tilbudsbehandling i programmet (uden tilbudsnr.) → I gang.
      5. Ellers → Ikke behandlet.
    Den afledte status vises kun; den overskriver aldrig kildens status (PMC-arket/programmet)."""
    if nav_optout:
        return DECLINED, ''
    # #252: "-", "--", "–" og "N/A" i PMC-arket/QS-filen er et tomt felt – også i en allerede gemt kundestatus og et
    # gemt tilbudsnr. ("-" gav før afledt "Tilbud sendt")
    st = str(blanks.clean(status) or '').strip()
    offer = blanks.clean(offer)
    if st:
        if st in BOOKED:
            return BOOKED_CAT, ''
        if st in DECLINED_SET:
            return DECLINED, ''
    if cisco:
        return BOOKED_CAT, DERIVED_CISCO
    if st:
        return _ALL.get(st, IN_PROGRESS), ''
    if str(offer or '').strip():
        return IN_PROGRESS, DERIVED_OFFER
    if treatment in HANDLING_TREATMENTS:
        return IN_PROGRESS, ''
    return NONE, ''


def category(status, nav_optout=False, offer='', treatment='', cisco=False):
    """Kategori for én linje (se classify). nav_optout=True: Servicetilstand "Fravalgt" i PMC/Navision."""
    return classify(status, nav_optout, offer, treatment, cisco)[0]


def state(status, nav_optout=False, offer='', treatment=''):
    """Min uge-tilstand: 'booked' / 'lost' (= kategorien Fravalgt) / 'open' (= Ikke behandlet eller I gang)."""
    cat = category(status, nav_optout, offer, treatment)
    return 'booked' if cat == BOOKED_CAT else 'lost' if cat == DECLINED else 'open'


def is_booked(status, nav_optout=False):
    """Kategorien Booket (registreret status – ikke dokumenteret bookingomsætning)."""
    return not nav_optout and str(status or '').strip() in BOOKED


def is_closed(status, nav_optout=False):
    """Booket eller Fravalgt = ikke længere en åben fornyelse."""
    return nav_optout or str(status or '').strip() in CLOSED


def sub_category(status):
    """Subscriptions (ejerens beslutning 21-10-2026): Booket → Booket, Fravalgt → Fravalgt, I gang → I gang, tom → Ikke
    behandlet. Cancelled/Expired følger de gældende regler i subscriptions.py (v1.22.0/v1.23.0) og vurderes ikke her."""
    st = str(status or '').strip().casefold()
    return {'booket': BOOKED_CAT, 'fravalgt': DECLINED, 'i gang': IN_PROGRESS, '': NONE}.get(st)


# v1.39.6 (#153, ejerens beslutning 27-10-2026): de fælles målinger for en periode – ÉN formel for Fornyelsesoverblik,
# Subscriptions og Min side. Grundlaget er alle gyldige fornyelser i perioden, også Fravalgt. Fravalgt bliver i nævneren,
# tæller ikke som Booket og ikke som "mangler booking". "Vis fravalgte" er kun en visning og ændrer ikke grundlaget.
# Ingen klassifikation af fravalgsårsager (TODO 41): alle Fravalgt-statusser tæller som Fravalgt.
MISSING_CATS = (NONE, IN_PROGRESS)   # "mangler booking" = Ikke behandlet + I gang


def measure(cats):
    """cats: én kategori pr. fornyelse (allerede uden dubletter). Returnerer antal pr. kategori, grundlag, mangler booking,
    Booket % (Booket / grundlag) og Færdigbehandlet % ((Booket + Fravalgt) / grundlag), afrundet til én decimal.
    Eksempel: 100 fornyelser, 50 Booket og 50 Fravalgt -> 50,0 % Booket, 100,0 % færdigbehandlet, 0 mangler booking."""
    n = dict.fromkeys(ORDER, 0)
    for cat in cats:
        n[cat if cat in n else IN_PROGRESS] += 1   # samme regel som classify: en ukendt kategori tæller som I gang
    basis = sum(n.values())
    pct = lambda x: round(100 * x / basis, 1) if basis else 0
    return {'basis': basis, 'booked': n[BOOKED_CAT], 'declined': n[DECLINED], 'in_progress': n[IN_PROGRESS], 'none': n[NONE],
            'missing': n[NONE] + n[IN_PROGRESS], 'booked_percent': pct(n[BOOKED_CAT]),
            'done_percent': pct(n[BOOKED_CAT] + n[DECLINED])}
