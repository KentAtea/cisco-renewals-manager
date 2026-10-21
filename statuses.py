"""v1.24.0 (issue #18, besluttet af ejeren og den PMC-ansvarlige kollega 21-10-2026): fire overordnede statuskategorier.

De detaljerede kundestatusser bevares. De samles her – ÉT sted – i fire kategorier, som alle beregninger bruger
(Min uge, prognose, kvartalskort, konkurrence, Kundekartotek, EA Finder, PMC-ark og rapporter).

Vigtigt:
* Kategorien Booket er en STATUS. Den er ikke dokumenteret bookingomsætning (se "Faktiske bookinger", TODO 26/27).
* Kategorien Fravalgt er en STATUS. Den er ikke det samme som tabt omsætning.
* Navisions "Fravalgt" (Servicetilstand) tæller i kategorien Fravalgt; kilden vises fortsat som Navision.
"""

NONE, IN_PROGRESS, BOOKED_CAT, DECLINED = 'none', 'in_progress', 'booked', 'declined'
LABELS = {NONE: 'Ikke behandlet', IN_PROGRESS: 'I gang', BOOKED_CAT: 'Booket', DECLINED: 'Fravalgt'}
ORDER = (NONE, IN_PROGRESS, BOOKED_CAT, DECLINED)

IN_PROGRESS_STATUSES = ('Afventer kunden', 'Afventer salg', 'Cisco Case', 'Kvalificeret', 'Sendt Til Riga', 'Tilbud sendt', 'Udbud',
                        'Ingen svar fra kunden', 'Cisco Case Vundet')
BOOKED_STATUSES = ('SFC/SEA', 'Booket', 'Booket til EOS')
DECLINED_STATUSES = ('Take Over', 'Tech refresh', 'Anden partner', 'AP’er fravalgt', 'Cisco Case Tabt', 'Kunden har fravalgt', 'Linje annulleret')

# Mængder til hurtige opslag. Navnene BOOKED og LOST bruges fortsat i koden ("lost" = kategorien Fravalgt).
BOOKED = frozenset(BOOKED_STATUSES)
DECLINED_SET = frozenset(DECLINED_STATUSES)
LOST = DECLINED_SET
CLOSED = BOOKED | DECLINED_SET   # booket eller fravalgt = ikke længere en åben fornyelse

_ALL = {s: IN_PROGRESS for s in IN_PROGRESS_STATUSES} | {s: BOOKED_CAT for s in BOOKED_STATUSES} | {s: DECLINED for s in DECLINED_STATUSES}


def category(status, nav_optout=False):
    """Kategori for én detaljeret status. nav_optout=True: fravalgt i Navision (Servicetilstand "Fravalgt").
    Booket i programmet/arket går forud for Navisions fravalg (som hidtil). En ukendt, udfyldt status (fx fritekst i et
    gammelt ark) tæller som I gang – som før, hvor den talte som åben."""
    st = str(status or '').strip()
    if st in BOOKED:
        return BOOKED_CAT
    if st in DECLINED_SET or nav_optout:
        return DECLINED
    if not st:
        return NONE
    return _ALL.get(st, IN_PROGRESS)


def state(status, nav_optout=False):
    """Min uge-tilstand: 'booked' / 'lost' (= kategorien Fravalgt) / 'open' (= Ikke behandlet eller I gang)."""
    cat = category(status, nav_optout)
    return 'booked' if cat == BOOKED_CAT else 'lost' if cat == DECLINED else 'open'


def sub_category(status):
    """Subscriptions (ejerens beslutning 21-10-2026): Booket → Booket, Fravalgt → Fravalgt, I gang → I gang, tom → Ikke
    behandlet. Cancelled/Expired følger de gældende regler i subscriptions.py (v1.22.0/v1.23.0) og vurderes ikke her."""
    st = str(status or '').strip().casefold()
    return {'booket': BOOKED_CAT, 'fravalgt': DECLINED, 'i gang': IN_PROGRESS, '': NONE}.get(st)
