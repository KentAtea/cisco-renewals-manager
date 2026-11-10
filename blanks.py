"""#252 (ejerens beslutninger 05- og 06-11-2026): tommarkører i PMC-arket og QS-filen.

QS-filen og PMC-arket bruger "-", "--", "–" og "N/A" i stedet for en tom celle. Disse fire værdier (uanset store/små
bogstaver og mellemrum omkring dem) betyder et tomt felt – i alle felter: datoer, Debitor Nummer, KAM, Tilbuds nr.,
Status, Kommentar, Line Cancelled osv. Andre værdier ændres ikke (andre markører kræver ejerens beslutning).

Reglen står kun her og bruges både, når filerne læses, og når allerede gemte værdier læses (gemte data slettes eller
omskrives ikke). En tommarkør er en tom celle, så en tom celle sletter fortsat aldrig en gemt værdi. Ciscos data
(CCW-R) er ikke omfattet."""

MARKERS = frozenset({'-', '--', '–', 'n/a'})   # – = tankestreg (–)


def is_marker(value):
    """True, hvis værdien er en tommarkør."""
    return isinstance(value, str) and value.strip().casefold() in MARKERS


def clean(value):
    """Tom tekst for en tommarkør; alle andre værdier uændret (også None og tal)."""
    return '' if is_marker(value) else value


def clean_dict(d, skip=()):
    """Kopi af en række (dict) med tommarkører som tom tekst. skip: nøgler, der ikke må røres (fx id'er)."""
    return {k: (v if k in skip else clean(v)) for k, v in d.items()}
