"""#257 del 1 (ejerens beslutning 08-11-2026, issuecomment-6726693411; i del 1 efter beslutningen 09-11-2026):
kobling af en PMC- eller QS-række til Ciscos linje på instansnummer + serviceniveau (+ slutdato).

Reglen står kun her og bruges af Fornyelsesoverblikket (PMC-koblingen og Servicetilstand i `renewal._rebuild`) og af
QS-matchet (`qs.classify`):
1. Blandt Ciscos linjer med samme instansnummer vælges den ene linje med samme serviceniveau som rækken.
2. Er der flere med samme serviceniveau, vælges den ene, hvis slutdato er rækkens slutdato.
3. Er der stadig flere eller ingen, giver reglen intet valg (None). Så gælder den hidtidige regel uændret – intet gættes.
   For PMC-arket: rækken følger instansnummeret som før (Datakontrol 3 viser, hvis den passer til flere linjer). For QS:
   én Cisco-linje på instansnummeret er et match som før; flere er "Kræver afklaring" som før.
4. Uden serviceniveau i rækken gælder den hidtidige regel (instans, ellers serie) uændret.
#207 (serienummeret kun når instansnummeret ikke findes hos Cisco) og #252 (tommarkører) gælder uændret – rækkerne er
allerede renset med `blanks.clean`, før de kommer hertil."""
import history


def norm(v):
    """Serviceniveau og instansnummer sammenlignes som history._norm (uden forskel på store/små bogstaver og mellemrum)."""
    return history._norm(v)


def pick(cands, level, end, level_of, end_of):
    """Den ene kandidat (Ciscos linjer med rækkens instansnummer), der passer på serviceniveau – ellers også på slutdato.
    level/end: rækkens serviceniveau og slutdato ('YYYY-MM-DD' eller ''). level_of/end_of: læser kandidatens værdier.
    Returnerer kandidaten eller None (ingen eller flere – så gælder den hidtidige regel)."""
    lv = norm(level)
    if not lv:
        return None
    same = [x for x in cands if norm(level_of(x)) == lv]
    if len(same) == 1:
        return same[0]
    e = str(end or '')[:10]
    if len(same) > 1 and len(e) == 10:
        same = [x for x in same if str(end_of(x) or '')[:10] == e]
        if len(same) == 1:
            return same[0]
    return None
