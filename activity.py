"""v1.30.0 (roadmap punkt 10, issue #28): fælles aktivitetslog – hvem gjorde hvad, hvornår og hvorfor.

Første etape af ejerens roadmap (22-10-2026). Loggen er fundamentet for kontrolpunkter, opgaver, risiko og målinger.

Regler:
* Kan kun tilføjes til. Databasen afviser ændring og sletning (triggere), og hver hændelse forsegles med en hash af
  den forrige (tabellen activity_seal). "Kontrollér loggen" genberegner kæden og viser, om noget er brudt.
* Serveren sætter aktøren ud fra profilskifteren (set_context i app.py). Browseren kan ikke sende et navn til loggen.
  Profilen er en TESTSIMULERING, ikke et login – hændelserne mærkes "testprofil" og vises sådan.
* Hændelsen skrives i samme transaktion som ændringen: ingen ændring uden loghændelse, ingen hændelse uden ændring.
* Dataminimering: loggen gemmer nøgler, kunde (til søgning) og de ændrede værdier – ikke hele rækker eller filer.
* Hændelser fra før v1.30.0 findes kun i de gamle tabeller (statushændelser, periodehistorik, ansvarsskift) og vises
  som "Ikke registreret (før v1.30.0)". Der opdigtes ingen person og intet tidspunkt.
* Intet slettes. Opbevaringstid fastsættes af Atea senere (CX-16).
"""
import datetime
import hashlib
import json
import sqlite3
import threading

APP_VERSION = ''          # sættes af app.py ved start
SINCE = 'v1.30.0'

# Fast hændelseskatalog: kode -> dansk tekst. Automatiske hændelser formuleres neutralt (fx "Tilbud gemt", aldrig "sendt").
CATALOG = {
    'line_status': 'Status på kunden ændret',
    'line_comment': 'Kommentar ændret',
    'line_follow_pmc': 'Følger PMC-arket igen',
    'line_dismiss': 'Ciscos fornyelsessignal afvist',
    'sub_status': 'Subscription-status ændret',
    'sub_notice': 'Subscription-note ændret',
    'sub_agent': 'Subscription-ansvarlig ændret',
    'subs_transfer': 'Subscription overdraget',
    'quote_created': 'Tilbud oprettet',
    'quote_updated': 'Tilbud opdateret',
    'quote_new_version': 'Ny tilbudsversion gemt',
    'quote_status': 'Tilbudsstatus ændret',
    'quote_owner': 'Tilbudsansvarlig ændret',
    'quote_archive': 'Tilbud arkiveret',
    'quote_restore': 'Tilbud hentet fra arkiv',
    'quote_trash': 'Tilbud lagt i papirkurv',
    'quote_untrash': 'Tilbud hentet fra papirkurv',
    'quote_booked': 'Tilbud booket',
    'quote_reopened': 'Tilbud genåbnet',
    'quote_all_declined': 'Tilbud afsluttet – alle linjer fravalgt (intet booket)',
    'quote_booking_cancelled': 'Booking annulleret',
    'manual_booked_released': 'Manuel Booket ophævet',
    'booked_coverage_seen': 'Afvigelse i bookede dækning set',   # v1.37.1 (#88 del 1): kun en markering – intet andet ændres
    'import_ccwr': 'Cisco-data (CCW-R) importeret',
    'ccwr_minor_purged': 'Minor-linjer uden Service SKU frasorteret/slettet (CCW-R Services)',   # #200: kun antal
    'import_pmc': 'PMC-ark importeret',
    'import_qs': 'QS-fil importeret',   # #66
    'import_subs': 'Subscription-ark importeret',
    'import_ea': 'EA-fil importeret',
    'export': 'Data eksporteret',
    'user_access': 'Teams og rettigheder ændret',
    'access_role_changed': 'Rolle oprettet eller ændret',      # v1.36.0 (#55)
    'access_team_changed': 'Team oprettet eller ændret',       # v1.36.0 (#55)
    'access_migrated': 'Adgangsmodel overført (teams, roller og undtagelser)',   # v1.36.0 (#55)
    'employee_saved': 'Medarbejder gemt',
    'employee_photo': 'Profilbillede ændret',          # v1.36.1 (#102)
    'postman_changed': 'Ugens postmand ændret',          # v1.36.1 (#102): deltagere/rækkefølge (gælder fra næste mandag)
    'customer_saved': 'Kundekort gemt',
    'contact_saved': 'Kontaktperson gemt',
    'alias_saved': 'Kundenavn koblet (alias)',
    'koncern_saved': 'Koncernkort gemt',
    'koncern_link': 'Kundenavn koblet til koncern',
    'koncern_move': 'Selskab flyttet',
    'koncern_contact': 'Koncernkontakt gemt',
    # #230 (v1.50.0): debitornummer og -navn fra QS – kundekort, aliaser og Kundematch
    'debitor_card_created': 'Kundekort oprettet fra QS (nyt debitornummer)',
    'debitor_renamed': 'Nyt Debitor Navn fra QS – det gamle navn er gemt som alias',
    'debitor_display_renamed': 'Nyt Look-Up Customer Name fra QS – kun kundekortets visningsnavn er ændret',   # #259
    'debitor_primary': 'Hovednavn skiftet (anden hoveddebitor)',
    'debitor_removed': 'Debitornummer fjernet fra kundekortet',
    'customer_alias_added': 'Alias tilføjet på kundekortet',
    'customer_alias_removed': 'Alias fjernet fra kundekortet',
    'kundematch_decided': 'Afgørelse i Kundematch',
    'kundematch_undone': 'Afgørelse i Kundematch fortrudt',
    # #229 (v1.52.0): serviceansvarlig sat manuelt for en kunde (eller én Cisco-konto ved usikkert kundematch)
    'owner_rule_set': 'Serviceansvarlig sat manuelt for kunden',
    'owner_rule_removed': 'Manuel serviceansvarlig fjernet (automatisk ansvarlig)',
    # #295 (v1.58.0): kundekortet på Navision-debitorer – teamets handlinger (én hændelse pr. debitor/konto/aftale)
    'kk_under': 'Debitor lagt under en koncern',
    'kk_merge': 'Debitorer lagt sammen',
    'kk_release': 'Debitor løsnet fra koncernen',
    'kk_split': 'Sammenlagte debitorer delt op',
    'kk_move': 'Debitor flyttet til en anden koncern',
    'kk_suggestion_rejected': 'Forslag afvist (ikke samme koncern)',
    'kk_suggestion_restored': 'Afvist forslag fortrudt',
    'kk_undone': 'Handling på kundekortet fortrudt',
    'kk_account_placed': 'Cisco-konto uden debitor placeret på en debitor',
    'kk_account_released': 'Placering af Cisco-konto løsnet',
    'kk_sub_linked': 'Aftale knyttet til en debitor',
    'kk_sub_placed': 'Aftale placeret på en koncern',
    'kk_sub_released': 'Aftalens debitor/placering løsnet',
    'kk_upgraded': 'Kundekortene omsat til Navision-debitorer (opgradering)',
    'target_set': 'Kvartalsmål ændret',
    'ea_status': 'EA-vurdering ændret',
    'setting_changed': 'Indstilling ændret',
    'period_closed': 'Periode lukket – Cisco viser en ny periode',
    'period_restored': 'Status/kommentar ført tilbage til linjens nuværende periode',   # #257 del 1 (krav 3)
    # v1.31.0 (#59): fornyelseskurve
    'basket_created': 'Gentegningskladde oprettet',
    'basket_updated': 'Gentegningskladde rettet',
    'basket_line_added': 'Linje lagt i gentegningskladde',
    'basket_line_removed': 'Linje fjernet fra gentegningskladde',
    'basket_line_moved': 'Linje flyttet mellem gentegningskladder',
    'basket_closed': 'Gentegningskladde afsluttet',
    'basket_cancelled': 'Gentegningskladde annulleret',
    'basket_reopened': 'Gentegningskladde genåbnet',
    # #95 fase B (v1.39.0): kundeportal – kun ID'er logges (ingen navne eller e-mailadresser)
    'portal_user_created': 'Kundebruger oprettet (kundeportal)',
    'portal_user_revoked': 'Kundebruger tilbagekaldt (kundeportal)',
    'portal_access_changed': 'Kundebrugers adgang til kundekonti ændret',
    'portal_preview': 'Vist som kunde (kundeportal)',
    # #219 (v1.47.0): intern login-forhåndsvisning fra kundekartoteket – kun medarbejder og GU (ID'er)
    'portal_login_preview': 'Logget ind i kundeportalens forhåndsvisning (intern)',
    'deadline_extended': 'Behandlingsfrist forlænget',
    'deadline_carried': 'Behandlingsfrist overført ved flytning',
    # v1.37.0 (#74, PR 2): sammenhold med CCWR-eksport
    'basket_compared': 'Gentegningskladde sammenholdt med CCWR-eksport',
    'basket_line_pending_decline': 'Linje foreløbigt fravalgt i gentegningskladde',
    'basket_line_kept_missing': 'Linje beholdt – mangler i Cisco-eksporten',
    # #183 (v1.40.0): lokal login – aldrig selve adgangskoden eller startkoden
    'login_setup': 'Første administrator oprettet (login)',
    'login': 'Logget ind',
    'login_failed': 'Mislykket login',
    'logout': 'Logget ud',
    'login_created': 'Login oprettet (startkode)',
    'login_reset': 'Ny startkode givet',
    'password_changed': 'Adgangskode skiftet',
    'view_as_started': 'Administrator ser programmet som en anden (kun visning)',
    'view_as_stopped': 'Administrator tilbage som sig selv',
    # #275 (v1.60.0, T10): sæsontemaer – kun navn, version, periode og pladser (aldrig filer eller billeder)
    'theme_uploaded': 'Sæsontema uploadet',
    'theme_replaced': 'Sæsontema erstattet med en nyere version',
    'theme_removed': 'Sæsontema fjernet',
    'theme_period': 'Sæsontemaets periode ændret',
    'theme_auto': 'Sæsontema: Automatisk slået til/fra',
    'theme_places': 'Sæsontemaets pladser ændret',
    'theme_stopped': 'Sæsontema stoppet for denne periode',
    # #329 (v1.62.2): Ciscos prisliste – kun antal og ikrafttrædelsesdato (aldrig priser)
    'price_list_imported': 'Cisco-prisliste indlæst',
    # #347 (v1.65.0): Ciscos listepriser (GPL) – kun antal og Ciscos dato (aldrig priser)
    'gpl_list_imported': 'Ciscos listepriser (GPL) indlæst',
    # #348 (v1.66.0): Service til produkt – kun serviceprogram, Ciscos dato og antal (aldrig priser)
    'stp_file_imported': 'Service til produkt indlæst',
}
SOURCES = {'manuel': 'Manuel', 'import': 'Import', 'automatisk': 'Automatisk', 'system': 'System'}
# Hvilken funktion (users.py) man skal kunne SE for at se historikken på en enhed. Øvrige typer: kun administrator.
ENTITY_FUNC = {'line': 'renewal', 'pmc_line': 'renewal', 'subscription': 'subs', 'quote': None, 'basket': 'renewal',
               'portal_user': 'portal', 'portal_gu': 'portal'}   # #95/#219: kundebrugerens historik kræver se-ret til kundeportalen
ENTITY_LABELS = {'line': 'Fornyelseslinje', 'pmc_line': 'PMC-linje', 'subscription': 'Subscription', 'quote': 'Tilbud',
                 'import': 'Import', 'export': 'Eksport', 'user': 'Bruger', 'role': 'Rolle', 'team': 'Team', 'customer': 'Kunde', 'koncern': 'Koncern', 'debitor': 'Debitor',
                 'target': 'Kvartalsmål', 'setting': 'Indstilling', 'ea': 'EA', 'basket': 'Gentegningskladde',
                 'portal_user': 'Kundebruger', 'portal_gu': 'Kundeportal (GU)', 'theme': 'Sæsontema'}

_ctx = threading.local()
# Felternes egne grænser er 3.000 tegn (kommentar, note, status). Før/efter gemmes med hele værdien op til VALUE_MAX;
# en længere værdi (kun muligt ved fremtidige felter) afkortes synligt med en markering – aldrig stiltiende.
VALUE_MAX = 10000
DETAILS_MAX = 8000


def set_context(actor='', kind=''):
    """Kaldes af serveren for hver forespørgsel. kind: 'testprofil', 'ingen profil' eller 'system'."""
    _ctx.actor = str(actor or '')[:120]
    _ctx.kind = kind or ('testprofil' if actor else 'ingen profil')


def clear_context():
    _ctx.actor, _ctx.kind = '', ''


def current():
    return getattr(_ctx, 'actor', '') or '', getattr(_ctx, 'kind', '') or 'system'


def setup(c):
    c.execute('CREATE TABLE IF NOT EXISTS activity_log (id INTEGER PRIMARY KEY, ts TEXT NOT NULL, actor TEXT NOT NULL DEFAULT \'\', '
              "actor_kind TEXT NOT NULL DEFAULT '', source TEXT NOT NULL DEFAULT 'manuel', entity_type TEXT NOT NULL, "
              "entity_key TEXT NOT NULL DEFAULT '', period TEXT NOT NULL DEFAULT '', customer TEXT NOT NULL DEFAULT '', "
              "action TEXT NOT NULL, field TEXT NOT NULL DEFAULT '', old_value TEXT NOT NULL DEFAULT '', new_value TEXT NOT NULL DEFAULT '', "
              "reason TEXT NOT NULL DEFAULT '', ref TEXT NOT NULL DEFAULT '', details TEXT NOT NULL DEFAULT '{}', app_version TEXT NOT NULL DEFAULT '')")
    c.execute('CREATE INDEX IF NOT EXISTS activity_entity ON activity_log(entity_type, entity_key)')
    c.execute('CREATE INDEX IF NOT EXISTS activity_ts ON activity_log(ts)')
    c.execute('CREATE TABLE IF NOT EXISTS activity_seal (id INTEGER PRIMARY KEY, hash TEXT NOT NULL)')
    for t, what in (('activity_log', 'Aktivitetsloggen'), ('activity_seal', 'Aktivitetsloggens forsegling')):
        c.execute(f"CREATE TRIGGER IF NOT EXISTS {t}_no_update BEFORE UPDATE ON {t} BEGIN SELECT RAISE(ABORT,'{what} kan ikke ændres'); END")
        c.execute(f"CREATE TRIGGER IF NOT EXISTS {t}_no_delete BEFORE DELETE ON {t} BEGIN SELECT RAISE(ABORT,'{what} kan ikke slettes'); END")


def _s(v, n=200):
    if v is None:
        return ''
    return str(v)[:n]


def _value(v):
    """Før/efter-værdi: hele teksten. Kun over VALUE_MAX afkortes den – og så med en tydelig markering og den fulde længde."""
    t = '' if v is None else str(v)
    if len(t) <= VALUE_MAX:
        return t
    return t[:VALUE_MAX] + f' … [afkortet i loggen – {len(t)} tegn i alt]'


def _details(d):
    """Detaljer gemmes altid som gyldig JSON. Er de for store, gemmes en markering og nøglerne – aldrig et halvt objekt."""
    raw = _payload(d or {})
    if len(raw) <= DETAILS_MAX:
        return raw
    keys = sorted(map(str, d.keys())) if isinstance(d, dict) else []
    return _payload({'afkortet': True, 'oprindelig_længde': len(raw), 'nøgler': keys[:50]})


def _payload(row):
    return json.dumps(row, ensure_ascii=False, sort_keys=True, separators=(',', ':'))


COLS = ('id', 'ts', 'actor', 'actor_kind', 'source', 'entity_type', 'entity_key', 'period', 'customer', 'action', 'field',
        'old_value', 'new_value', 'reason', 'ref', 'details', 'app_version')


def _hash(prev, row):
    return hashlib.sha256((prev + '\n' + _payload({k: row[k] for k in COLS})).encode('utf-8')).hexdigest()


def log(c, action, entity_type, entity_key='', *, field='', old='', new='', period='', customer='', reason='', ref='',
        details=None, source='manuel', actor=None, actor_kind=None):
    """Skriv én hændelse på forbindelsen c (i den igangværende transaktion). Returnerer hændelsens id."""
    if action not in CATALOG:
        raise ValueError('Ukendt hændelse: ' + str(action))
    a, k = current()
    row = {'ts': datetime.datetime.now(datetime.timezone.utc).isoformat(timespec='seconds').replace('+00:00', 'Z'),
           'actor': _s(a if actor is None else actor, 120), 'actor_kind': _s(k if actor_kind is None else actor_kind, 20),
           'source': source if source in SOURCES else 'manuel', 'entity_type': _s(entity_type, 30), 'entity_key': _s(entity_key, 300),
           'period': _s(period, 10), 'customer': _s(customer, 200), 'action': action, 'field': _s(field, 60),
           'old_value': _value(old), 'new_value': _value(new), 'reason': _value(reason), 'ref': _s(ref, 300),
           'details': _details(details), 'app_version': _s(APP_VERSION, 20)}
    cur = c.execute('INSERT INTO activity_log(ts,actor,actor_kind,source,entity_type,entity_key,period,customer,action,field,old_value,'
                    'new_value,reason,ref,details,app_version) VALUES(:ts,:actor,:actor_kind,:source,:entity_type,:entity_key,:period,'
                    ':customer,:action,:field,:old_value,:new_value,:reason,:ref,:details,:app_version)', row)
    row['id'] = cur.lastrowid
    # Efter INSERT holder forbindelsen skrivelåsen, så den forrige forsegling kan ikke ændre sig imens.
    prev = c.execute('SELECT hash FROM activity_seal WHERE id<? ORDER BY id DESC LIMIT 1', (row['id'],)).fetchone()
    c.execute('INSERT INTO activity_seal(id,hash) VALUES(?,?)', (row['id'], _hash(prev[0] if prev else '', row)))
    return row['id']


def log_db(db, action, entity_type, entity_key='', **kw):
    """Som log(), men i sin egen korte transaktion (til hændelser uden anden databaseændring, fx eksport)."""
    with sqlite3.connect(db, timeout=30) as c:
        return log(c, action, entity_type, entity_key, **kw)


def verify(c):
    """Genberegn kæden. {'ok', 'count', 'broken_at', 'message'}."""
    # Hele kontrollen læser fra ét og samme øjeblik i databasen (én læsetransaktion): hændelser, der gemmes imens af andre,
    # er ikke med – så en samtidig gemning kan aldrig give falsk alarm. Er forbindelsen allerede i en transaktion,
    # bruges den.
    own = not c.in_transaction
    if own:
        c.execute('BEGIN')
    try:
        return _verify(c)
    finally:
        if own and c.in_transaction:
            c.execute('ROLLBACK')


def _verify(c):
    cur = c.cursor()
    cur.row_factory = sqlite3.Row
    prev, n = '', 0
    cols = ','.join('l.' + k for k in COLS)
    # Hændelser og forseglinger hentes i ÉN forespørgsel (og samme læsetransaktion).
    for r in cur.execute(f'SELECT {cols}, s.hash AS seal FROM activity_log l LEFT JOIN activity_seal s ON s.id=l.id ORDER BY l.id'):
        n += 1
        d = dict(r)
        h = d.pop('seal')
        if h is None or h != _hash(prev, d):
            return {'ok': False, 'count': n, 'broken_at': d['id'],
                    'message': f'Loggen er ikke intakt fra hændelse nr. {d["id"]}. Kontakt administratoren.'}
        prev = h
    orphan = c.execute('SELECT COUNT(*) FROM activity_seal s LEFT JOIN activity_log l ON l.id=s.id WHERE l.id IS NULL').fetchone()[0]
    if orphan:
        return {'ok': False, 'count': n, 'broken_at': None, 'message': 'Der findes forseglinger uden hændelse – loggen er ikke intakt.'}
    return {'ok': True, 'count': n, 'broken_at': None, 'message': f'Loggen er intakt ({n} hændelser).'}


def _view(r):
    d = dict(r)
    d['label'] = CATALOG.get(d['action'], d['action'])
    d['source_label'] = SOURCES.get(d['source'], d['source'])
    d['entity_label'] = ENTITY_LABELS.get(d['entity_type'], d['entity_type'])
    try:
        d['details'] = json.loads(d.get('details') or '{}')
    except ValueError:
        d['details'] = {}
    return d


def entity(c, items, limit=200):
    """Historik for én eller flere nøgler [(type, key), ...] – nyeste først. Også ældre hændelser fra de gamle tabeller,
    mærket legacy=True (ingen person registreret)."""
    cur = c.cursor()
    cur.row_factory = sqlite3.Row
    out = []
    for et, key in items:
        if not key:
            continue
        out += [_view(r) for r in cur.execute('SELECT * FROM activity_log WHERE entity_type=? AND entity_key=? ORDER BY id DESC LIMIT ?',
                                              (et, str(key), limit))]
        out += _legacy(c, et, str(key))
    out.sort(key=lambda d: d.get('ts') or '', reverse=True)
    return out[:limit]


def _tbl(c, name):
    return bool(c.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (name,)).fetchone())


def _utc(ts):
    """Ældre tabeller gemmer lokal tid uden zone – vises i samme format (UTC) som de nye hændelser."""
    try:
        return datetime.datetime.fromisoformat(str(ts)).astimezone(datetime.timezone.utc).isoformat(timespec='seconds').replace('+00:00', 'Z')
    except (ValueError, TypeError):
        return str(ts or '')


def _legacy_row(ts, action, et, key, old='', new='', note='', period=''):
    return {'id': None, 'ts': _utc(ts) if ts else '', 'actor': '', 'actor_kind': 'før ' + SINCE, 'source': 'manuel', 'source_label': 'Ældre registrering',
            'entity_type': et, 'entity_key': key, 'entity_label': ENTITY_LABELS.get(et, et), 'period': period or '', 'customer': '',
            'action': action, 'label': CATALOG.get(action, action), 'field': '', 'old_value': old or '', 'new_value': new or '',
            'reason': '', 'ref': note, 'details': {}, 'app_version': '', 'legacy': True}


def _legacy(c, et, key):
    """Hændelser, der blev registreret før v1.30.0 – kun det, der faktisk står i de gamle tabeller."""
    out = []
    try:
        if et == 'pmc_line' and _tbl(c, 'pmc_status_events'):
            for ts, old, new, src in c.execute("SELECT changed,old_status,new_status,source FROM pmc_status_events WHERE line_key=? AND changed<?",
                                               (key, _cutoff(c))):
                out.append(_legacy_row(ts, 'line_status', et, key, old, new, {'import': 'ved PMC-import', 'edit': 'rettet i programmet',
                                                                              'follow_pmc': 'følger PMC-arket'}.get(src, src or '')))
        if et == 'line' and _tbl(c, 'pmc_status_events'):
            for ts, old, new in c.execute("SELECT changed,old_status,new_status FROM pmc_status_events WHERE line_key=? AND changed<?",
                                          ('R|' + key, _cutoff(c))):
                out.append(_legacy_row(ts, 'line_status', et, key, old, new, 'rettet i programmet'))
        if et in ('line', 'subscription') and _tbl(c, 'period_history'):
            kind = 'line' if et == 'line' else 'sub'
            # Automatisk (v1.23.0): skrives stadig ved import – vises fra de egne, uforanderlige periodeposter.
            for per, st, cm, arch in c.execute('SELECT period,status,comment,archived FROM period_history WHERE kind=? AND key=?', (kind, key)):
                d = _legacy_row(arch, 'period_closed', et, key, st, '', cm or '', per)
                d.update(legacy=False, actor_kind='system', source='automatisk', source_label='Automatisk')
                out.append(d)
        if et == 'quote' and _tbl(c, 'owner_events') and ':' in key:
            kind, draft = key.split(':', 1)
            ids = [r[0] for r in c.execute("SELECT id FROM quotes WHERE draft=? AND COALESCE(kind,'renewal')=?", (draft, kind))]
            for qid in ids:
                for ts, a, b in c.execute('SELECT changed_at,previous_owner,new_owner FROM owner_events WHERE quote_id=? AND changed_at<?',
                                          (qid, _cutoff(c))):
                    out.append(_legacy_row(ts, 'quote_owner', et, key, a, b))
    except sqlite3.Error:
        return out
    return out


def _cutoff(c):
    """Lokal tid for den første hændelse i den nye log – ældre registreringer før dette tidspunkt vises som ældre."""
    r = c.execute('SELECT MIN(ts) FROM activity_log').fetchone()
    if not r or not r[0]:
        return '9999'
    try:
        t = datetime.datetime.fromisoformat(r[0].replace('Z', '+00:00')).astimezone()
        return t.replace(tzinfo=None).isoformat(timespec='seconds')
    except ValueError:
        return '9999'


def search(c, args, limit=500):
    """Hele loggen (kun administrator): filter på tekst, person, hændelse, type og datoer. Nyeste først."""
    cur = c.cursor()
    cur.row_factory = sqlite3.Row
    where, params = [], []
    q = str(args.get('q', '')).strip()
    if q:
        like = '%' + q.replace('%', '').replace('_', '') + '%'
        where.append('(entity_key LIKE ? OR customer LIKE ? OR ref LIKE ? OR old_value LIKE ? OR new_value LIKE ? OR reason LIKE ?)')
        params += [like] * 6
    # v1.36.0 del B (#55): entity_key filtrerer præcist (før LIMIT), så én brugers historik ikke skjules af andre nøgler,
    # der indeholder samme tal (fx bruger 1 og 21).
    for k in ('actor', 'action', 'entity_type', 'entity_key', 'source'):
        v = str(args.get(k, '')).strip()
        if v:
            where.append(f'{k}=?')
            params.append(v)
    if args.get('from'):
        where.append('ts>=?')
        params.append(str(args['from'])[:10])
    if args.get('to'):
        where.append('ts<?')
        try:
            params.append((datetime.date.fromisoformat(str(args['to'])[:10]) + datetime.timedelta(days=1)).isoformat())
        except ValueError:
            params.append('9999')
    sql = 'SELECT * FROM activity_log' + (' WHERE ' + ' AND '.join(where) if where else '')
    total = c.execute(sql.replace('SELECT *', 'SELECT COUNT(*)', 1), params).fetchone()[0]
    rows = [_view(r) for r in cur.execute(sql + ' ORDER BY id DESC LIMIT ?', params + [min(int(limit), 2000)])]
    actors = [r[0] for r in c.execute("SELECT DISTINCT actor FROM activity_log WHERE actor<>'' ORDER BY actor COLLATE NOCASE")]
    return {'rows': rows, 'total': total, 'actors': actors, 'catalog': CATALOG, 'entities': ENTITY_LABELS, 'since': SINCE}
