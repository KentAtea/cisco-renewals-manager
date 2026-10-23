"""Leverance 4 (#64): intern behandlingsfrist, forlængelse og notifikationer v1.

Regler (ejerens beslutninger på #64 og PR #61, afsnit 3.2):
* Fristen er tre kalendermåneder. Findes dagen ikke i måneden, bruges månedens sidste dag (30-11 -> 28/29-02).
* Fornyelseskurv: fra lagt-i-datoen pr. tilknytning (baskets.py, kolonnen basket_lines.deadline).
* Tilbud: pr. tilbud (type + tilbudsnummer, alle versioner) fra den dokumenterede oprettelsesdato. Tabellen quote_deadlines
  gemmer start og frist ÉN gang – genstart, genindlæsning og opdatering giver aldrig nye tre måneder.
  - Ukendt oprettelsesdato (eksisterende tilbud ved aktivering): fristen starter på aktiveringsdatoen og er registreret
    som "start: aktivering af fristfunktionen". Oprettelsesdatoen forbliver ukendt.
  - Allerede overskredet frist ved aktivering: engangs-overgangsperiode på 21 dage fra aktiveringen, gemt særskilt
    (transition_until). Den oprindelige frist bevares, og overgangen ligner ikke en forlængelse.
* Fristen gælder til og med fristdagen. Dagen efter tæller behandlingen ikke længere som I gang. Intet skrives som status.
* Aktiv forlængelse: forslag = tre kalendermåneder oven i den nuværende frist. Ny dato skal ligge efter den nuværende frist
  og i fremtiden. Årsag er obligatorisk. Logges i den fælles aktivitetslog i samme transaktion.
* En intern frist ændrer aldrig Ciscos datoer, prisbeskyttelse eller tilbuddets gyldighed.
* Notifikationer: 21 dage før den interne frist (kurv/tilbud), 14 dage før prisbeskyttelsen, og én besked om
  overgangsperioden. Én besked pr. objekt og dato. Modtager = ansvarlig (aktiv medarbejder), ellers "Uden ansvarlig".
  Læs/ulæst/slet ændrer kun beskeden. En slettet besked genskabes aldrig.
"""
import calendar
import datetime
import json
import os
import sqlite3

import activity

MONTHS = 3
WARN_DAYS = 21          # varsel før intern behandlingsfrist (kurv og tilbud)
PP_DAYS = 14            # varsel før prisbeskyttelsen udløber
TRANSITION_DAYS = 21    # engangs-overgangsperiode for allerede overskredne tilbudsfrister ved aktivering
REASON_MAX = 300
SETTING = 'deadlines_activated_at'
HANDLING = ('kladde', 'sendt til kunden', 'afventer svar', 'godkendt')   # tilbudsstatusser, der giver behandling
SRC_CREATED, SRC_ACTIVATION = 'oprettet', 'aktivering'
SRC_LABELS = {SRC_CREATED: 'oprettelsesdatoen', SRC_ACTIVATION: 'aktivering af fristfunktionen (oprettelsesdato ukendt)'}
KIND_LABELS = {'basket_deadline': 'Behandlingsfrist – gentegningskladde', 'quote_deadline': 'Behandlingsfrist – tilbud',
               'quote_transition': 'Overgangsperiode – tilbud', 'price_protection': 'Prisbeskyttelse udløber'}


class Conflict(ValueError):
    def __init__(self, msg, **data):
        super().__init__(msg)
        self.data = data


# ---------------------------------------------------------------- datoer
def today():
    """Dagens dato (ISO). CRM_TEST_TODAY bruges KUN af testene til at simulere en anden dag."""
    t = os.environ.get('CRM_TEST_TODAY', '').strip()
    if t and _d(t):
        return t[:10]
    return datetime.date.today().isoformat()


def _d(s):
    try:
        return datetime.date.fromisoformat(str(s or '')[:10])
    except ValueError:
        return None


def add_months(iso, n=MONTHS):
    """Kalendermåneder. Findes dagen ikke i målmåneden, bruges månedens sidste dag."""
    d = _d(iso)
    if not d:
        return ''
    m = d.month - 1 + n
    y, m = d.year + m // 12, m % 12 + 1
    return datetime.date(y, m, min(d.day, calendar.monthrange(y, m)[1])).isoformat()


def add_days(iso, n):
    d = _d(iso)
    return (d + datetime.timedelta(days=n)).isoformat() if d else ''


def expired(deadline, day=None):
    """Fristen gælder til og med fristdagen."""
    return bool(deadline) and deadline < (day or today())


def dk(iso):
    d = _d(iso)
    return d.strftime('%d-%m-%Y') if d else ''


def _now():
    return datetime.datetime.now().isoformat(timespec='seconds')


# ---------------------------------------------------------------- opsætning
def setup(c):
    c.execute('CREATE TABLE IF NOT EXISTS app_settings (key TEXT PRIMARY KEY, value TEXT NOT NULL)')
    c.execute("CREATE TABLE IF NOT EXISTS quote_deadlines (kind TEXT NOT NULL, draft TEXT NOT NULL, start TEXT NOT NULL, "
              "start_source TEXT NOT NULL, created_known TEXT NOT NULL DEFAULT '', deadline TEXT NOT NULL, "
              "transition_until TEXT NOT NULL DEFAULT '', created_at TEXT NOT NULL, PRIMARY KEY(kind, draft))")
    # Startdato, kilde, kendt oprettelsesdato og overgangsperiode gemmes én gang og kan ikke ændres. Fristen kan kun gøres
    # senere (aktiv forlængelse). Intet slettes.
    c.execute("CREATE TRIGGER IF NOT EXISTS quote_deadlines_fixed BEFORE UPDATE OF kind,draft,start,start_source,created_known,"
              "transition_until,created_at ON quote_deadlines BEGIN SELECT RAISE(ABORT,'Fristens start kan ikke ændres'); END")
    c.execute("CREATE TRIGGER IF NOT EXISTS quote_deadlines_later BEFORE UPDATE OF deadline ON quote_deadlines "
              "WHEN NEW.deadline<=OLD.deadline BEGIN SELECT RAISE(ABORT,'En frist kan kun forlænges'); END")
    c.execute("CREATE TRIGGER IF NOT EXISTS quote_deadlines_no_delete BEFORE DELETE ON quote_deadlines "
              "BEGIN SELECT RAISE(ABORT,'Frister kan ikke slettes'); END")
    c.execute("CREATE TABLE IF NOT EXISTS notifications (id INTEGER PRIMARY KEY, key TEXT NOT NULL UNIQUE, kind TEXT NOT NULL, "
              "obj_type TEXT NOT NULL, obj_key TEXT NOT NULL, obj_id INTEGER, ref TEXT NOT NULL DEFAULT '', customer TEXT NOT NULL DEFAULT '', "
              "date TEXT NOT NULL DEFAULT '', due TEXT NOT NULL DEFAULT '', owner TEXT NOT NULL DEFAULT '', recipient INTEGER NOT NULL DEFAULT 0, "
              "text TEXT NOT NULL DEFAULT '', func TEXT NOT NULL DEFAULT '', created_at TEXT NOT NULL, read_at TEXT NOT NULL DEFAULT '', "
              "deleted_at TEXT NOT NULL DEFAULT '', obsolete_at TEXT NOT NULL DEFAULT '')")
    c.execute('CREATE INDEX IF NOT EXISTS notifications_recipient ON notifications(recipient)')
    c.execute("CREATE TRIGGER IF NOT EXISTS notifications_no_delete BEFORE DELETE ON notifications "
              "BEGIN SELECT RAISE(ABORT,'Beskeder slettes kun som markering'); END")
    activated(c)
    ensure_quotes(c)


def activated(c):
    """Aktiveringsdatoen for fristfunktionen i denne installation – gemmes første gang og ændres aldrig."""
    c.execute('CREATE TABLE IF NOT EXISTS app_settings (key TEXT PRIMARY KEY, value TEXT NOT NULL)')
    r = c.execute('SELECT value FROM app_settings WHERE key=?', (SETTING,)).fetchone()
    if r and _d(r[0]):
        return r[0][:10]
    t = today()
    c.execute('INSERT OR IGNORE INTO app_settings(key,value) VALUES(?,?)', (SETTING, t))
    return c.execute('SELECT value FROM app_settings WHERE key=?', (SETTING,)).fetchone()[0][:10]


def _has(c, table):
    return bool(c.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (table,)).fetchone())


def _documented_created(c, kind, draft):
    """Tidligste dokumenterede oprettelsesdato for tilbuddet. Gennemgang af PR #71 (c70dd0a): ALLE kilder samles –
    versionernes 'created' OG aktivitetsloggens "Tilbud oprettet"/"Ny tilbudsversion" – og den tidligste vælges. Så bruges
    den oprindelige oprettelse, også når første version mangler dato, men en senere version har en. '' = ukendt (der
    gættes aldrig)."""
    dates = []
    try:
        for (v,) in c.execute("SELECT created FROM quotes WHERE COALESCE(kind,'renewal')=? AND draft=?", (kind, draft)):
            if _d(v):
                dates.append(str(v)[:10])
    except sqlite3.OperationalError:
        pass
    if _has(c, 'activity_log'):
        for (v,) in c.execute("SELECT ts FROM activity_log WHERE action IN ('quote_created','quote_new_version') AND entity_type='quote' "
                              "AND entity_key=?", (f'{kind}:{draft}',)):
            ld = _local_date(v)   # loggen gemmer UTC – tilbuddenes 'created' er lokal tid
            if ld:
                dates.append(ld)
    return min(dates) if dates else ''


def _local_date(ts):
    """Aktivitetsloggens tidspunkt (UTC, '...Z') som lokal dato – samme tidszone som tilbuddenes oprettelsesdato."""
    s = str(ts or '').strip()
    try:
        t = datetime.datetime.fromisoformat(s.replace('Z', '+00:00'))
    except ValueError:
        return str(_d(s) or '')
    if t.tzinfo is None:
        return t.date().isoformat()
    return t.astimezone().date().isoformat()


def ensure_quotes(c):
    """Opret fristen for tilbud, der endnu ikke har én (én gang pr. tilbud). Returnerer antal nye."""
    if not _has(c, 'quotes'):
        return 0
    act = activated(c)
    have = {(k, d) for k, d in c.execute('SELECT kind,draft FROM quote_deadlines')}
    n = 0
    for kind, draft in c.execute("SELECT DISTINCT COALESCE(kind,'renewal'),COALESCE(draft,'') FROM quotes").fetchall():
        if (kind, draft) in have or not draft:
            continue
        created = _documented_created(c, kind, draft)
        if created:
            start, src = created, SRC_CREATED
        else:
            start, src = act, SRC_ACTIVATION
        dl = add_months(start)
        trans = ''
        if created and created < act and dl < act:   # allerede overskredet ved aktiveringen: engangs-overgang
            trans = add_days(act, TRANSITION_DAYS)
        c.execute('INSERT OR IGNORE INTO quote_deadlines(kind,draft,start,start_source,created_known,deadline,transition_until,created_at) '
                  'VALUES(?,?,?,?,?,?,?,?)', (kind, draft, start, src, created, dl, trans, _now()))
        n += 1
    return n


def ensure_db(db):
    with sqlite3.connect(db, timeout=30) as c:
        return ensure_quotes(c)


# ---------------------------------------------------------------- tilbud
def effective(row):
    """Den gældende frist: den (evt. forlængede) frist eller overgangsperiodens slutdato – den seneste."""
    if not row:
        return ''
    return max(row.get('deadline') or '', row.get('transition_until') or '')


def in_transition(row):
    return bool(row and row.get('transition_until') and (row.get('deadline') or '') < row['transition_until'])


def quote_map(c):
    """{(kind, draft): frist-række} – bruges af pmc.quote_links_c til at afgøre, om tilbuddets behandling er udløbet."""
    try:
        return {(r[0], r[1]): {'kind': r[0], 'draft': r[1], 'start': r[2], 'start_source': r[3], 'created_known': r[4], 'deadline': r[5],
                               'transition_until': r[6]}
                for r in c.execute('SELECT kind,draft,start,start_source,created_known,deadline,transition_until FROM quote_deadlines')}
    except sqlite3.OperationalError:
        return {}


def proposal(current, day=None):
    """Forslag til ny frist: tre kalendermåneder oven i den nuværende frist. Ligger forslaget ikke i fremtiden, foreslås
    intet (brugeren vælger selv en fremtidig dato)."""
    p = add_months(current)
    return p if p and p > (day or today()) else ''


def quote_info(c, kind, draft):
    """Visning af tilbuddets interne frist (tilbudslisten og tilbudssiden)."""
    row = quote_map(c).get((kind, draft))
    if not row:
        return None
    eff = effective(row)
    t = today()
    out = dict(row)
    out.update(effective=eff, expired=expired(eff, t), in_transition=in_transition(row), proposal=proposal(eff, t),
               start_label=SRC_LABELS.get(row['start_source'], row['start_source']), today=t)
    out['handling'] = quote_handling(_latest_quote(c, kind, draft))
    out['text'] = describe_quote(out)
    return out


def describe_quote(i):
    orig = add_months(i['start'])
    src = (f"oprettelsesdatoen {dk(i['start'])}" if i['start_source'] == SRC_CREATED
           else f"aktivering af fristfunktionen {dk(i['start'])} (oprettelsesdato ukendt)")
    if i['deadline'] == orig:
        base = f"Frist {dk(i['deadline'])} – tre måneder fra {src}"
    else:
        base = f"Frist {dk(i['deadline'])} (forlænget – se Historik). Oprindelig frist {dk(orig)} – tre måneder fra {src}"
    if i.get('in_transition'):
        base += f". Overgangsperiode til {dk(i['transition_until'])} (fristen var allerede overskredet ved aktiveringen)"
    if i.get('handling') is False:
        return base + '. Tilbuddet er ikke længere under behandling (booket, afsluttet eller slettet) – fristen har ingen betydning'
    if i.get('expired'):
        base += '. Behandlingsfristen er udløbet – tæller ikke længere som I gang'
    return base


def _latest_quote(c, kind, draft):
    r = c.execute("SELECT id,version,status,owner,name,COALESCE(booked_at,''),COALESCE(deleted,0),COALESCE(archived,0),COALESCE(price_protection,'') "
                  "FROM quotes WHERE COALESCE(kind,'renewal')=? AND draft=? AND COALESCE(deleted,0)=0 ORDER BY version DESC, id DESC LIMIT 1",
                  (kind, draft)).fetchone()
    if not r:
        return None
    return dict(zip(('id', 'version', 'status', 'owner', 'name', 'booked_at', 'deleted', 'archived', 'price_protection'), r))


def quote_handling(q):
    """Tilbuddet er under behandling (kan give I gang): nyeste version er ikke slettet, booket eller afsluttet."""
    return bool(q) and not q['booked_at'] and str(q['status'] or 'Kladde').strip().casefold() in HANDLING


def _validate_new(new, current, day):
    nd = _d(new)
    if not nd:
        raise ValueError('Vælg en gyldig ny frist')
    new = nd.isoformat()
    if new <= current:
        raise ValueError(f'Den nye frist skal ligge efter den nuværende frist ({dk(current)})')
    if new <= day:
        raise ValueError('Den nye frist skal ligge i fremtiden')
    return new


def _reason(data):
    reason = str(data.get('reason') or '').strip()
    if not reason:
        raise ValueError('Skriv en kort årsag til forlængelsen')
    if len(reason) > REASON_MAX:
        raise ValueError(f'Årsagen er for lang (højst {REASON_MAX} tegn)')
    return reason


def _begin(db):
    c = sqlite3.connect(db, timeout=30, isolation_level=None)
    c.row_factory = sqlite3.Row
    c.execute('BEGIN IMMEDIATE')
    return c


def _end(c, ok):
    try:
        c.execute('COMMIT' if ok else 'ROLLBACK')
    finally:
        c.close()


def extend_quote(db, data, actor=''):
    """Forlæng tilbuddets interne behandlingsfrist. data: {quote_id, deadline, reason, expected}. Ændrer kun den interne
    frist – aldrig status, prisbeskyttelse, gyldighed eller bookinglås."""
    reason = _reason(data)
    _rebuild(db)
    c = _begin(db)
    ok = False
    try:
        r = c.execute("SELECT COALESCE(kind,'renewal'),draft FROM quotes WHERE id=?", (data.get('quote_id'),)).fetchone()
        if not r:
            raise ValueError('Tilbuddet findes ikke')
        kind, draft = r[0], r[1]
        ensure_quotes(c)
        q = _latest_quote(c, kind, draft)
        if not quote_handling(q):
            raise ValueError('Tilbuddet er ikke under behandling (booket, afsluttet eller slettet). Fristen kan ikke forlænges.')
        row = quote_map(c).get((kind, draft))
        cur = effective(row)
        if str(data.get('expected') or cur) != cur:
            raise Conflict(f'Fristen er ændret i mellemtiden (nu {dk(cur)}). Se den nye frist, og prøv igen. Intet er ændret.', current=cur)
        t = today()
        new = _validate_new(data.get('deadline'), cur, t)
        c.execute('UPDATE quote_deadlines SET deadline=? WHERE kind=? AND draft=?', (new, kind, draft))
        activity.log(c, 'deadline_extended', 'quote', f'{kind}:{draft}', field='behandlingsfrist', old=cur, new=new, reason=reason,
                     customer=q['name'] or '', ref=f"{draft} v{q['version']}",
                     details={'quote_id': q['id'], 'type': 'EA' if kind == 'ea' else 'Renewal', 'tidligere frist': cur, 'ny frist': new,
                              'fristen regnes fra': f"{SRC_LABELS.get(row['start_source'])} {row['start']}",
                              'overgangsperiode': row['transition_until'] or ''})
        sync(c)
        ok = True
        return {'ok': True, 'deadline': new, 'previous': cur, 'info': quote_info(c, kind, draft)}
    finally:
        _end(c, ok)


# ---------------------------------------------------------------- notifikationer
def _recipient(c, owner):
    """Aktiv medarbejder (navn, initialer eller alias) -> id. Ellers 0 = "Uden ansvarlig"."""
    import users
    try:
        p = users.profile(c, owner) if str(owner or '').strip() else None
    except sqlite3.OperationalError:
        p = None
    return p['id'] if p else 0


def _desired(c):
    """Alle beskeder, der skal findes i dag: {key: felter}."""
    import baskets
    t = today()
    out = {}
    act = activated(c)
    # Tilbud: intern frist, overgangsperiode og prisbeskyttelse (nyeste version af hvert tilbud under behandling)
    if _has(c, 'quotes'):
        qmap = quote_map(c)
        for kind, draft in c.execute("SELECT DISTINCT COALESCE(kind,'renewal'),draft FROM quotes WHERE COALESCE(deleted,0)=0 AND COALESCE(draft,'')<>''").fetchall():
            q = _latest_quote(c, kind, draft)
            if not quote_handling(q) or q['archived']:
                continue
            func = 'quotes_ea' if kind == 'ea' else 'quotes_renewal'
            base = {'obj_type': 'quote', 'obj_key': f'{kind}:{draft}', 'obj_id': q['id'], 'ref': f"{draft} v{q['version']}",
                    'customer': q['name'] or '', 'owner': q['owner'] or '', 'func': func}
            row = qmap.get((kind, draft))
            if row and in_transition(row):
                out[f"quote_transition:{kind}:{draft}:{row['transition_until']}"] = dict(base, kind='quote_transition', date=row['transition_until'], due=act,
                    text=(f"Tilbuddets interne frist ({dk(row['deadline'])}, tre måneder fra oprettelsen {dk(row['start'])}) var allerede "
                          f"overskredet, da fristfunktionen blev aktiveret. Overgangsperiode til og med {dk(row['transition_until'])}. "
                          "Forlæng fristen med en årsag, hvis tilbuddet stadig skal tælle som I gang."))
            elif row:
                dl = row['deadline']
                due = add_days(dl, -WARN_DAYS)
                if due and t >= due:
                    out[f'quote_deadline:{kind}:{draft}:{dl}'] = dict(base, kind='quote_deadline', date=dl, due=due,
                        text=(f"Behandlingsfristen {'udløb' if expired(dl, t) else 'udløber'} {dk(dl)} "
                              f"(regnet fra {SRC_LABELS.get(row['start_source'])} {dk(row['start'])})."))
            pp = str(q['price_protection'] or '')[:10]
            if _d(pp):
                due = add_days(pp, -PP_DAYS)
                if t >= due:
                    out[f'price_protection:{kind}:{draft}:{pp}'] = dict(base, kind='price_protection', date=pp, due=due,
                        text=f"Ciscos prisbeskyttelse {'udløb' if pp < t else 'udløber'} {dk(pp)}. Den interne frist ændrer ikke denne dato.")
    # Fornyelseskurve: én besked pr. kurv og frist (uafsluttede, aktuelle linjer i åbne kurve)
    if baskets._has_tables(c):
        for b, groups in baskets.deadline_groups(c):
            for dl, n in sorted(groups.items()):
                due = add_days(dl, -WARN_DAYS)
                if t < due:
                    continue
                out[f"basket_deadline:{b['id']}:{dl}"] = {'obj_type': 'basket', 'obj_key': b['number'], 'obj_id': b['id'], 'ref': b['number'],
                    'customer': b['gu_name'] or b['name'] or '', 'owner': b['owner'] or '', 'func': 'renewal', 'kind': 'basket_deadline',
                    'date': dl, 'due': due,
                    'text': (f"{n} {'linje' if n == 1 else 'linjer'} i {b['number']} ({b['name']}): behandlingsfristen "
                             f"{'udløb' if expired(dl, t) else 'udløber'} {dk(dl)}.")}
    return out


def sync(c):
    """Opret manglende beskeder, opdatér ansvarlig/tekst, og markér forældede (ny frist, objekt afsluttet). Slettede beskeder
    genskabes aldrig. Kaldes ved start, når beskederne vises, og i samme transaktion som en forlængelse."""
    want = _desired(c)
    now = _now()
    have = {r[0]: {'key': r[0], 'obsolete_at': r[1], 'deleted_at': r[2]} for r in c.execute('SELECT key,obsolete_at,deleted_at FROM notifications')}
    added = 0
    for key, f in want.items():
        rec = _recipient(c, f['owner'])
        if key in have:
            c.execute("UPDATE notifications SET owner=?,recipient=?,text=?,customer=?,ref=?,obj_id=?,obsolete_at='' WHERE key=?",
                      (f['owner'], rec, f['text'], f['customer'], f['ref'], f['obj_id'], key))
        else:
            c.execute('INSERT INTO notifications(key,kind,obj_type,obj_key,obj_id,ref,customer,date,due,owner,recipient,text,func,created_at) '
                      'VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)',
                      (key, f['kind'], f['obj_type'], f['obj_key'], f['obj_id'], f['ref'], f['customer'], f['date'], f['due'], f['owner'], rec,
                       f['text'], f['func'], now))
            added += 1
    for key, h in have.items():
        if key not in want and not h.get('obsolete_at'):
            c.execute("UPDATE notifications SET obsolete_at=? WHERE key=? AND obsolete_at=''", (now, key))
    return added


def _rebuild(db):
    import renewal
    try:
        renewal.rebuild(db)   # kurvfristerne vurderes mod det aktuelle overblik (samme regel som visningen)
    except sqlite3.OperationalError:
        pass


def sync_db(db):
    _rebuild(db)
    c = _begin(db)
    ok = False
    try:
        ensure_quotes(c)
        n = sync(c)
        ok = True
        return n
    finally:
        _end(c, ok)


def _visible(c, profile_name):
    import users
    p = users.profile(c, profile_name) if profile_name else None
    me = p['id'] if p else -1
    rows = [dict(r) for r in c.execute("SELECT * FROM notifications WHERE deleted_at='' AND obsolete_at='' ORDER BY date, id")]
    out = []
    for r in rows:
        if r['recipient'] not in (me, 0):
            continue
        if not users.can(c, profile_name, r['func'], users.VIEW):
            continue
        out.append(r)
    return p, out


def listing(db, profile_name):
    import users
    sync_db(db)
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        p, rows = _visible(c, profile_name)
        items = []
        for r in rows:
            items.append({'id': r['id'], 'kind': r['kind'], 'label': KIND_LABELS.get(r['kind'], r['kind']), 'obj_type': r['obj_type'],
                          'obj_id': r['obj_id'], 'ref': r['ref'], 'customer': r['customer'], 'date': r['date'], 'text': r['text'],
                          'read': bool(r['read_at']), 'unowned': r['recipient'] == 0, 'owner': r['owner'], 'created_at': r['created_at'],
                          'can_mark': r['recipient'] != 0 or users.can(c, profile_name, r['func'], users.EDIT)})
        mine = [i for i in items if not i['unowned']]
        unowned = [i for i in items if i['unowned']]
        return {'mine': mine, 'unowned': unowned, 'unread': sum(1 for i in items if not i['read']),
                'unread_mine': sum(1 for i in mine if not i['read']), 'unread_unowned': sum(1 for i in unowned if not i['read']),
                'profile': p['name'] if p else ''}


def mark(db, data, profile_name):
    """Læs / ulæst / slet én besked. Ændrer kun beskeden – aldrig status, frister, låse, kurve, tilbud eller loggen."""
    action = str(data.get('action') or '')
    if action not in ('read', 'unread', 'delete'):
        raise ValueError('Ukendt handling')
    import users
    with sqlite3.connect(db, timeout=30) as c:
        c.row_factory = sqlite3.Row
        r = c.execute('SELECT * FROM notifications WHERE id=?', (data.get('id'),)).fetchone()
        p = users.profile(c, profile_name) if profile_name else None
        me = p['id'] if p else -1
        if not r or r['deleted_at'] or r['recipient'] not in (me, 0) or not users.can(c, profile_name, r['func'], users.VIEW):
            raise ValueError('Beskeden findes ikke (eller er ikke din)')
        if r['recipient'] == 0 and not users.can(c, profile_name, r['func'], users.EDIT):
            # Den fælles "Uden ansvarlig"-liste deles af alle: kun profiler, der må rette i funktionen, kan markere/slette
            raise ValueError('Beskeden står på den fælles "Uden ansvarlig"-liste. Kun profiler med redigeringsret kan markere eller slette den.')
        now = _now()
        if action == 'read':
            c.execute("UPDATE notifications SET read_at=? WHERE id=? AND read_at=''", (now, r['id']))
        elif action == 'unread':
            c.execute("UPDATE notifications SET read_at='' WHERE id=?", (r['id'],))
        else:
            c.execute("UPDATE notifications SET deleted_at=? WHERE id=? AND deleted_at=''", (now, r['id']))
    return listing(db, profile_name)
