"""#95 fase B: opdigtede testdata til kundeportalen. Kun syntetiske navne, numre og example.com-adresser.

Struktur (Ciscos data, CCW-R):
  GU 'GU100' TESTKONCERN NORD
    konto 1001 TESTKUNDE ALFA A/S   – tildeles kunde A1: service (hoved + minor), licens, udækket enhed, subscriptions
    konto 1002 TESTKUNDE BRAVO A/S  – tildeles kunde A1: service udløbet og service uden slutdato
    konto 1003 TESTKUNDE CHARLIE A/S – tildeles IKKE kunde A1; kun kunde A2 (anden administrator i samme koncern)
    konto 1004 TESTKUNDE DELTA A/S  – tildeles kunde A1; flyttes til GU200 i anden eksport (adgangen sættes i bero)
  GU 'GU200' TESTKONCERN SYD
    konto 2001 TESTKUNDE ECHO A/S   – tildeles kunde B
  Linje uden Cisco-konto, men med samme navn som 1001 – må aldrig ses (ingen navnekobling).
EA (eaa_agreements):
  SUB0001 real på 1001 (med True Forward) · SUB0002 kun i demo-datasættet (må ikke ses) ·
  SUB2001 real på 2001 · SUBNAVN real, findes ikke i Ciscos data (kun navnekoblet) – må ikke ses.
Interne data, der aldrig må komme med i kundesvaret: PMC-kommentar, intern status "Booket", pris/DG i et tilbud.
"""
import io, os, sys, sqlite3, datetime, json
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import ccwr_lines, pmc, renewal, home, subscriptions, ea_accounts, activity, portal

T = datetime.date.today()
SECRET_TEXTS = ('INTERN-NOTE-XYZ', 'HEMMELIG-DG-42', 'Booket', 'ANDA', 'Bo', 'Carl', 'TB-INTERN-1')


def d(days, fmt='%d-%b-%Y'):
    return (T + datetime.timedelta(days=days)).strftime(fmt) if days is not None else ''


HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]

ACCTS = {'1001': ('GU100', 'TESTKONCERN NORD', 'TESTKUNDE ALFA A/S'), '1002': ('GU100', 'TESTKONCERN NORD', 'TESTKUNDE BRAVO A/S'),
         '1003': ('GU100', 'TESTKONCERN NORD', 'TESTKUNDE CHARLIE A/S'), '1004': ('GU100', 'TESTKONCERN NORD', 'TESTKUNDE DELTA A/S'),
         '2001': ('GU200', 'TESTKONCERN SYD', 'TESTKUNDE ECHO A/S')}


def _row(acc, serial, inst, product, days, major='Major', parent='', contract='CON9001', moved=False, ec_text=None):
    gu, gun, name = ACCTS.get(acc, ('', '', 'TESTKUNDE ALFA A/S'))
    if moved and acc == '1004':
        gu, gun = 'GU200', 'TESTKONCERN SYD'
    return {'Product /Offer Name': product, 'Description': 'Testbeskrivelse ' + product, 'Subscription ID/Contract Number': contract,
            'Status': 'ACTIVE', 'Start Date': d(-300), 'End Date': d(days), 'PAK/Serial Number': serial, 'Instance Number': inst,
            'Service SKU': 'CON-SNT-TEST', 'Service Level/Offer Type': 'SNT', 'End Customer ID': ec_text if ec_text is not None else acc,
            'End Customer GU': gu, 'End Customer GU Name': gun, 'End Customer Name': name, 'Item Type': 'CHASSIS',
            'Major/Minor': major, 'Parent Instance Number': parent, 'Quantity': '1', 'Contract Bill to Name': 'TESTPARTNER A/S'}


def service_rows(moved=False):
    return [
        _row('1001', 'FOCA0001', '50000001', 'C9300-48P', 45, moved=moved),
        _row('1001', 'FOCA0002', '50000002', 'PWR-C1-715WAC', 45, major='Minor', parent='50000001', moved=moved),
        _row('1002', 'FOCB0001', '50000011', 'C9200-24T', -10, moved=moved),
        _row('1002', 'FOCB0002', '50000012', 'ISR4331', None, moved=moved),
        _row('1003', 'FOCC0001', '50000021', 'C9500-16X', 120, moved=moved),
        _row('1004', 'FOCD0001', '50000031', 'C9300-24T', 150, moved=moved),
        _row('2001', 'FOCE0001', '50000041', 'C9400-SUP', 70, moved=moved),
        _row('', 'FOCN0001', '50000051', 'C9300-NAVN', 60, moved=moved),           # kun navn – ingen Cisco-konto
        _row('1001', 'FOCA0099', '50000099', 'C9300-XLSX', 100, moved=moved, ec_text='1001.0'),   # Excel-form af kontoen
    ]


def license_rows():
    r = _row('1001', 'LICA0001', '77000001', 'C9300-DNA-A-48', 200)
    r.update({'Item Type': 'Software', 'Service Level/Offer Type': 'SSTC'})
    return [r]


def uncovered_rows():
    r = _row('1001', 'FOCU0001', '', 'C9200L-UNCOVERED', None, contract='')
    r.update({'Service SKU': '', 'Service Level/Offer Type': '', 'Status': 'NEVER COVERED'})   # Cisco: udækket enhed
    return [r]


def subscription_rows():
    out = []
    for acc, sid in (('1001', 'SUB0001'), ('1001', 'SUB0002'), ('2001', 'SUB2001')):
        r = _row(acc, '', '9' + sid[3:], 'E3-N-AIR', 300, contract=sid)
        r.update({'Item Type': 'Software', 'Renewal Date': d(300)})
        out.append(r)
    return out


def _import(db, rows, cat):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for n, r in enumerate(rows):
        ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), cat + '.xlsx')
    return ccwr_lines.confirm(db, p['token'], cat + '.xlsx', '', cat)


def build(db):
    for x in (db, db + '-wal', db + '-shm', db + '-journal'):
        if os.path.exists(x):
            os.remove(x)
    ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db); home.setup(db); subscriptions.setup(db)
    with sqlite3.connect(db) as c:
        ea_accounts.setup(c); activity.setup(c); portal.setup(c)
    _import(db, service_rows() + uncovered_rows(), 'service')   # udækkede enheder genkendes af Ciscos status
    _import(db, license_rows(), 'license')
    _import(db, subscription_rows(), 'subscription')
    with sqlite3.connect(db) as c:
        # Interne data, der ikke må lække: PMC-række med kommentar og status, et tilbud med DG
        cols = {x[1] for x in c.execute('PRAGMA table_info(pmc_rows)')}
        iid = c.execute("INSERT INTO pmc_imports(filename,imported,row_count,mapping) VALUES('pmc.xlsx',?,1,'{}')", (T.isoformat(),)).lastrowid
        v = {'import_id': iid, 'customer': 'TESTKUNDE ALFA A/S', 'product': 'C9300-48P', 'serial': 'FOCA0001', 'instance': '50000001',
             'expiry': d(45), 'owner': 'ANDA', 'opportunity': '667', 'selection': 'Tilvalgt', 'service': 'SNT', 'quantity': '1',
             'customer_status': 'Booket', 'comment': 'INTERN-NOTE-XYZ', 'offer': 'TB-INTERN-1'}
        keys = [k for k in v if k in cols]
        c.execute(f'INSERT INTO pmc_rows({",".join(keys)}) VALUES({",".join("?" * len(keys))})', [v[k] for k in keys])
        try:
            c.execute("INSERT INTO quotes(name,draft,version,created,lines) VALUES('TESTKUNDE ALFA A/S','KL-1',1,?,?)",
                      (T.isoformat(), json.dumps([{'instance': '50000001', 'dg': 'HEMMELIG-DG-42'}])))
        except sqlite3.OperationalError:
            pass
        # EA-aftaler
        now = datetime.datetime.now().isoformat(timespec='seconds')
        for scope, sid, cust, nxt in (('real', 'SUB0001', 1, d(90, '%Y-%m-%d')), ('demo', 'SUB0002', 1, d(60, '%Y-%m-%d')),
                                      ('real', 'SUB2001', 2, ''), ('real', 'SUBNAVN', 1, d(30, '%Y-%m-%d'))):
            c.execute("INSERT INTO eaa_agreements(scope,sub_id,customer_id,owner,offer,start,end,next_tf,raw,prov,updated) "
                      "VALUES(?,?,?,?,?,?,?,?,?,?,?)", (scope, sid, cust, 'ANDA', 'Networking EA 3.0', d(-200, '%Y-%m-%d'),
                                                      d(900, '%Y-%m-%d'), nxt, '{"intern":"INTERN-NOTE-XYZ"}', '[{"fil":"intern.xlsx"}]', now))
        c.execute("INSERT INTO eaa_imports(scope,filename,imported) VALUES('real','ea.xlsx',?)", (now,))
    renewal.rebuild(db, force=True)


def reimport_moved(db):
    """Anden fuld service-eksport: konto 1004 ligger nu under GU200."""
    _import(db, service_rows(moved=True) + uncovered_rows(), 'service')


def make_users(c, actor='Anna'):
    """Kunde A1 (GU100: 1001, 1002, 1004), kunde A2 (GU100: 1003 – en anden administrator i samme koncern), kunde B (GU200: 2001)."""
    a1 = portal.create_user(c, actor, 'Kunde A1', 'a1@example.com', 'GU100')
    a2 = portal.create_user(c, actor, 'Kunde A2', 'a2@example.com', 'GU100')
    b = portal.create_user(c, actor, 'Kunde B', 'b@example.com', 'GU200')
    for uid, accs in ((a1, ['1001', '1002', '1004']), (a2, ['1003']), (b, ['2001'])):
        p = portal.preview_grants(c, uid, accs)
        portal.save_grants(c, actor, uid, accs, 'Testtildeling', p['key'])
    return a1, a2, b
