"""#295 v1.59.3: Navision-holdets QS-fil med kolonnerne SP_KoncernRelation og SP_Spærret (ejerens fil og svar 12-11-2026).

Dækker:
 1. SP_KoncernRelation og SP_Spærret genkendes som KoncernRelation og Spærret: Navision-forslagene er de samme som med de
    gamle navne; de to står ikke som ekstra kolonner; de fem hovedkontrakt-kolonner (afsnit B, ikke bygget) står stadig som
    ekstra kolonner og bruges ikke.
 2. Står begge navne i filen, bruges det gamle navn.
 3. Spærret: "Nej", tom og "N/A" (tommarkør, #252) = ikke spærret; "Alle" og andre værdier (fx "Faktura") = spærret – også med
    andre store/små bogstaver og mellemrum.
 4. Forslaget "mulig dublet" kommer for to debitorer med "Nej" og ikke, når den ene er spærret.
 5. En gemt værdi "Nej" fra før rettelsen læses som ikke spærret.
 6. Forhåndsvisningens regnemarkør er talt op (qs-groups-8), så en forhåndsvisning fra før rettelsen afvises ved Gem.
Uden server. Kun opdigtede data (TESTKUNDE …, debitor 100xx, hovedkontrakt 4xxxx). Fast dato.
Kør fra repo-roden: python tests/sp_kolonner_295_test.py"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import fixed_today
T = fixed_today.install('2026-11-16')
import xlsxwriter
import app, qs, kundekort

os.makedirs('tdb', exist_ok=True)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

END = T + datetime.timedelta(days=80)
H_OLD = list(qs.HEADERS.values())
SP_MAP = {'KoncernRelation': 'SP_KoncernRelation', 'Spærret': 'SP_Spærret'}
B_COLS = ['SP_MainContractNo', 'SP_MainContractBilltoCustomerNo', 'SP_MainContractStartingDate', 'SP_MainContractExpirationDate',
          'SP_MainContractChangeStatus']
# Navision-holdets fil: de to felter med SP_-navn og placeret til sidst sammen med hovedkontrakt-kolonnerne (flyttede kolonner)
H_SP = [h for h in H_OLD if h not in SP_MAP] + ['SP_Spærret', 'SP_KoncernRelation'] + B_COLS


def fresh(name):
    db = os.path.abspath(f'tdb/{name}.db')
    for x in (db, db + '-wal', db + '-shm', db + '-journal'):
        if os.path.exists(x): os.remove(x)
    app.DB = Path(db)
    app.init()
    return db


def xdate(d): return (d - datetime.date(1899, 12, 30)).days


def qs_file(rows, headers, both=None):
    """rows: (instans, debitornr., debitornavn, KoncernRelation, Spærret). both: (KoncernRelation, Spærret) i SP_-kolonnerne,
    når filen har begge navne."""
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1')
    ws.write_row(0, 0, headers)
    for i, (inst, no, name, rel, blocked) in enumerate(rows):
        d = {'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': name, 'Debitor Nummer': no,
             'Quantity': 1, 'InstansId': inst, 'SerieNummer': 'FOC' + inst, '[D Item End Date]': xdate(END), 'Servicetilstand': 'Tilvalgt',
             'KoncernRelation': rel, 'Spærret': blocked, 'SP_KoncernRelation': rel, 'SP_Spærret': blocked,
             'SP_MainContractNo': '40012', 'SP_MainContractBilltoCustomerNo': no, 'SP_MainContractStartingDate': xdate(datetime.date(2026, 4, 1)),
             'SP_MainContractExpirationDate': xdate(datetime.date(2027, 3, 31)), 'SP_MainContractChangeStatus': 'Åben'}
        if both:
            d['SP_KoncernRelation'], d['SP_Spærret'] = both
        for j, h in enumerate(headers):
            v = d.get(h, '')
            if isinstance(v, (int, float)): ws.write_number(1 + i, j, v)
            else: ws.write_string(1 + i, j, str(v))
    wb.close()
    return b.getvalue()


def imp(db, rows, headers, both=None):
    p = qs.preview(db, qs_file(rows, headers, both), 'qs.xlsx', 'Anna')
    r = qs.confirm(db, p['token'], 'Anna')
    return p, r


def state(db):
    with sqlite3.connect(db) as c:
        st = kundekort.load(c)
        return st, kundekort.suggestions(st)


ROWS = [('295101', '10001', 'TESTKUNDE ALFA HOLDING A/S', '', 'Nej'),
        ('295102', '10002', 'TESTKUNDE ALFA DANMARK A/S', '10001', 'Nej'),
        ('295103', '10003', 'TESTKUNDE ALFA SVERIGE AB', '10001', 'N/A'),
        ('295104', '10004', 'TESTKUNDE ALFA NORGE AS', '10001', ''),
        ('295105', '10021', 'TESTKUNDE EPSILON A/S', '', 'Alle'),
        ('295106', '10022', 'TESTKUNDE ZETA A/S', '', 'Faktura'),
        ('295107', '10023', 'TESTKUNDE ETA A/S', '', ' alle '),
        ('295108', '10024', 'TESTKUNDE THETA A/S', '', 'NEJ')]

print('1) SP_-navnene genkendes – samme resultat som med de gamle navne')
results = {}
for label, headers in (('gamle navne', H_OLD), ('SP_-navne', H_SP)):
    db = fresh('sp_295_' + ('old' if headers is H_OLD else 'sp'))
    p, r = imp(db, ROWS, headers)
    st, sugs = state(db)
    results[label] = (p['debitors'], {n: (d['koncern_rel'], d['blocked'], d['nav']) for n, d in st.reg.items()},
                      sorted((s['subject'], s['target'], tuple(s['sources'])) for s in sugs))
    if headers is H_SP:
        check(p['debitors']['nav_columns'] is True, 'Forhåndsvisning: Navision-kolonnerne er fundet (SP_-navne)')
        check(not {'SP_KoncernRelation', 'SP_Spærret'} & set(p['extra_columns']), f'SP_KoncernRelation og SP_Spærret står ikke som ekstra kolonner (fik {p["extra_columns"]})')
        check(not set(B_COLS) & set(p['extra_columns']), 'Hovedkontrakt-kolonnerne genkendes og står ikke som ekstra kolonner (#295 B1)')
        check(not {'KoncernRelation', 'Spærret'} & set(p.get('missing_columns') or []), f'KoncernRelation og Spærret står ikke som manglende (fik {p.get("missing_columns")})')
        nav = {(s['subject'], s['target']) for s in sugs if 'nav' in s['sources']}
        check(nav == {('10002', '10001'), ('10003', '10001'), ('10004', '10001')}, f'Navision-forslag: 10002, 10003 og 10004 under 10001 (fik {sorted(nav)})')
check(results['gamle navne'] == results['SP_-navne'], 'Debitorer, Spærret, KoncernRelation og forslag er ens med gamle navne og SP_-navne')

print('2) Spærret: Nej, tom og N/A = ikke spærret; alt andet = spærret')
reg = results['SP_-navne'][1]
check(all(reg[n][1] == '' for n in ('10001', '10002', '10003', '10004', '10024')), f'"Nej", "NEJ", "N/A" og tom = ikke spærret (fik {[(n, reg[n][1]) for n in ("10001", "10002", "10003", "10004", "10024")]})')
check(reg['10021'][1] == 'Alle' and reg['10022'][1] == 'Faktura' and reg['10023'][1] == 'alle', f'"Alle", "Faktura" og " alle " = spærret (fik {reg["10021"][1]!r}, {reg["10022"][1]!r}, {reg["10023"][1]!r})')
check(kundekort.blocked_value('Nej') == '' and kundekort.blocked_value(' nej ') == '' and kundekort.blocked_value('N/A') == '' and
      kundekort.blocked_value('-') == '' and kundekort.blocked_value(None) == '' and kundekort.blocked_value('Levering') == 'Levering',
      'blocked_value: Nej/N/A/-/tom = tom, Levering = spærret')

print('3) Begge navne i filen: det gamle navn bruges')
db = fresh('sp_295_both')
H_BOTH = H_OLD + ['SP_KoncernRelation', 'SP_Spærret']
imp(db, [('295201', '10001', 'TESTKUNDE ALFA HOLDING A/S', '', 'Nej'), ('295202', '10002', 'TESTKUNDE ALFA DANMARK A/S', '10001', 'Nej')],
    H_BOTH, both=('10099', 'Alle'))
st, _ = state(db)
check(st.reg['10002']['koncern_rel'] == '10001' and st.reg['10002']['blocked'] == '', f'Værdierne fra KoncernRelation/Spærret bruges, ikke SP_-kolonnerne (fik {st.reg["10002"]})')

print('4) Mulig dublet: "Nej" tæller ikke som spærret')
for blocked_b, want in (('Nej', True), ('Alle', False)):
    db = fresh('sp_295_dub')
    rows = [('295301', '10001', 'TESTKUNDE ALFA HOLDING A/S', '', 'Nej'), ('295302', '10002', 'TESTKUNDE DUBLET A/S', '', 'Nej'),
            ('295303', '10003', 'TESTKUNDE DUBLET A/S', '', blocked_b)]
    imp(db, rows, H_SP)
    for deb in ('10002', '10003'):
        with sqlite3.connect(db) as c:
            _, pv = kundekort.plan_action(c, {'action': 'under', 'debitor': deb, 'target': '10001'})
        kundekort.act(db, {'action': 'under', 'debitor': deb, 'target': '10001', 'check': pv['check']}, 'Bo')
    st, sugs = state(db)
    dub = [s for s in sugs if 'dub' in s['sources']]
    check(bool(dub) == want, f'Spærret = "{blocked_b}" på den ene: forslag om mulig dublet {"vises" if want else "vises ikke"} (fik {len(dub)})')

print('5) En gemt "Nej" fra før rettelsen læses som ikke spærret')
with sqlite3.connect(db) as c:
    c.execute("UPDATE kk_debitors SET blocked='Nej' WHERE debitor_no='10001'")
st, _ = state(db)
check(st.reg['10001']['blocked'] == '', f'Gemt "Nej" = ikke spærret (fik {st.reg["10001"]["blocked"]!r})')

print('6) Regnemarkøren er talt op')
check(int(qs.CALC.rsplit('-', 1)[1]) >= 8, f'qs.CALC er qs-groups-8 eller nyere ({qs.CALC})')
db = fresh('sp_295_calc')
p = qs.preview(db, qs_file(ROWS[:2], H_SP), 'qs.xlsx', 'Anna')
with sqlite3.connect(db) as c:
    raw = c.execute('SELECT payload FROM qs_stage WHERE token=?', (p['token'],)).fetchone()[0]
    data = json.loads(raw); data['calc'] = 'qs-groups-7'
    c.execute('UPDATE qs_stage SET payload=? WHERE token=?', (json.dumps(data, ensure_ascii=False), p['token']))
try:
    qs.confirm(db, p['token'], 'Anna'); msg = ''
except qs.Stale as e:
    msg = str(e)
check(msg == qs.OLD_CALC_MSG, 'En forhåndsvisning fra før rettelsen (qs-groups-7) afvises ved Gem, og intet gemmes')
with sqlite3.connect(db) as c:
    check(c.execute('SELECT COUNT(*) FROM kk_debitors').fetchone()[0] == 0, 'Ingen debitorer registreret fra den afviste forhåndsvisning')

print()
if fails:
    print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle tests OK')
