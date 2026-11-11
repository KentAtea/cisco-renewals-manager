"""#295 PR A3 (review AFL-303-2 fund 3 og AFL-303-4): om Min uge samles pr. koncern, afgøres af HELE det aktuelle
Fornyelsesoverblik – før arbejdslistens regel-/datoafgrænsning og før medarbejderfilteret – og aldrig af det udsnit, der tælles.
Kontrollerer:
 1. Et overblik helt uden debitorer (ingen QS-fil): Min uge pr. kunde som før – Teamets og Mine tal (ejerens beslutning 11-11-2026).
 2. Alle debitorplacerede linjer ligger UDEN FOR arbejdsgrundlaget (én langt ude = rule later, én under EA = rule ea), mens de
    aktuelle linjer mangler debitor: Teamets og Mine tal er grupperet, de aktuelle linjer står under "Uden debitor", og
    "Mine største åbne kunder" (top-5) indeholder ikke de konti. Tallene er de samme som før placeringen.
 3. Arbejdslisten alene ville ikke have fundet debitorerne (dokumenterer fejlen fra AFL-303-4).
Uden server. Kun opdigtede data (TESTKUNDE …, debitor 109xx, Bo). Kør fra repo-roden: python tests/kundekort_295_a3_test.py"""
import os, sys, io, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, renewal, home, owner_rules
import kk_seed

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/kundekort_295_a3.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x):
        os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
D = lambda n: T + datetime.timedelta(days=n)

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
# instans: (konto-ID, kontonavn, udløb om dage, Reason for ineligibility)
LINES = {'295301': ('7101', 'TESTKUNDE LATE A/S', 500, ''),                                   # langt ude -> rule later
         '295302': ('7102', 'TESTKUNDE EAKONTO A/S', 40, 'Do Not Renew - migrated to CXEA'),  # under EA -> rule ea
         '295303': ('7103', 'TESTKUNDE NU EN A/S', 20, ''), '295304': ('7103', 'TESTKUNDE NU EN A/S', 25, ''),
         '295305': ('7104', 'TESTKUNDE NU TO A/S', 30, '')}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, (inst, (cid, name, days, reason)) in enumerate(sorted(LINES.items())):
    row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9295%03d' % i, 'Status': 'ACTIVE', 'End Date': D(days).strftime('%d-%b-%Y'),
           'Start Date': D(days - 364).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'KA3%02d' % i, 'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300',
           'Service Level/Offer Type': 'SNT', 'End Customer ID': cid, 'End Customer Name': name, 'End Customer GU': '9' + cid, 'End Customer GU Name': name,
           'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1', 'Reason for ineligibility': reason}
    ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
wb.close()
p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
renewal.rebuild(db, force=True)
# Bo er ansvarlig for Cisco-kontoen 7103 (uden debitor) – fast regel pr. konto (#229, valg A)
with sqlite3.connect(db) as c:
    pl = owner_rules.plan(c, db, {'customer_id': '7103', 'action': 'set', 'owner': 'Bo'})
owner_rules.save(db, {'customer_id': '7103', 'action': 'set', 'owner': 'Bo', 'key_check': pl['key_check']}, 'Anna')
renewal.rebuild(db, force=True)
with sqlite3.connect(db) as c:
    rules = dict(c.execute('SELECT instance,rule FROM renewal_rows WHERE minor=0'))
check(rules.get('295301') == 'later' and rules.get('295302') == 'ea' and rules.get('295303') == 'active',
      f'Testdata: én linje langt ude (later), én under EA (ea), aktuelle linjer (active) ({rules})')

def mine():
    return home.overview(db, {'me': 'Bo', 'focus': ''})
def team():
    return home.overview(db, {'me': '', 'focus': ''})

print('1) Helt uden debitorer: pr. kunde som før (ejerens beslutning 11-11-2026)')
T0, M0 = team(), mine()
for lbl, H in (('Teamets tal', T0), ('Mine tal (Bo)', M0)):
    a, o = H['act']['renewal'], H['open_cards']['renewal']
    check(not a.get('grouped') and not o.get('grouped'), f'{lbl}: ikke grupperet ({a.get("grouped")}, {o.get("grouped")})')
names0 = sorted(g['customer'] for g in T0['act']['renewal']['both']['customers'])
check(names0 == ['TESTKUNDE NU EN A/S', 'TESTKUNDE NU TO A/S'], f'Teamets tal: de to aktuelle Cisco-kunder ({names0})')
check([g['customer'] for g in M0['act']['renewal']['both']['customers']] == ['TESTKUNDE NU EN A/S'], 'Mine tal (Bo): Bos Cisco-kunde')

print('2) Debitorer findes kun på linjer uden for arbejdsgrundlaget (later/ea)')
kk_seed.place(db, {'10901': ('TESTKUNDE LATE A/S', ['7101']), '10902': ('TESTKUNDE EAKONTO A/S', ['7102'])})
renewal.rebuild(db, force=True)
with sqlite3.connect(db) as c:
    keys = dict(c.execute("SELECT instance,COALESCE(card_key,'') FROM renewal_rows WHERE minor=0"))
check(keys.get('295301') == '10901' and keys.get('295302') == '10902' and not keys.get('295303') and not keys.get('295305'),
      f'Kun linjerne langt ude og under EA har en koncern ({keys})')
check(not home._grouped(renewal.work_lines(db)), 'Arbejdslisten alene har ingen linje med koncern (fejlen fra AFL-303-4)')
check(home._overview_has_koncern(db), 'Hele overblikket har en linje med koncern')
T1, M1 = team(), mine()
a, o = T1['act']['renewal'], T1['open_cards']['renewal']
check(a.get('grouped') is True and a['both']['customers'] == [] and a['both']['uden']['n'] == 3
      and sorted(x['customer_id'] for x in a['both']['uden']['accounts']) == ['7103', '7104'],
      f"Teamets tal: grupperet, ingen koncerner, de 3 aktuelle linjer under Uden debitor ({a.get('grouped')}, {a['both'].get('customers')}, {a['both'].get('uden')})")
check(o.get('grouped') is True and o.get('top') == [], f"Teamets tal: Mine største åbne kunder uden de konti ({o.get('top')})")
a, o = M1['act']['renewal'], M1['open_cards']['renewal']
check(a.get('grouped') is True and a['both']['customers'] == [] and a['both']['uden']['n'] == 2
      and [x['customer_id'] for x in a['both']['uden']['accounts']] == ['7103'],
      f"Mine tal (Bo): grupperet, Bos 2 linjer under Uden debitor ({a.get('grouped')}, {a['both'].get('uden')})")
check(o.get('grouped') is True and o.get('top') == [], f"Mine tal (Bo): intet i top-5 ({o.get('top')})")
check(T1['open_cards']['renewal']['buckets'] == T0['open_cards']['renewal']['buckets'] and T1['kpi'] == T0['kpi'],
      'Tallene (intervaller og opgavekort) er de samme som før placeringen – kun visningen skifter')

print('\nResultat:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
