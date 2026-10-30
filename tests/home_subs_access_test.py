"""v1.25.0 (gennemgang af PR #25): uden adgang til Subscription indgår subscriptions – også tidligere perioder – ikke i
Min sides fælles beregninger (prognose, kvartalskort, konkurrence), mens Fornyelsesoverblikket fortsat tælles.
Teamets fælles øjebliksbillede (streak) skrives fortsat fra det fulde datagrundlag. Kun opdigtede data.
Testen kører med faste datoer (midt i et kvartal og omkring kvartalsskift), så resultatet ikke afhænger af dagens dato
(review af PR #179, AFL-179-13). Kør fra repo-roden: python tests/home_subs_access_test.py"""
import os, sys, io, sqlite3, datetime
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))

# Fast "i dag" for programmet: datetime.date.today() slås op ved hvert kald, så en underklasse i datetime-modulet rammer
# alle moduler. Kun testen ændrer datoen; programmets regler er uændrede.
_DAY = [datetime.date.today()]
class _FixedDate(datetime.date):
    @classmethod
    def today(cls):
        d = _DAY[0]
        return cls(d.year, d.month, d.day)
datetime.date = _FixedDate

import ccwr_lines, pmc, renewal, home, subscriptions
import openpyxl, xlsxwriter

# Dag -> sidste dag i det kvartal, dagen ligger i (Ciscos kvartaler: aug–okt, nov–jan, feb–apr, maj–jul). Skrevet ud her,
# så testen også kontrollerer kvartalsskiftet uafhængigt af programmets egen beregning. Alle dage ligger efter
# renewal.DEFAULT_SWITCH (20-10-2026), så Fornyelsesoverblikket er kilde som i den gamle test.
DAYS = {'2026-10-30': '2026-10-31',   # to dage før kvartalsskift (dagen, hvor den gamle test fejlede)
        '2026-10-31': '2026-10-31',   # sidste dag i kvartalet
        '2026-11-01': '2027-01-31',   # første dag i nyt kvartal
        '2026-12-15': '2027-01-31',   # midt i kvartalet
        '2027-01-31': '2027-01-31'}   # sidste dag i kvartalet, der krydser et kalenderår

os.makedirs('tdb', exist_ok=True)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None


def run(day, q_end_expected):
    _DAY[0] = datetime.date.fromisoformat(day)
    T = datetime.date.today()
    print(f'== Dagens dato {day}:')
    q_end = home._quarter_bounds(home._quarter(T))[1]
    check(q_end.isoformat() == q_end_expected, f'Kvartalet slutter {q_end_expected} (programmet: {q_end})')
    db = os.path.abspath(f'tdb/home_subs_{day}.db')
    for x in (db, db + '-wal', db + '-shm', db + '-journal'):
        if os.path.exists(x): os.remove(x)
    ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db); home.setup(db); subscriptions.setup(db)
    def iso(days): return (T + datetime.timedelta(days=days)).isoformat()
    def dmy(days): return (T + datetime.timedelta(days=days)).strftime('%d-%b-%Y')
    def in_q(days): return min(T + datetime.timedelta(days=days), q_end).isoformat()   # højst kvartalets sidste dag

    # Fornyelsesoverblik: to opdigtede service-linjer (gør Fornyelsesoverblikket til kilde)
    def svc(n, end):
        return {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9%07d' % n, 'Status': 'ACTIVE', 'End Date': dmy(end), 'PAK/Serial Number': 'FOCH%04d' % n,
                'Instance Number': str(880100 + n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '779',
                'End Customer Name': 'TESTKUNDE DELTA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, (n, end) in enumerate(((1, 4), (2, 40))): ws.write_row(5 + i, 0, [svc(n, end).get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service'); renewal.rebuild(db)

    # Subscriptions: én åben i det nuværende kvartal, én, der blev booket i kvartalet og siden forlænget af Cisco (tidligere
    # periode), og én åben dagen efter kvartalets sidste dag (må ikke tælle med i kvartalets konkurrence)
    def it(sid, ren):
        return {'sub_id': sid, 'customer': 'TESTKUNDE EPSILON A/S', 'offer': 'C9K-NETWORK-SUB', 'agent': 'Bo', 'status': '', 'notice': '', 'renewal': ren,
                'end': ren, 'start': '', 'currency': 'USD', 'monthly': '1', 'po': '', 'cisco_status': 'ACTIVE'}
    cisco = lambda *items: subscriptions.save(db, 'cisco', {'source': 'Cisco CCW-R', 'items': list(items), 'lines': None})
    after_q = (q_end + datetime.timedelta(days=1)).isoformat()
    cisco(it('Sub5000001', in_q(2)), it('Sub5000002', in_q(3)), it('Sub5000003', after_q))
    subscriptions.edit(db, 'Sub5000002', 'status', 'Booket')
    cisco(it('Sub5000001', in_q(2)), it('Sub5000002', iso(3 + 365)), it('Sub5000003', after_q))   # ny periode: bookingen ligger nu i historikken
    with sqlite3.connect(db) as c:
        check(c.execute("SELECT COUNT(*) FROM period_history WHERE kind='sub' AND key='Sub5000002' AND status='Booket'").fetchone()[0] == 1,
              'Opsætning: den bookede subscription ligger som tidligere periode')

    def sub_counts(ov):
        return {'forecast': sum(f['sub'] for f in ov['forecast']), 'quarters': sum(q['sub_lines'] for q in ov['quarters']),
                'quarter_booked': sum(q['sub_booked'] for q in ov['quarters']), 'missing_sub': (ov['fun'].get('team') or {}).get('missing_sub', 0)}
    def snapshot():
        with sqlite3.connect(db) as c: return c.execute("SELECT overdue,booked,open FROM home_snapshots WHERE owner='' AND day=?", (T.isoformat(),)).fetchone()

    print('1) Fuld adgang (og uden rettigheder slået til):')
    full = home.overview(db, {})
    fc = sub_counts(full); snap_full = snapshot()
    check(fc['forecast'] >= 2 and fc['quarters'] >= 2 and fc['quarter_booked'] >= 1 and fc['missing_sub'] >= 1,
          f'Subscriptions tæller med i prognose, kvartalskort (inkl. tidligere booket periode) og konkurrence ({fc})')
    check(fc['missing_sub'] == 1, f'Konkurrencen tæller kun den åbne aftale i kvartalet – ikke den {after_q} ({fc["missing_sub"]})')
    check(full['quarters'][0]['sub_booked'] == 1, f'Den tidligere bookede periode tæller i indeværende kvartal ({full["quarters"][0]["sub_booked"]})')
    same = home.overview(db, {}, allow={'home', 'renewal', 'subs'})
    check(sub_counts(same) == fc and same['access']['subs'], 'Med Subscription-adgang: samme tal som uden rettigheder')

    print('2) Fornyelsesoverblik tilladt, Subscription fjernet:')
    ov = home.overview(db, {}, allow={'home', 'renewal'})
    c2 = sub_counts(ov)
    check(not ov['access']['subs'] and ov['subscriptions']['all'] == 0, 'Subscription-kortet er tomt')
    check(c2['forecast'] == 0, f'Prognosen tæller ingen subscriptions ({c2["forecast"]})')
    check(c2['quarters'] == 0 and c2['quarter_booked'] == 0, f'Kvartalskortet tæller ingen subscriptions – heller ikke den tidligere bookede periode ({c2})')
    check(c2['missing_sub'] == 0, f'Konkurrencen viser ingen manglende subscriptions ({c2["missing_sub"]})')
    check(sum(q['sub_open'] for q in ov['quarters']) == 0, 'Ingen åbne subscriptions i kvartalskortet')
    check(sum(f['open'] + f['booked'] + f['lost'] for f in ov['forecast']) == sum(f['open'] + f['booked'] + f['lost'] - f['sub'] for f in full['forecast']),
          'Prognosen indeholder præcis Fornyelsesoverblikkets linjer (fuld prognose minus subscriptions)')
    check(sum(q['lines'] for q in ov['quarters']) == sum(q['lines'] - q['sub_lines'] for q in full['quarters']) and
          sum(q['lines'] for q in ov['quarters']) >= 1, 'Kvartalskortet tæller fortsat Fornyelsesoverblikkets linjer')
    check(ov['kpi'] == full['kpi'] and ov['customers'] == full['customers'], 'Kortene og kunderne fra Fornyelsesoverblikket er uændrede')
    check(ov['fun'].get('streak', {}).get('hidden') is True, 'Streak (bygger på teamets fælles øjebliksbillede med subscriptions) vises ikke')
    check(snapshot() == snap_full, f'Teamets fælles øjebliksbillede er uændret ({snap_full} -> {snapshot()})')
    mine = home.overview(db, {'me': 'Bo'}, allow={'home', 'renewal'})
    check(sub_counts(mine)['forecast'] == 0 and sub_counts(mine)['quarters'] == 0, '"Mine tal" for subscriptionens ansvarlige: heller ingen subscriptions')
    check(snapshot() == snap_full, 'Øjebliksbilledet er også uændret efter "Mine tal"')

    print('3) Fuld adgang igen:')
    again = home.overview(db, {})
    check(sub_counts(again) == fc and snapshot() == snap_full and not again['fun'].get('streak', {}).get('hidden'), 'Alle tal og streak vises igen')


for day, q_end_expected in DAYS.items():
    run(day, q_end_expected)

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
