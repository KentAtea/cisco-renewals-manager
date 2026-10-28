"""#161: Subscriptions – Fornyelse/Slut som læsbar dato, også når teamets ark blander Excel-datoceller (tal med datoformat)
med tekstdatoer i samme kolonne; tidligere importerede Excel-serietal (fx '46509') omskrives uden ny periode; kolonnevalg
pr. profil for visningen 'subs' (users.get_cols/set_cols med subscriptions.VIEW_COLS).
Uden server, egen database i tdb/. Kun opdigtede data (TESTKUNDE … A/S; Anna, Bo). Kør fra repo-roden:
python tests/subs_161_test.py"""
import sys, os, io, json, sqlite3, datetime
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import xlsxwriter
import subscriptions, periods, period_status, users

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

os.makedirs('tdb', exist_ok=True)
DB = os.path.join('tdb', 'subs_161.db')
for x in (DB, DB + '-wal', DB + '-shm'):
    if os.path.exists(x): os.remove(x)

print('1) Excel-serietal og tekstdatoer:')
S = subscriptions
check(S.excel_serial('46509') == '2027-05-02', f"46509 = 02-05-2027 (ejerens eksempel) ({S.excel_serial('46509')})")
check(S.excel_serial('46509.75') == '2027-05-02', 'Et klokkeslæt (decimaler) ændrer ikke datoen')
check(S.excel_serial('45000', date1904=True) == '2027-03-16', '1904-datosystemet (Mac-Excel) understøttes')
for v in ('15 Apr 2027', '2027-04-15', '15-04-2027', '', 'snart', '12', '999999', '-46509', '46509x'):
    check(S.norm_date(v) == v, f'norm_date ændrer ikke {v!r}')
check(S.iso_date('46509') == '2027-05-02' and S.iso_date('02 May 2027') == '2027-05-02' and S.iso_date('2027-05-02') == '2027-05-02'
      and S.iso_date('02-05-2027') == '2027-05-02', 'iso_date læser serietal og de hidtidige tekstformater ens')
check(S.iso_date('') == '' and S.iso_date('snart') == '' and S.iso_date('12') == '', 'Manglende/ugyldige datoer bliver ikke til en opdigtet dato')
for code, want in (('General', False), ('0.00', False), ('dd-mm-yyyy', True), ('[$-406]d. mmmm yyyy', True), ('mmm-yy', True),
                   ('h:mm', False), ('[h]:mm', False), ('"uge" 0', False), ('yyyy-mm-dd hh:mm', True)):
    check(S._is_date_fmt(code) is want, f'Talformat {code!r} er {"et" if want else "ikke et"} datoformat')

print('2) Teamets ark med blandede datoformater i samme kolonne:')
SH = ['End Customer', 'Offer Name', 'Subscription ID', 'Service Agent', 'Status', 'Notice', 'Subscription ID', 'Status',
      'Start Date', 'End Date', 'Renewal Date', 'Currency', 'Monthly Charge', 'Purchase Order Number']
# (sub-ID, kunde, Renewal Date-celle, End Date-celle, forventet renewal, forventet end)
D = datetime.datetime
ROWS = [('SubT161001', 'TESTKUNDE ALFA A/S', D(2027, 5, 2), D(2027, 5, 1), '2027-05-02', '2027-05-01'),     # datocelle (tal + datoformat)
        ('SubT161002', 'TESTKUNDE BRAVO A/S', '15 Apr 2027', '14 Apr 2027', '15 Apr 2027', '14 Apr 2027'),  # tekst som hidtil
        ('SubT161003', 'TESTKUNDE CHARLIE A/S', 46600, '', '2027-08-01', ''),                               # tal UDEN datoformat
        ('SubT161004', 'TESTKUNDE DELTA A/S', '2027-03-15', '15-03-2027', '2027-03-15', '15-03-2027'),      # ISO- og dag-måned-år-tekst
        ('SubT161005', 'TESTKUNDE ECHO A/S', '', '', '', ''),                                               # mangler
        ('SubT161006', 'TESTKUNDE FOXTROT A/S', 'snart', D(2026, 12, 31), 'snart', '2026-12-31'),           # ugyldig tekst bevares
        ('SubT161007', 'TESTKUNDE GOLF A/S', D(2027, 1, 10, 13, 30), D(2027, 1, 9), '2027-01-10', '2027-01-09')]  # dato med klokkeslæt
def sheet(rows, agent='Anna', status='I gang'):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Subscription Details-Header')
    fd = wb.add_format({'num_format': 'dd-mm-yyyy'}); fdt = wb.add_format({'num_format': 'dd/mm/yyyy hh:mm'})
    ws.write_row(0, 0, SH)
    for n, (sid, cust, rn, en, *_x) in enumerate(rows, 1):
        ws.write_row(n, 0, [cust, 'E3-N-AIR', sid, agent, status, 'Testnote ' + sid, sid, 'ACTIVE', '', '', '', 'USD', '100', 'PO-' + sid[-3:]])
        for col, v in ((10, rn), (9, en)):
            if isinstance(v, datetime.datetime): ws.write_datetime(n, col, v, fdt if v.hour else fd)
            elif isinstance(v, (int, float)): ws.write_number(n, col, v)
            else: ws.write_string(n, col, v)
    wb.close(); return b.getvalue()
p = S.parse_file(sheet(ROWS), 'ark.xlsx')
got = {x['sub_id']: (x['renewal'], x['end']) for x in p['items']}
for sid, cust, rn, en, wrn, wen in ROWS:
    check(got[sid] == (wrn, wen), f'{cust}: Renewal/End = {got[sid]} (forventet {(wrn, wen)})')
S.setup(DB)
r = S.save(DB, 'ark.xlsx', p)
check(r['count'] == 7 and r['new_period'] == 0, f'Gemt uden nye perioder ({r})')
res = S.search(DB, {'window': 'all', 'show_inactive': '1', 'show_declined': '1'})
rows = {x['sub_id']: x for x in res['rows']}
check(rows['SubT161001']['renewal_iso'] == '2027-05-02' and rows['SubT161001']['end_iso'] == '2027-05-01', 'Datocellen læses som dato i listen (renewal_iso/end_iso)')
check(rows['SubT161002']['renewal_iso'] == '2027-04-15', 'En korrekt tekstdato bevares og læses som før')
check(rows['SubT161005']['renewal_iso'] == '' and rows['SubT161005']['window'] == 'nodate', 'Manglende dato forbliver uden dato (ingen opdigtet dato)')
check(rows['SubT161006']['renewal_iso'] == '2026-12-31' and rows['SubT161006']['renewal'] == 'snart', 'Ugyldig Renewal Date: slutdatoen bruges som hidtil; kildens tekst bevares')
order = [x['sub_id'] for x in S.search(DB, {'window': 'all', 'show_inactive': '1', 'show_declined': '1', 'sort': 'renewal'})['rows']]
check(order == ['SubT161007', 'SubT161004', 'SubT161002', 'SubT161001', 'SubT161003', 'SubT161006', 'SubT161005'],
      f'Sortering efter Fornyelse følger datoen, uanset kildens format; ulæselig tekst og tom til sidst ({order})')
f = S.search(DB, {'window': 'all', 'show_inactive': '1', 'show_declined': '1', 'from': '2027-04-01', 'to': '2027-05-31'})
check(sorted(x['sub_id'] for x in f['rows']) == ['SubT161001', 'SubT161002'], f"Datofilter Fra/Til finder datocellen ({[x['sub_id'] for x in f['rows']]})")
cf = S.search(DB, {'window': 'all', 'show_inactive': '1', 'show_declined': '1', 'cf': json.dumps({'renewal': {'in': ['2027-08-01']}})})
check([x['sub_id'] for x in cf['rows']] == ['SubT161003'], f"Kolonnefilteret på Fornyelse læser tallet uden datoformat som dato ({[x['sub_id'] for x in cf['rows']]})")
vals = S.column_values(DB, {'col': 'renewal', 'window': 'all', 'show_inactive': '1', 'show_declined': '1'})
check('46600' not in json.dumps(vals, ensure_ascii=False), 'Kolonnefiltrets værdiliste indeholder ingen serietal')
items = period_status.sub_items(DB, [('2027-04-01', '2027-05-31')], None, None)
check(sorted(x['key'] for x in items) == ['SubT161001', 'SubT161002'] and all(x['period'] in ('2027-05-02', '2027-04-15') for x in items),
      f"Periodeplacering: datocellen ligger i perioden med sin dato ({sorted((x['key'], x['period']) for x in items)})")
with sqlite3.connect(DB) as c:
    sp = dict(c.execute('SELECT sub_id,status_period FROM sub_rows'))
check(sp['SubT161001'] == '2027-05-02' and sp['SubT161003'] == '2027-08-01' and sp['SubT161005'] == '', f'Perioden (status_period) følger den læste dato ({sp["SubT161001"]}, {sp["SubT161003"]})')
sh = {x['sub_id']: x for x in S.sheet(DB, {})['rows']}
check(sh['SubT161001']['renewal'] == '2027-05-02' and sh['SubT161001']['renewal_iso'] == '2027-05-02' and sh['SubT161002']['renewal_iso'] == '2027-04-15'
      and sh['SubT161006']['renewal_iso'] == '', 'Kildevisningen (Subscriptions-ark) får en læsbar dato ved siden af arkets værdi')

print('3) Genimport bevarer status, kommentar og ansvarlig:')
S.edit(DB, 'SubT161001', 'notice', 'Rettet i programmet')
S.edit(DB, 'SubT161001', 'status', 'Booket')
r = S.save(DB, 'ark.xlsx', S.parse_file(sheet(ROWS, status='Fravalgt'), 'ark.xlsx'))
x = next(x for x in S.search(DB, {'q': 'SubT161001', 'window': 'all', 'show_inactive': '1', 'show_declined': '1'})['rows'])
check(r['new_period'] == 0 and x['status'] == 'Booket' and x['notice'] == 'Rettet i programmet' and x['renewal'] == '2027-05-02',
      f'Samme ark igen: ingen ny periode, programmets status og kommentar vinder ({r["new_period"]}, {x["status"]})')
with sqlite3.connect(DB) as c:
    check(c.execute("SELECT COUNT(*) FROM period_history").fetchone()[0] == 0, 'Ingen historikposter opfundet ved genimport')

print('3b) Ark i 1904-datosystemet (review AFL-162-2):')
DB4 = os.path.join('tdb', 'subs_161_1904.db')
for x in (DB4, DB4 + '-wal', DB4 + '-shm'):
    if os.path.exists(x): os.remove(x)
def sheet1904():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True, 'date_1904': True}); ws = wb.add_worksheet('Subscription Details-Header')
    fd = wb.add_format({'num_format': 'dd-mm-yyyy'}); ws.write_row(0, 0, SH)
    # Samme dato (02-05-2027) som datocelle og som tal uden datoformat (1904-tal = 1900-tal − 1462) i samme kolonner
    for n, (sid, cust, rn_cell) in enumerate([('SubT161201', 'TESTKUNDE LIMA A/S', True), ('SubT161202', 'TESTKUNDE MIKE A/S', False)], 1):
        ws.write_row(n, 0, [cust, 'E3-N-AIR', sid, 'Anna', 'I gang', 'Note ' + sid, sid, 'ACTIVE', '', '', '', 'USD', '100', ''])
        if rn_cell: ws.write_datetime(n, 10, D(2027, 5, 2), fd); ws.write_number(n, 9, 46509 - 1462 - 1)
        else: ws.write_number(n, 10, 46509 - 1462); ws.write_datetime(n, 9, D(2027, 5, 1), fd)
    wb.close(); return b.getvalue()
p4 = S.parse_file(sheet1904(), 'ark1904.xlsx')
got = {x['sub_id']: (x['renewal'], x['end']) for x in p4['items']}
check(got == {'SubT161201': ('2027-05-02', '2027-05-01'), 'SubT161202': ('2027-05-02', '2027-05-01')} and 'date1904' not in p4,
      f'1904-ark: datocelle og tal uden datoformat giver samme datoer ({got})')
check(S.norm_date(str(46509 - 1462), True) == '2027-05-02' and S.norm_date(str(25569 - 1462), True) == '1970-01-01'
      and S.norm_date(str(25569 - 1463), True) == str(25569 - 1463), 'Årgrænsen 1970–2100 gælder også i 1904-systemet')
S.setup(DB4)
S.save(DB4, 'ark1904.xlsx', p4)
rows4 = {x['sub_id']: x for x in S.search(DB4, {'window': 'all', 'show_inactive': '1', 'show_declined': '1'})['rows']}
check(all(rows4[s]['renewal_iso'] == '2027-05-02' and rows4[s]['end_iso'] == '2027-05-01' for s in rows4), 'Listen viser 02-05-2027 for begge aftaler')
items4 = period_status.sub_items(DB4, [('2027-04-01', '2027-05-31')], None, None)
check(sorted((x['key'], x['period']) for x in items4) == [('SubT161201', '2027-05-02'), ('SubT161202', '2027-05-02')], f'Periodeplacering i samme periode ({items4 and [x["period"] for x in items4]})')
with sqlite3.connect(DB4) as c:
    sp4 = dict(c.execute('SELECT sub_id,status_period FROM sub_rows'))
r4 = S.save(DB4, 'ark1904.xlsx', S.parse_file(sheet1904(), 'ark1904.xlsx'))
with sqlite3.connect(DB4) as c:
    h4 = c.execute('SELECT COUNT(*) FROM period_history').fetchone()[0]
check(sp4 == {'SubT161201': '2027-05-02', 'SubT161202': '2027-05-02'} and r4['new_period'] == 0 and h4 == 0, f'Genimport af 1904-arket: ingen ny periode ({sp4}, {r4["new_period"]}, {h4})')
p5 = S.parse_file('Subscription ID,End Customer,Renewal Date,End Date\nSubT161203,TESTKUNDE NOVEMBER A/S,46509,02 May 2027\n'.encode(), 'x.csv')
check(p5['items'][0]['renewal'] == '2027-05-02', 'CSV bruger fortsat 1900-systemet')

print('4) Tidligere importerede serietal (database fra før #161):')
DB2 = os.path.join('tdb', 'subs_161_old.db')
for x in (DB2, DB2 + '-wal', DB2 + '-shm'):
    if os.path.exists(x): os.remove(x)
S.setup(DB2)
with sqlite3.connect(DB2) as c:
    # Som før rettelsen: Renewal Date stod som '46509' (ulæselig), så perioden fulgte slutdatoen.
    c.executemany("INSERT INTO sub_rows(sub_id,customer,offer,agent,status,notice,renewal,end,start,currency,monthly,po,cisco_status,status_period) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                  [('SubT161101', 'TESTKUNDE HOTEL A/S', 'E3-N-AIR', 'Anna', 'I gang', 'Kunden vender tilbage', '46509', '01 May 2027', '46143', 'USD', '10', '', 'ACTIVE', '2027-05-01'),
                   ('SubT161102', 'TESTKUNDE INDIA A/S', 'E3-N-AIR', 'Bo', 'Booket', 'Booket af Bo', '15 Apr 2027', '46491', '', 'USD', '10', '', 'ACTIVE', '2027-04-15'),
                   ('SubT161103', 'TESTKUNDE JULIET A/S', 'E3-N-AIR', '', '', '', '46509', '46508', '', 'USD', '10', '', 'ACTIVE', ''),
                   ('SubT161104', 'TESTKUNDE KILO A/S', 'E3-N-AIR', '', 'Fravalgt', 'x', '2027-06-01', '', '', 'USD', '10', '', 'ACTIVE', '2027-06-01')])
    c.execute("INSERT INTO sub_edits(sub_id,status,notice) VALUES('SubT161101','I gang','Kunden vender tilbage')")
    c.execute("INSERT INTO sub_lines(sub_id,line_key,item,major_minor,quantity,description,renewal,end) VALUES('SubT161101','A|Major|1','A','Major','1','','46509','46508')")
    c.execute('CREATE TABLE sub_sheet_rows (sub_id TEXT,customer TEXT,offer TEXT,agent TEXT,status TEXT,notice TEXT,renewal TEXT,end TEXT,start TEXT,monthly TEXT,currency TEXT,po TEXT,filename TEXT,imported TEXT)')
    c.execute("INSERT INTO sub_sheet_rows VALUES('SubT161101','TESTKUNDE HOTEL A/S','E3-N-AIR','Anna','I gang','','46509','01 May 2027','','10','USD','','ark.xlsx','2026-10-01')")
    before_hist = c.execute('SELECT COUNT(*) FROM period_history').fetchone()[0]
S.setup(DB2)   # ny opstart med rettelsen
S.setup(DB2)   # og en til: omskrivningen sker kun én gang
with sqlite3.connect(DB2) as c:
    rows = {r[0]: r[1:] for r in c.execute('SELECT sub_id,renewal,end,start,status,notice,status_period,agent FROM sub_rows')}
    lines = c.execute("SELECT renewal,end FROM sub_lines WHERE sub_id='SubT161101'").fetchone()
    shr = c.execute("SELECT renewal,end FROM sub_sheet_rows").fetchone()
    hist = c.execute('SELECT COUNT(*) FROM period_history').fetchone()[0]
check(rows['SubT161101'][:3] == ('2027-05-02', '01 May 2027', '2026-05-01'), f'Serietal i Renewal/Start omskrives; tekstdato bevares ({rows["SubT161101"][:3]})')
check(rows['SubT161101'][3:6] == ('I gang', 'Kunden vender tilbage', '2027-05-02'), f'Status og kommentar bevares; perioden flyttes til den læste Renewal Date ({rows["SubT161101"][3:6]})')
check(rows['SubT161102'][:2] == ('15 Apr 2027', '2027-04-14') and rows['SubT161102'][5] == '2027-04-15', 'Serietal i End Date omskrives; perioden fra Renewal Date er uændret')
check(rows['SubT161103'][:2] == ('2027-05-02', '2027-05-01') and rows['SubT161103'][5] == '2027-05-02', 'Uden periode før: perioden udfyldes som ved enhver opstart')
check(rows['SubT161104'][:2] == ('2027-06-01', '') and rows['SubT161104'][3] == 'Fravalgt', 'Andre aftaler er uberørte')
check(lines == ('2027-05-02', '2027-05-01') and shr == ('2027-05-02', '01 May 2027'), f'Licenslinjer og kildevisningen omskrives også ({lines}, {shr})')
check(hist == before_hist == 0, 'Ingen historikposter (ingen opdigtet periode)')
p2 = S.parse_file(sheet([('SubT161101', 'TESTKUNDE HOTEL A/S', D(2027, 5, 2), D(2027, 5, 1), '', '')], status=''), 'ark.xlsx')
r = S.save(DB2, 'ark.xlsx', p2)
with sqlite3.connect(DB2) as c:
    after = c.execute("SELECT status,notice,status_period FROM sub_rows WHERE sub_id='SubT161101'").fetchone()
    hist = c.execute('SELECT COUNT(*) FROM period_history').fetchone()[0]
check(r['new_period'] == 0 and hist == 0 and after == ('I gang', 'Kunden vender tilbage', '2027-05-02'),
      f'Næste import af samme fornyelse (nu med datocelle) giver ingen ny periode, og status/kommentar bevares ({r["new_period"]}, {after})')

print('5) Kolonnevalg pr. profil for Subscriptions:')
c = sqlite3.connect(DB)
c.execute('CREATE TABLE IF NOT EXISTS employees (id INTEGER PRIMARY KEY, display_name TEXT, initials TEXT, aliases TEXT, active INTEGER DEFAULT 1)')
c.executemany('INSERT OR IGNORE INTO employees(id,display_name,initials,aliases) VALUES(?,?,?,?)', [(1, 'Anna', 'ANDA', '[]'), (2, 'Bo', 'BO', '[]')])
users.setup(c); c.commit()
check(S.VIEW_COLS[:12] == ('sel', 'customer', 'sub_id', 'offer', 'agent', 'status', 'notice', 'renewal', 'end', 'monthly', 'currency', 'po'),
      'De 11 standardkolonner (efter markeringen) i ejerens rækkefølge')
check(users.get_cols(c, 'Anna', 'subs') == {'profile': 'Anna', 'saved': False, 'cols': None}, 'Intet gemt: standarden gælder')
r = users.set_cols(c, 'Anna', 'subs', ['sel', 'customer', 'renewal', 'auto_renew', 'kam', 'ukendt'], S.VIEW_COLS)
check(r['cols'] == ['sel', 'customer', 'renewal', 'auto_renew'], f'Kun Subscriptions-kolonner gemmes ({r["cols"]})')
check(users.get_cols(c, 'Bo', 'subs')['saved'] is False, 'Bo overtager ikke Annas valg')
check(users.get_cols(c, 'Anna', 'renewal')['saved'] is False, 'Fornyelsesoverblikkets valg er adskilt (egen nøgle)')
users.set_cols(c, 'Anna', 'renewal', ['kam'], __import__('renewal').VIEW_COLS)
check(users.get_cols(c, 'Anna', 'subs')['cols'] == ['sel', 'customer', 'renewal', 'auto_renew'] and users.get_cols(c, 'Anna', 'renewal')['cols'] == ['kam'],
      'De to visninger påvirker ikke hinanden')
r = users.set_cols(c, 'Anna', 'subs', None, S.VIEW_COLS, reset=True)
check(r == {'profile': 'Anna', 'saved': False, 'cols': None} and users.get_cols(c, 'Anna', 'renewal')['cols'] == ['kam'], 'Gendan standard fjerner kun Subscriptions-valget')
c.close()

print()
print('RESULTAT: ' + ('ALLE OK' if not fails else f'{len(fails)} FEJL'))
sys.exit(1 if fails else 0)
