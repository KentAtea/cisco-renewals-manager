"""#175: opdigtet Cisco-database i teamets størrelse til hastighedsmålinger (tests/ccwr_speed_test.py).
Linjerne lægges direkte i ccwr_lines med samme felter og samme brede originalrække (raw) som en CCW-R-import giver
(alle Ciscos overskrifter, kun udfyldte celler) – en import af 800.000 linjer via Excel ville tage over en halv time.
Kun opdigtede data: TESTKUNDE …, example.com. Brug: python tests/ccwr_speed_data.py <sti til db> [antal service-linjer]"""
import os, sys, json, random, sqlite3, datetime
sys.path.insert(0, os.path.abspath('.'))
import ccwr_lines

EXTRA = ['Asset Owner', 'Carton ID', 'Consumption Health', 'Contract Bill to Address', 'Contract Bill to City', 'End Customer Address',
         'End Customer City', 'End Customer Zip/Postal Code', 'Host/MAC ID', 'In Commercial View', 'Product Ship to Address',
         'Product Ship To City', 'Product Ship to Name', 'Reason for ineligibility', 'Renewed From Instance', 'Renewed To Instance',
         'Site URL', 'Warranty Type']


def build(db, n_service=800_000, n_license=60_000, n_sub=20_000, seed=175):
    rnd = random.Random(seed)
    for x in (db, db + '-wal', db + '-shm', db + '-journal'):
        if os.path.exists(x): os.remove(x)
    ccwr_lines.setup(db)
    today = datetime.date(2026, 10, 29)
    customers = ['TESTKUNDE %s %04d A/S' % (rnd.choice(('ALFA', 'BETA', 'GAMMA', 'DELTA', 'OMEGA', 'SIGMA', 'KAPPA', 'NORD')), k) for k in range(9000)]
    levels = ['SNT', '8X5XNBD', 'ECMU', 'SSPT', 'CON-SNTP', 'SNTE', 'EAEMB', 'SWSS']
    statuses = ['ACTIVE'] * 12 + ['EXPIRED', 'OVERDUE', 'SIGNED', 'CANCELLED']
    products = ['C9300-48P', 'C9200L-24T', 'ISR4331/K9', 'AIR-AP2802I', 'MR46-HW', 'PWR-C1-715WAC', 'C9500-24Y4C', 'N9K-C93180YC', 'CP-8851-K9']
    subtypes = ['CAT9300', 'CAT9200', 'ISR4000', 'AIR', 'MR SERIES', 'NEXUS', 'IP PHONE']
    fields = list(ccwr_lines.FIELDS)
    cols = ['line_key', 'category', *fields, 'raw', *[f + '_iso' for f in ccwr_lines.DATE_FIELDS], 'first_seen', 'last_seen',
            'last_import_id', 'in_latest']
    sql = f'INSERT INTO ccwr_lines({",".join(cols)}) VALUES({",".join("?" for _ in cols)})'

    def fmt(dt): return dt.strftime('%d-%b-%Y')

    def row(cat, i):
        cu = rnd.randrange(len(customers))
        end = today + datetime.timedelta(days=rnd.randint(-400, 900))
        start = end - datetime.timedelta(days=365)
        major = i % 3 == 0
        r = {f: '' for f in fields}
        r.update(product=rnd.choice(products) if major else 'PWR-C1-715WAC', description='TESTPRODUKT %d' % (i % 997),
                 contract_id=str(90_000_000 + i // 40), status=rnd.choice(statuses), end_date=fmt(end), start_date=fmt(start),
                 serial='FOCX%08d' % i if cat != 'subscription' else '', instance=str(10_000_000_000 + i),
                 service_level=rnd.choice(levels), service_sku='CON-%s-%d' % (rnd.choice(levels), i % 50),
                 service_description='TESTSERVICE', end_customer_id=str(100_000 + cu), end_customer_name=customers[cu],
                 end_customer_gu=str(500_000 + cu // 7), end_customer_gu_name='TESTKONCERN %04d' % (cu // 7),
                 end_customer_country='DK', end_customer_party_id=str(7_000_000 + cu), end_customer_party_name=customers[cu],
                 contract_bill_to_id='4711', contract_bill_to_name='ATEA TEST', reseller_gu_name='ATEA TEST',
                 item_type='CHASSIS' if major else 'POWER SUPPLY', major_minor='Major' if major else 'Minor',
                 parent_instance='' if major else str(10_000_000_000 + i - i % 3), product_family=rnd.choice(subtypes),
                 product_group='HW', product_sub_type=rnd.choice(subtypes), quantity=str(rnd.choice((1, 1, 1, 2, 5, 10))),
                 po_number='PO%06d' % rnd.randrange(200_000), so_number='SO%07d' % i, ship_date=fmt(start - datetime.timedelta(days=30)),
                 last_date_of_support=fmt(end + datetime.timedelta(days=rnd.randint(0, 2000))) if i % 4 == 0 else '',
                 installed_base_status='Installed', warranty_status='Expired', currency='USD', web_order_id=str(80_000_000 + i),
                 smart_account='TESTKUNDE SA %d' % cu if cat != 'service' else '', related_sub_id='Sub%07d' % (i // 9) if cat != 'service' else '',
                 billing_frequency='Annual' if cat == 'subscription' else '', renewal_date=fmt(end) if cat == 'subscription' else '',
                 monthly_cost='%.2f' % rnd.uniform(10, 900) if cat == 'subscription' else '')
        raw = {h: r[f] for f, h in ccwr_lines.FIELDS.items() if r[f]}
        for h in EXTRA:
            if h == 'Replacement Serial Number' or (h == 'Renewed To Instance' and i % 50):
                continue
            raw[h] = 'TESTVÆRDI %s %d' % (h, i % 300) if h != 'Site URL' else 'https://example.com/%d' % i
        if i % 40_000 == 7:
            raw['Replacement Serial Number'] = 'FOCXREPL%d' % i   # sjælden kolonne: kun få linjer
        isos = [ccwr_lines.iso_date(r[f]) for f in ccwr_lines.DATE_FIELDS]
        latest = 0 if i % 37 == 0 else 1
        return ('%s|I|%d' % (cat, 10_000_000_000 + i), cat, *[r[f] for f in fields], json.dumps(raw, ensure_ascii=False), *isos,
                '2026-10-01T08:00:00', '2026-10-28T08:00:00', 1 if latest else 0, latest)

    with sqlite3.connect(db) as c:
        c.execute('PRAGMA journal_mode=WAL')
        c.execute("INSERT INTO ccwr_imports(id,filename,imported,report_date,row_count,counts) VALUES(1,'synth.xlsx','2026-10-28T08:00:00','',?,?)",
                  (n_service + n_license + n_sub, json.dumps({'service': n_service, 'license': n_license, 'subscription': n_sub})))
        for cat, n in (('service', n_service), ('license', n_license), ('subscription', n_sub)):
            batch = []
            for i in range(n):
                batch.append(row(cat, i))
                if len(batch) >= 20000:
                    c.executemany(sql, batch); batch = []
            if batch:
                c.executemany(sql, batch)
    return db


if __name__ == '__main__':
    p = sys.argv[1]
    n = int(sys.argv[2]) if len(sys.argv) > 2 else 800_000
    build(p, n)
    with sqlite3.connect(p) as c:
        print(dict(c.execute('SELECT category,COUNT(*) FROM ccwr_lines GROUP BY category').fetchall()),
              '%.0f MB' % (os.path.getsize(p) / 1e6))
