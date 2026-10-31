import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import urllib.request, json, sys, time, sqlite3
B='http://127.0.0.1:8765'; T='testdata/'
op=crm_login.opener()
import re as _re
_tok=_re.search(r"'X-CRM-Token',\s*'([^']+)'|const T='([^']+)'",op.open('http://127.0.0.1:8765/').read().decode())
op.addheaders=[('X-CRM-Token',[g for g in _tok.groups() if g][0])] if _tok else []
fails=[]
def check(cond,msg):
    print(('  OK   ' if cond else '  FEJL ')+msg)
    if not cond: fails.append(msg)
def post(path,data,headers=None,raw=False):
    req=urllib.request.Request(B+path,data=data if raw else json.dumps(data).encode(),headers=headers or {},method='POST')
    try:
        with op.open(req,timeout=600) as r: return r.status,json.loads(r.read())
    except urllib.error.HTTPError as e: return e.code,json.loads(e.read())
def get(path):
    with op.open(B+path,timeout=120) as r: return json.loads(r.read())
def upload(path,name,file):
    return post(path,open(T+file,'rb').read(),{'X-Filename':name},raw=True)
def ccwr(file,confirm=True):
    t=time.time(); s,p=upload('/api/ccwr/preview',file,file); pt=time.time()-t
    if s!=200: return s,p,None,pt,0
    t=time.time(); s2,c=post('/api/ccwr/confirm',{'token':p['token'],'filename':file,'report_date':p['report_date']}) if confirm else (None,None); ct=time.time()-t
    return s,p,c,pt,ct

print('1) Eksisterende importer virker uændret')
s,d=upload('/api/pmc/import','synth_pmc.xlsx','synth_pmc.xlsx'); check(s==200 and d['count']==180,f'PMC-import: {s} {d.get("count")}')
s,d=upload('/api/subscriptions/import','synth_workbench.xlsx','synth_workbench.xlsx'); check(s==200 and d['source']=='Cisco Line Level' and d['count']==20,f'Workbench-import: {d.get("source")} {d.get("count")}')
s,d=upload('/api/subscriptions/import','synth_internt_subscriptions.xlsx','synth_internt_subscriptions.xlsx'); check(s==200 and d['source']=='Atea Header',f'Internt ark: {d.get("source")} {d.get("count")}')
subs=get('/api/subscriptions?show_inactive=1&show_declined=1')
agents={r['sub_id']:r['agent'] for r in subs['rows']}
check(agents.get('Sub900001')=='Anna' and agents.get('Sub900003')=='Bo',f'Agenter fra internt ark bevaret: {agents.get("Sub900001")}, {agents.get("Sub900003")}')
s,d=upload('/api/subscriptions/import','synth_workbench.xlsx','synth_workbench.xlsx')
agents2={r['sub_id']:(r['agent'],r['notice']) for r in get('/api/subscriptions?show_inactive=1&show_declined=1')['rows']}
check(agents2.get('Sub900001')==('Anna','Testnote 0'),f'Genimport af Workbench overskriver ikke agent/note: {agents2.get("Sub900001")}')

print('2) Forhåndsvisning ændrer intet')
s,p=upload('/api/ccwr/preview','synth_ccwr_services.xlsx','synth_ccwr_services.xlsx')
check(s==200 and p['counts']['service']==300 and p['rows']==300,f'Preview services: {p.get("counts")}')
check(p['columns']==105 and not p['missing_columns'] and not p['standard_report'],f'105 kolonner genkendt, ingen mangler')
check(p['report_date']=='17-Oct-2026','Rapportdato læst fra række 4')
check(get('/api/ccwr?category=service')['stats']['lines']==0,'Intet gemt før bekræftelse')
post('/api/ccwr/cancel',{'token':p['token']})
s,c=post('/api/ccwr/confirm',{'token':p['token']}); check(s==400,'Annulleret token kan ikke bekræftes')

print('3) Import og kategorier')
s,p,c,pt,ct=ccwr('synth_ccwr_services.xlsx'); check(c and c['counts']=={'service':300},f'Services importeret: {c and c["counts"]}')
s,p,c,pt,ct=ccwr('synth_ccwr_licenses.xlsx'); check(c and c['counts']=={'license':150},f'Licenser importeret: {c and c["counts"]}')
s,p,c,pt,ct=ccwr('synth_ccwr_subscriptions.xlsx'); check(c and c['counts']=={'subscription':40},f'Subscriptions importeret: {c and c["counts"]}')
s,p,c,pt,ct=ccwr('synth_ccwr_mixed.xlsx',confirm=False); check(p['counts']=={'service':10,'license':5,'subscription':3,'uncovered':0,'unknown':1},f'Blandet fil klassificeret: {p["counts"]}')
post('/api/ccwr/cancel',{'token':p['token']})
check(get('/api/ccwr?category=license')['stats']['lines']==150,'Licenser uberørt af services-import')

print('4) Genimport: intet slettes, manglende linjer markeres')
s,p,c,pt,ct=ccwr('synth_ccwr_services_v2.xlsx')
check(c and c['not_in_latest'].get('service')==50,f'50 linjer markeret "ikke i seneste eksport": {c and c["not_in_latest"]}')
d=get('/api/ccwr?category=service'); check(d['stats']['lines']==250 and d['stats']['not_in_latest']==50,f'Service: {d["stats"]}')
d=get('/api/ccwr?category=service&stale=all'); check(d['total']==300,'Alle 300 linjer findes stadig')
check(get('/api/ccwr?category=license')['stats']['lines']==150,'Licenser stadig 150 efter genimport af services')

print('5) Søgning, filtre og PMC-kobling')
d=get('/api/ccwr?category=service&q=tst00000007'); check(d['total']==1 and d['rows'][0]['serial']=='TST00000007','Søgning på serienummer')
d=get('/api/ccwr?category=service&q=alfa%20koncern'); check(d['total']>0,f'Søgning på koncern (GU-navn): {d["total"]}')
d=get('/api/ccwr?category=service&expiry=expired'); check(all(r['end_date_iso']<time.strftime('%Y-%m-%d') for r in d['rows']),f'Filter udløbet: {d["total"]}')
d=get('/api/ccwr?category=service&ldos=passed'); check(d['total']>0 and all(r['last_date_of_support_iso'] for r in d['rows']),f'Filter LDoS passeret: {d["total"]}')
d=get('/api/ccwr?category=service&subtype=MR%20SERIES'); check(d['total']>0 and all(r['product_sub_type']=='MR SERIES' for r in d['rows']),'Filter produktgruppe')
d=get('/api/ccwr?category=license&level=ANYSL'); check(d['total']==30,f'Filter licenstype ANYSL: {d["total"]}')
d=get('/api/ccwr?category=service&stale=all&q=TST000000')
# #174: Cisco-visningerne viser kun Ciscos data – ingen PMC-kobling, Navision-tilstand eller PMC-filtrering i svaret
d=get('/api/ccwr?category=service&q=tst0000000'); check(d['rows'] and all('in_pmc' not in r and 'nav' not in r for r in d['rows']) and 'pmc_loaded' not in d,'Ingen PMC-/Navision-felter i Cisco-visningen')
check(get('/api/ccwr?category=service&optout=only')['total']==get('/api/ccwr?category=service')['total'],'Det gamle fravalgsfilter har ingen virkning')
check(sum(1 for r in get('/api/ccwr?category=service&q=tst0000004')['rows'] if r['end_date_iso'])>0,'Excel-serielle datoer omsat til ISO')

print('6) Datakilder')
src={s['source']:s for s in get('/api/datasources')['sources']}
check(all(src[k]['age_days']==0 for k in ('CCW-R · Service','CCW-R · Licenser','CCW-R · Subscriptions','Workbench (Cisco subscriptions)','Internt Subscriptions-ark','PMC / Renewal-ark')),'Alle seks kilder viser i dag')

print('7) Fejlhåndtering')
s,d=upload('/api/ccwr/preview','synth_pmc.xlsx','synth_pmc.xlsx'); check(s==400 and 'Ukendt CCW-R-format' in d['error'],'Forkert fil afvises med forklaring')
s,d=post('/api/ccwr/preview',b'ikke en excel',{'X-Filename':'x.xlsx'},raw=True); check(s==400,'Ødelagt fil afvises')

if '--big' in sys.argv:
    print('8) Stor fil (90.000 linjer)')
    s,p,c,pt,ct=ccwr('synth_ccwr_services_big.xlsx')
    check(c and c['rows']==90000,f'90.000 linjer: forhåndsvisning {pt:.0f} s, import {ct:.0f} s')
    t=time.time(); d=get('/api/ccwr?category=service&q=tst00045000'); check(d['total']==1,f'Søgning i stor tabel: {time.time()-t:.2f} s')
print('\nRESULTAT:', 'ALLE TESTS OK' if not fails else f'{len(fails)} FEJL: {fails}')
sys.exit(1 if fails else 0)  # #70: fejl skal give fejlet kørsel
