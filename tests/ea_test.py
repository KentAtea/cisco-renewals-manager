import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import urllib.request, json, openpyxl, io
op=crm_login.opener(); B='http://127.0.0.1:8765'; fails=[]
import re as _re
_tok=_re.search(r"'X-CRM-Token',\s*'([^']+)'|const T='([^']+)'",op.open('http://127.0.0.1:8765/').read().decode())
op.addheaders=[('X-CRM-Token',[g for g in _tok.groups() if g][0])] if _tok else []
def check(c,m): print(('  OK   ' if c else '  FEJL ')+m); fails.append(m) if not c else None
def post(path,data,h=None,raw=False):
    r=urllib.request.Request(B+path,data=data if raw else json.dumps(data).encode(),headers=h or {},method='POST')
    try:
        with op.open(r,timeout=300) as x: return x.status,json.loads(x.read())
    except urllib.error.HTTPError as e: return e.code,json.loads(e.read())
get=lambda p:json.loads(op.open(B+p).read())
for f,cat in (('ea_services.xlsx','service'),('ea_licenses.xlsx','license'),('ea_subscriptions.xlsx','subscription')):
    p=post('/api/ccwr/preview',open('testdata/'+f,'rb').read(),{'X-Filename':f},raw=True)[1]; post('/api/ccwr/confirm',{'token':p['token'],'force_category':cat})
post('/api/pmc/import',open('testdata/ea_pmc.xlsx','rb').read(),{'X-Filename':'pmc.xlsx'},raw=True)
post('/api/subscriptions/import',open('testdata/ea_internt.xlsx','rb').read(),{'X-Filename':'internt.xlsx'},raw=True)
d=get('/api/ea2'); names=[x['customer'] for x in d['customers']]; by={x['customer']:x for x in d['customers']}
print('  Rækkefølge:',names); print('  Opsummering:',d['summary'])
check(d['summary']['customers_analysed']==5,'5 koncerner analyseret')
A=by.get('ALFA KONCERN'); check(A and A['entities']==2,'ALFA samlet på koncern med 2 selskaber')
check(A and A['archs']['networking']['score']>=60 and A['services']['score']>=60,f"ALFA: Networking {A['archs']['networking']['score']}, Services {A['services']['score']}")
check(A and A['owners']==['Anna'] and A['kam']==['Test KAM'] and A['pmc_matched']==100 and A['pmc_booked']==20,f"ALFA: ansvarlig fra PMC {A['owners']}, KAM {A['kam']}, PMC-match {A['pmc_matched']}/{A['pmc_booked']} booket")
check(any('300 licenslinjer' in r for r in A['archs']['networking']['reasons']),f"ALFA begrundelse: {A['archs']['networking']['reasons']}")
Bx=by.get('BETA GRUPPEN'); check(Bx and Bx['archs']['networking']['has_ea'] and not Bx['archs']['security']['has_ea'],'BETA: har Networking EA, ikke Security EA')
check(Bx and [c['type'] for c in Bx['candidates']]==['Security EA'],f"BETA kandidat kun Security: {Bx and Bx['candidates']}")
check(Bx and Bx['agents']==['Bo'],f"BETA agent fra internt ark: {Bx and Bx['agents']}")
check('GAMMA LILLE' not in by,'GAMMA (10 licenser) under grænsen')
check('GAMMA LILLE' in [x['customer'] for x in get('/api/ea2?min_licenses=5')['customers']],'GAMMA vises når grænsen sænkes til 5')
Dx=get('/api/ea2/customer?key=GU:804'); check(Dx['services']['has_ea'] and Dx['services']['devices']==200,f"DELTA: Services EA via EAEMB, 200 enheder (SR-linje ikke talt som enhed): {Dx['services']['devices']}")
check(any('Last Date of Support' in f for f in Dx['flags']),f"DELTA: LDoS-advarsel {Dx['flags']}")
check('DELTA REGION' not in by,'DELTA ikke kandidat (har Services EA, ingen licenser)')
check('DELTA REGION' in [x['customer'] for x in get('/api/ea2?ea=has')['customers']],'DELTA vises under "Har EA"')
Ex=by.get('EPSILON MEDIA'); check(Ex and Ex['archs']['collaboration']['devices']==120 and Ex['services']['devices']==120,'EPSILON: 120 telefoner = Collaboration')
check(Ex and Ex['archs']['collaboration']['subscriptions']==4,f"EPSILON: 4 Collaboration Flex-subscriptions {Ex and Ex['archs']['collaboration']['subscriptions']}")
only=get('/api/ea2?types=security'); check([x['customer'] for x in only['customers']]==['BETA GRUPPEN'],f"Filter Security: {[x['customer'] for x in only['customers']]}")
check(get('/api/ea2?q=logistik')['total']==1,'Søgning på selskabsnavn finder koncernen')
check(get('/api/ea2?owner=Bo')['total']==1,'Filter ansvarlig')
s,r=post('/api/ea2/edit',{'key':'GU:801','status':'Sendt til KAM','note':'Test note'}); check(s==200,'Gem status')
check(get('/api/ea2/customer?key=GU:801')['status']=='Sendt til KAM','Status gemt og læst')
check(get('/api/ea2?status=Sendt%20til%20KAM')['total']==1,'Filter status')
x=op.open(B+'/api/ea2/export').read(); wb=openpyxl.load_workbook(io.BytesIO(x)); ws=wb.worksheets[0]
check(ws.max_row-1==d['total'] and ws.cell(1,1).value=='Koncern',f'Excel-eksport: {ws.max_row-1} koncerner, faner {wb.sheetnames}')
s,r=post('/api/ea2/edit',{'key':'GU:801','status':'Hacker','note':''}); check(s==400,'Ugyldig status afvises')
print('RESULTAT:','ALLE OK' if not fails else fails)
import sys; sys.exit(1 if fails else 0)  # #70: fejl skal give fejlet kørsel
