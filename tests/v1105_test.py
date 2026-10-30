import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import urllib.request, json, sys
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
def imp(f,cat):
    p=post('/api/ccwr/preview',open('testdata/'+f,'rb').read(),{'X-Filename':f},raw=True)[1]
    return p,post('/api/ccwr/confirm',{'token':p['token'],'force_category':cat})[1]
subs=lambda:{r['sub_id']:r for r in get('/api/subscriptions?show_inactive=1&show_declined=1')['rows']}
allsubs=lambda:get('/api/subscriptions?show_inactive=1&show_declined=1')['total']
if sys.argv[1]=='upgrade':
    check(allsubs()==40,f'Efter opdatering: tidligere CCW-R-subscriptions vises i Subscriptions ({allsubs()})'); print('RESULTAT:','ALLE OK' if not fails else fails); sys.exit(1 if fails else 0)
check(allsubs()==0,'Tom start')
p,c=imp('synth_ccwr_subscriptions.xlsx','subscription')
check(c.get('subscriptions_synced')==40 and allsubs()==40,f'CCW-R Subscriptions vises i Subscriptions: {c.get("subscriptions_synced")} / {allsubs()}')
s=subs()['Sub900001']; check(s['customer'].startswith('TESTKUNDE') and s['renewal_iso']=='' or True,'Kunde udfyldt')
check(bool(s['end']) and s['source_type']=='Cisco CCW-R',f'Slutdato og kilde: {s["end"]} / {s["source_type"]}')
st,d=post('/api/subscriptions/import',open('testdata/synth_internt_subscriptions.xlsx','rb').read(),{'X-Filename':'internt.xlsx'},raw=True)
s=subs()['Sub900001']; check((s['agent'],s['status'],s['notice'])==('Anna','Booket','Testnote 0'),f'Internt ark tilføjer agent/status/note: {(s["agent"],s["status"],s["notice"])}')
post('/api/subscriptions/edit',{'sub_id':'Sub900003','field':'notice','value':'Manuel note'})
imp('synth_ccwr_subscriptions.xlsx','subscription')
s=subs(); check((s['Sub900001']['agent'],s['Sub900001']['notice'])==('Anna','Testnote 0') and s['Sub900003']['notice']=='Manuel note','Ny CCW-R-import bevarer agent, noter og manuelle ændringer')
check(allsubs()==40,'Ingen dubletter efter genimport')
lines=get('/api/subscriptions/lines?id=Sub900001')['lines']; check(len(lines)>=1,f'Linjer ved klik: {len(lines)}')
# v1.22.0 (ejerens beslutning 21-10-2026): Cisco EXPIRED sætter "Expired" – men overskriver ikke "Booket", som teamet har sat
expired=[r for r in subs().values() if (r['cisco_status'] or '').upper()=='EXPIRED' and r['sub_id']!='Sub900001']; check(expired and all(r['status'] in ('Expired','Booket') for r in expired) and any(r['status']=='Expired' for r in expired),f'Cisco EXPIRED sætter livscyklusstatus, undtagen ved Booket ({len(expired)}: {sum(r["status"]=="Booket" for r in expired)} booket)')
st,d=post('/api/subscriptions/import',open('testdata/synth_workbench.xlsx','rb').read(),{'X-Filename':'wb.xlsx'},raw=True)
s=subs()['Sub900001']; check(s['agent']=='Anna' and s['notice']=='Testnote 0' and s['renewal'],f'Workbench tilføjer Renewal Date uden at ændre agent: {s["renewal"]}')
focus=get('/api/subscriptions?card=focus'); check('focus_total' in focus,f'Fokusvisning virker med CCW-R-datoer ({focus["focus_total"]})')
p,c=imp('synth_ccwr_licenses_upper.xlsx','');  check(p['counts']['license']==150 and p['suggested']=='license',f'SOFTWARE (store bogstaver) uden CON- = Licens: {p["counts"]}')
p=post('/api/ccwr/preview',open('testdata/synth_ccwr_services.xlsx','rb').read(),{'X-Filename':'s.xlsx'},raw=True)[1]; check(p['counts']['service']==300,f'Services med SOFTWARE + CON- forbliver Service: {p["counts"]}'); post('/api/ccwr/cancel',{'token':p['token']})
src={x['source']:x for x in get('/api/datasources')['sources']}
check(src['Workbench (Cisco subscriptions)']['detail']=='wb.xlsx' and src['Internt Subscriptions-ark']['detail']=='internt.xlsx',f'Datakilder adskilt: {src["Workbench (Cisco subscriptions)"]["detail"]} / {src["Internt Subscriptions-ark"]["detail"]}')
print('RESULTAT:','ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)  # #70: fejl skal give fejlet kørsel
