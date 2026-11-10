"""Local, explainable EA screening. Heuristic leads, never Cisco eligibility decisions."""
import sqlite3, datetime, collections, re
STATUSES=['Ikke vurderet','Sendt til KAM','Under dialog','Kræver IB-validering','Ikke relevant','EA oprettet']
import statuses
BOOKED=statuses.BOOKED   # v1.24.0: fælles statuskategorier
def setup(db):
 with sqlite3.connect(db) as c:
  c.execute('CREATE TABLE IF NOT EXISTS ea_opportunities (customer TEXT PRIMARY KEY, status TEXT NOT NULL DEFAULT \'Ikke vurderet\', note TEXT NOT NULL DEFAULT \'\', updated TEXT)')
def classify(product,description,service):
 t=' '.join((product or '',description or '')).upper()
 software=bool(re.search(r'\b(ISE|DNA|DUO|UMBRELLA|SECURE ACCESS|WEBEX|MERAKI|A-FLEX|SECURITY|FIREPOWER|FMC|SUBSCRIPTION|LICEN[CS]E)\b',t)) or any(x in t for x in ('C9300-DNA','C9200-DNA','L-ISE','LIC-'))
 return software

def _customer_key(value):
 """Conservative normalization: punctuation/case only; no speculative company matching."""
 return re.sub(r'[^a-z0-9æøå]+', '', (value or '').casefold())

def _subscription_software(offer):
 t=(offer or '').upper()
 return bool(re.search(r'ISE|DNA|DUO|UMBRELLA|SECURE ACCESS|WEBEX|MERAKI|SECURITY|FIREPOWER|FMC|COLLAB|LICENSE|LICENCE|A-FLEX|ADVANTAGE|ESSENTIAL',t))

def opportunities(db,owner='',q=''):
 with sqlite3.connect(db) as c:
  c.row_factory=sqlite3.Row
  latest=c.execute('SELECT MAX(id) FROM pmc_imports').fetchone()[0]
  pmc=[dict(x) for x in c.execute('SELECT customer,product,description,service,serial,instance,expiry,owner,kam,opportunity,customer_status,comment FROM pmc_rows WHERE import_id=?',(latest,))] if latest else []
  try:
   subs=[dict(x) for x in c.execute('SELECT sub_id,customer,offer,agent,status,renewal,end,currency,monthly FROM sub_rows')]
  except sqlite3.OperationalError:
   subs=[]
  states={x['customer']:dict(x) for x in c.execute('SELECT * FROM ea_opportunities')}
 grouped={}
 def group(name):
  key=_customer_key(name)
  if not key:key='unknown:'+str(len(grouped))
  if key not in grouped:grouped[key]={'customer':name or '(ukendt kunde)','pmc':[],'subs':[],'names':set()}
  grouped[key]['names'].add(name or '')
  return grouped[key]
 for x in pmc:group(x['customer'])['pmc'].append(x)
 for x in subs:group(x['customer'])['subs'].append(x)
 result=[]
 for g in grouped.values():
  name=g['customer'];items=g['pmc'];subscriptions=g['subs']
  owners=sorted({x['owner'] for x in items if x['owner']}|{x['agent'] for x in subscriptions if x['agent']})
  if owner and owner not in owners:continue
  if q and q.casefold() not in ' '.join(g['names']).casefold():continue
  software=[x for x in items if classify(x['product'],x['description'],x['service'])]
  hardware=[x for x in items if x not in software]
  services={x['service'] for x in items if x['service']}
  dates={str(x['expiry'])[:10] for x in items if x['expiry']}
  products={x['product'] for x in items if x['product']}
  sub_offers={x['offer'] for x in subscriptions if x['offer']}
  sub_dates={str(x['renewal'] or x['end']) for x in subscriptions if x['renewal'] or x['end']}
  eligible_subs=[x for x in subscriptions if _subscription_software(x['offer'])]
  # Separate volume heuristics. Not a qualification or verified Cisco spend.
  s_score=min(95,min(35,len(software)*5)+min(20,len({x['product'] for x in software})*5)+min(25,len(eligible_subs)*7)+min(10,len(sub_offers)*3)+min(10,len(dates|sub_dates)*2)) if software or eligible_subs else 0
  h_score=min(95,min(45,len(hardware)*2)+min(20,len(services)*5)+min(20,len(dates)*2)+min(10,len(items)//10)) if hardware else 0
  def num(x):
   try:return float(str(x or '0').replace(',','.'))
   except (TypeError,ValueError):return 0
  state=states.get(name,{})
  reasons=([f'{len(software)} softwarelignende PMC-linjer'] if software else [])+([f'{len(subscriptions)} subscriptions ({len(eligible_subs)} softwareindikatorer)'] if subscriptions else [])+([f'{len(hardware)} øvrige PMC-servicelinjer'] if hardware else [])+([f'{len(dates|sub_dates)} forskellige udløbsangivelser'] if len(dates|sub_dates)>1 else [])
  evidence=[{'id':x['sub_id'],'offer':x['offer'],'agent':x['agent'],'renewal':x['renewal'],'end':x['end'],'status':x['status']} for x in subscriptions[:30]]
  result.append({'customer':name,'lines':len(items),'subscription_count':len(subscriptions),'subscription_software_count':len(eligible_subs),'subscription_evidence':evidence,'matched_names':sorted(g['names']),'software_lines':len(software),'service_lines':len(hardware),'software_score':s_score,'service_score':h_score,'expiry_dates':len(dates|sub_dates),'products':len(products),'services':len(services),'owners':owners,'kam':sorted({x['kam'] for x in items if x['kam']}),'opportunity_raw':round(sum(num(x['opportunity']) for x in items),2),'status':state.get('status','Ikke vurderet'),'note':state.get('note',''),'reasons':reasons,'qualification':'Ikke verificeret: Cisco ACV/TCV, produktdækning, Installed Base og gældende programkrav skal bekræftes. Subscription-beløb bruges ikke som verificeret EA-værdi.'})
 result.sort(key=lambda x:(-max(x['software_score'],x['service_score']),-x['subscription_count'],-x['lines'],x['customer']))
 return {'customers':result[:500],'count':len(result),'pmc_rows':len(pmc),'subscriptions':len(subs),'disclaimer':'Indikative scores fra PMC og Subscriptions – ikke Cisco EA-berettigelse. Kunder matches kun ved normaliseret navnelighed; kontroller dubletter og navnevarianter.'}

def update(db,customer,status,note):
 if not customer or len(customer)>200:raise ValueError('Ugyldigt kundenavn')
 if status not in STATUSES:raise ValueError('Ugyldig EA-status')
 if len(note)>3000:raise ValueError('Noten er for lang')
 with sqlite3.connect(db) as c:
  c.execute('INSERT INTO ea_opportunities(customer,status,note,updated) VALUES(?,?,?,?) ON CONFLICT(customer) DO UPDATE SET status=excluded.status,note=excluded.note,updated=excluded.updated',(customer,status,note,datetime.datetime.now().isoformat(timespec='seconds')))

def customer_summary(db,customer):
 with sqlite3.connect(db) as c:
  c.row_factory=sqlite3.Row
  latest=c.execute('SELECT MAX(id) FROM pmc_imports').fetchone()[0]
  if not latest:return {'error':'Ingen PMC-import'}
  rows=[dict(x) for x in c.execute('SELECT * FROM pmc_rows WHERE import_id=? AND customer=?',(latest,customer))]
 if not rows:return {'error':'Kunden blev ikke fundet'}
 status_counts=collections.Counter(x['customer_status'] or 'Ingen status' for x in rows)   # v1.24.0: må ikke hedde 'statuses' (modulet)
 comments=[{'product':str(x['product'] or ''),'comment':str(x['comment'])[:500]} for x in rows if x['comment']][:20]
 dates=sorted(set(str(x['expiry'])[:10] for x in rows if x['expiry']))
 today=datetime.date.today()
 def exp_date(x):
  try:return datetime.date.fromisoformat(str(x['expiry'])[:10])
  except (ValueError,TypeError):return None
 upcoming=[x for x in rows if (d:=exp_date(x)) and today<=d<=today+datetime.timedelta(days=90)]
 opt=lambda x:statuses.is_optout(x.get('selection'))   # v1.27.0 (#42): fælles regel
 overdue=[x for x in rows if (d:=exp_date(x)) and d<today and statuses.state(x['customer_status'],opt(x))=='open']
 booked=sum(statuses.is_booked(x['customer_status'],opt(x)) for x in rows)
 unhandled=sum(not statuses.is_closed(x['customer_status'],opt(x)) for x in rows)
 # This is a heuristic only; dates and shared customer do not prove co-term feasibility.
 consolidation=len(dates)>=3 and len(rows)>=3
 themes={'Afventer svar':r'afventer|venter|svar|tilbagemelding',
         'Tilbud':r'tilbud|quote|pris',
         'KAM-dialog':r'kam|account manager|kunde[møo]de',
         'Opsigelse/fravalg':r'opsig|fravalg|annuller|lukket',
         'EA':r'enterprise agreement|\bea\b|service ea'}
 combined=' '.join(c['comment'] for c in comments).lower()
 note_themes=[{'theme':name,'mentions':len(re.findall(pattern,combined,re.I))} for name,pattern in themes.items() if re.search(pattern,combined,re.I)]
 pending=sum(v for k,v in status_counts.items() if k in ('Tilbud sendt','Afventer kunden'))   # #234: "Ingen svar fra kunden" er Fravalgt – ikke en opfølgning
 actions=[]
 if overdue:actions.append(f'Undersøg {len(overdue)} udløbne linjer uden booking.')
 if upcoming:actions.append(f'Prioritér {len(upcoming)} linjer med udløb inden for 90 dage.')
 if pending:actions.append(f'Følg op på {pending} linjer med tilbud eller afventende kundesvar.')
 if consolidation:actions.append(f'Undersøg co-term: kunden har {len(dates)} forskellige udløbsdatoer. Aftalegrundlaget skal kontrolleres.')
 if not actions:actions.append('Gennemgå kundens åbne linjer og bekræft næste fornyelsesdato med KAM.')
 note_summary='; '.join(f'{t["theme"]} ({t["mentions"]} omtaler)' for t in note_themes) if note_themes else ('Der er produktnoter, men ingen genkendte emner.' if comments else 'Ingen produktnoter registreret.')
 narrative=(f'Kunden har {len(rows)} fornyelseslinjer, {len(upcoming)} udløber inden for 90 dage, '
            f'{booked} er booket og {unhandled} mangler håndtering. '
            f'{pending} linjer har tilbud sendt eller afventer svar. '
            +('Mulig konsolidering af udløbsdatoer bør undersøges.' if consolidation else 'Ingen tydelig konsolideringsindikator ud fra datoerne.'))
 return {'customer':customer,'lines':len(rows),'unique_products':len({x['product'] for x in rows}),'serials':len({x['serial'] for x in rows if x['serial']}),'instances':len({x['instance'] for x in rows if x['instance']}),'booked':booked,'unhandled':unhandled,'upcoming_90':len(upcoming),'overdue':len(overdue),'pending_followup':pending,'consolidation_candidate':consolidation,'narrative':narrative,'note_summary':note_summary,'note_themes':note_themes,'next_actions':actions,'status':dict(status_counts),'owners':sorted({x['owner'] for x in rows if x['owner']}),'kam':sorted({x['kam'] for x in rows if x['kam']}),'expiry_dates':dates[:20],'comments':comments,'disclaimer':'Lokal regelbaseret opsummering, ikke generativ AI. Datoer og status stammer fra seneste PMC-import. Kontroller oplysningerne mod Cisco og Navision.'}
