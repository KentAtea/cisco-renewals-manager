"""Local, explainable Danish natural-language PMC query helper. No external AI calls."""
import re, sqlite3, datetime

import statuses
import blanks   # #252
# v1.24.0: fælles statuskategorier (statuses.py)
BOOKED=statuses.BOOKED_STATUSES
CLOSED=statuses.DECLINED_STATUSES

def ask(db, question, selected_owner=''):
 q=' '.join(str(question or '').strip().lower().split())
 if not q or len(q)>500: raise ValueError('Skriv et spørgsmål på højst 500 tegn.')
 today=datetime.date.today()
 # v1.21.0: after the switch date the questions are answered from the Fornyelsesoverblik (Cisco Service + Licenser,
 # FYRR/PYRR, ansvarlig også for linjer der ikke er i PMC) instead of the PMC sheet. Same rules and filters.
 import renewal
 renewal.setup(db)
 with sqlite3.connect(db) as c0:use_new=renewal.active(c0)
 if use_new:renewal.rebuild(db)
 with sqlite3.connect(db) as c:
  c.row_factory=sqlite3.Row
  import pmc as _pmc
  c.create_function('ISODATE',1,_pmc.iso_date,deterministic=True)
  import eastate as _ea
  _ei,_es=_ea.load(c)
  c.create_function('EASTATE',3,lambda i,se,lvl:_ea.lookup(_ei,_es,i,se,lvl),deterministic=True)
  T='pmc_rows'
  if use_new:
   c.execute('CREATE TEMP VIEW rn_src AS SELECT 0 AS import_id,customer,product,description,end_iso AS expiry,owner,customer_status,'
             "CAST(COALESCE(value,0) AS TEXT) AS opportunity,nav AS selection,instance,serial,service_level AS service,ea FROM renewal_rows WHERE "+renewal.work_where(today))
   T='rn_src';imp={'id':0}
   where=['import_id=?',"ea=''"]
  else:
   imp=c.execute('SELECT id FROM pmc_imports ORDER BY id DESC LIMIT 1').fetchone()
   if not imp:return {'answer':'Importér et PMC-ark først, så kan jeg søge i dine fornyelsesdata.','rows':[],'filters':{},'count':0,'mode':'lokal regelsøgning'}
   # #252 (review AFL-263-2): et gemt PMC-ark kan have "-", "--", "–" og "N/A" – de læses som tomme felter (intet omskrives)
   c.create_function('BLANK',1,blanks.clean,deterministic=True)
   c.execute('CREATE TEMP VIEW pm_src AS SELECT import_id,'+','.join(f'BLANK({f}) AS {f}' for f in ('customer','product','description','expiry','owner','customer_status','opportunity','selection','instance','serial','service'))+' FROM pmc_rows')
   T='pm_src'
   where=['import_id=?',"EASTATE(instance,serial,service)=''"]
  params=[imp['id']]; notes=['uden linjer under EA']
  owners=[x[0] for x in c.execute(f'SELECT DISTINCT owner FROM {T} WHERE import_id=? AND owner<>? ORDER BY owner',(imp['id'],''))]
  owner=selected_owner.strip()
  explicit=re.search(r'\b(?:agent|ansvarlig|medarbejder)\s+([\w-]+)',q)
  if explicit:
   found=next((x for x in owners if x.lower()==explicit.group(1).lower()),None)
   if found:owner=found
  if re.search(r'\b(alle|hele teamet|teamet)\b',q):owner=''
  if owner:where.append('owner=?');params.append(owner);notes.append('ansvarlig: '+owner)
  days=None
  match=re.search(r'(?:næste|inden for|kommende)\s+(\d{1,3})\s+dage',q)
  if match:days=min(730,int(match.group(1)))
  elif 'næste måned' in q:days=30
  elif 'næste kvartal' in q:days=90
  elif 'næste år' in q or '12 måneder' in q:days=365
  if days is not None:
   start=(today-datetime.date(1899,12,30)).days
   end=(today+datetime.timedelta(days=days)).isoformat()
   where.append("(ISODATE(expiry) LIKE '____-__-__' AND ISODATE(expiry) BETWEEN ? AND ?)")
   params.extend([today.isoformat(),end]);notes.append('næste '+str(days)+' dage')
  else:
   months={'januar':1,'februar':2,'marts':3,'april':4,'maj':5,'juni':6,'juli':7,'august':8,'september':9,'oktober':10,'november':11,'december':12}
   month=next((n for name,n in months.items() if name in q),None)
   yearmatch=re.search(r'\b20\d\d\b',q)
   year=int(yearmatch.group()) if yearmatch else today.year
   if month:
    import calendar
    begin=datetime.date(year,month,1);end=datetime.date(year,month,calendar.monthrange(year,month)[1]);serial=lambda d:(d-datetime.date(1899,12,30)).days
    where.append("(ISODATE(expiry) LIKE '____-__-__' AND ISODATE(expiry) BETWEEN ? AND ?)")
    params.extend([begin.isoformat(),end.isoformat()]);notes.append('udløb: '+str(month)+'/'+str(year))
   elif 'resten af året' in q or 'resten af år' in q:
    end=datetime.date(today.year,12,31);serial=lambda d:(d-datetime.date(1899,12,30)).days
    where.append("(ISODATE(expiry) LIKE '____-__-__' AND ISODATE(expiry) BETWEEN ? AND ?)")
    params.extend([today.isoformat(),end.isoformat()]);notes.append('resten af '+str(today.year))
  if re.search(r'\b(ikke fulgt op|mangler|udestående|ikke håndteret|ikke booket)\b',q):
   where.append(f"COALESCE(customer_status,'') NOT IN ({','.join('?'*len(BOOKED+CLOSED))}) AND LOWER(TRIM(COALESCE(selection,'')))<>'fravalgt'");params.extend(BOOKED+CLOSED);notes.append('ikke booket/fravalgt (inkl. fravalgt i Navision)')
  elif re.search(r'\b(booket|bookede)\b',q):
   where.append(f"customer_status IN ({','.join('?'*len(BOOKED))}) AND LOWER(TRIM(COALESCE(selection,'')))<>'fravalgt'");params.extend(BOOKED);notes.append('booket')   # v1.27.0 (#42)
  elif 'tilbud sendt' in q:
   where.append('customer_status=?');params.append('Tilbud sendt');notes.append('tilbud sendt')
  elif 'fravalgt' in q:
   where.append(f"(customer_status IN ({','.join('?'*len(CLOSED))}) OR LOWER(TRIM(COALESCE(selection,'')))='fravalgt')");params.extend(CLOSED);notes.append('fravalgt (inkl. fravalgt i Navision)')
  product_patterns=[('ise',r'\bise\b'),('dna',r'\bdna\b'),('meraki',r'\bmeraki\b'),('umbrella',r'\bumbrella\b'),('webex',r'\bwebex\b'),('catalyst',r'\bcatalyst\b'),('firepower',r'\bfirepower\b'),('security',r'\bsecurity\b')]
  for word,pattern in product_patterns:
   if re.search(pattern,q):where.append('(product LIKE ? OR description LIKE ?)');params.extend(['%'+word+'%']*2);notes.append('produkt: '+word)
  customer_match=re.search(r'(?:kunde|kunden|hos)\s+["“]([^"”]+)["”]',question,re.I)
  if customer_match:
   where.append('customer LIKE ?');params.append('%'+customer_match.group(1).strip()+'%');notes.append('kunde: '+customer_match.group(1).strip())
  clause=' AND '.join(where)
  count=c.execute(f'SELECT COUNT(*) FROM {T} WHERE '+clause,params).fetchone()[0]
  customers=c.execute(f'SELECT COUNT(DISTINCT customer) FROM {T} WHERE '+clause,params).fetchone()[0]
  value=c.execute(f'SELECT opportunity FROM {T} WHERE '+clause,params).fetchall()
  def money(x):
   try:return float(str(x or '0').replace(',','.'))
   except ValueError:return 0
  total=sum(money(x[0]) for x in value)
  by_customer=[dict(r) for r in c.execute('SELECT customer, COUNT(*) AS lines, SUM(CAST(REPLACE(opportunity,\',\',\'.\') AS REAL)) AS value FROM '+T+' WHERE '+clause+' GROUP BY customer ORDER BY value DESC, lines DESC LIMIT 10',params)]
  ranking=bool(re.search(r'\b(størst|top|flest|højeste|mest)\b',q))
  title=('Topkunder efter listepris' if ranking else 'Resultat i Fornyelsesoverblikket') if use_new else ('Topkunder efter PMC-opportunity' if ranking else 'Resultat i PMC')
  intro=f'{count:,} linjer hos {customers:,} kunder'.replace(',','.')
  answer=(f'{title}: {intro}. Samlet listepris (PMC): {total:,.0f} USD – licenser har intet beløb.' if use_new else f'{title}: {intro}. Samlet Adjusted Opportunity: {total:,.0f} USD (listepris).').replace(',','.')
  if notes:answer+=' Filtre: '+', '.join(notes)+'.'
  if not notes and not ranking:answer+=' Jeg kunne ikke udlede specifikke filtre, så jeg viser hele datagrundlaget. Prøv fx "Hvilke ISE-fornyelser mangler at blive booket de næste 90 dage?"'
  return {'answer':answer,'rows':by_customer,'count':count,'customers':customers,'mode':'lokal regelsøgning','criteria':notes,'limited':True}
