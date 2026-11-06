"""Local PMC Excel import and searchable renewal data. No external services."""
import zipfile, io, json, sqlite3, datetime, re, collections
import activity
import history
import navstate
import periods
import statuses
import eastate, xml.etree.ElementTree as ET
import colfilter   # #222 del 2: fælles sidestørrelser
import blanks   # #252: tommarkører ("-", "--", "–", "N/A") = tomt felt
import baskets as baskets_mod   # v1.31.0 (#59)
from pathlib import Path
NS={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main','r':'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
FIELDS={'selection':['Servicetilstand'],'source_table':['TableName'],'customer':['Debitor Navn','Look-Up Customer Name','D Install-Site Name','[D Install-Site Global Name]'], 'product':['[D Item Name]'],'serial':['SerieNummer'],'instance':['InstansId'],'service':['D Service Level'],'d_item_end':['[D Item End Date]'],'n_item_end':['[N Item End Date]'],'expiry':['[D Item End Date]','ContractExpirationDate','[N Item End Date]'],'owner':['Service Ansvarlig'],'kam':['KAM'],'status':['Status'],'customer_status':['Status på kunden'],'opportunity':['[Adjusted Opportunity]'],'offer':['Tilbuds nr.'],'description':['Beskrivelse'],'comment':['Kommentar'],'quantity':['Quantity'],'cancelled':['Line Cancelled'],'renewal_status':['[Adjusted Renewal Status]']}
def normalized(s):return re.sub(r'\s+',' ',str(s or '').strip()).casefold()
def cell_value(cell, strings):
 v=cell.find('m:v',NS); inline=cell.find('m:is',NS)
 value=v.text if v is not None and v.text else ''.join(inline.itertext()) if inline is not None else ''
 if cell.get('t')=='s' and value:return strings[int(value)]
 return value

def import_pmc(blob):
 if len(blob)>35_000_000:raise ValueError('PMC-filen er for stor (maks. 35 MB)')
 with zipfile.ZipFile(io.BytesIO(blob)) as z:
  if len(z.namelist())>500:raise ValueError('For mange filer i Excel-arkivet')
  ss=[]
  if 'xl/sharedStrings.xml' in z.namelist():
   ss=[''.join(x.itertext()) for x in ET.fromstring(z.read('xl/sharedStrings.xml'))]
  wb=ET.fromstring(z.read('xl/workbook.xml'))
  sheets=wb.findall('.//m:sheet',NS)
  sheet=next((s for s in sheets if normalized(s.get('name'))=='data'),None)
  if sheet is None:raise ValueError('PMC-arket skal have en fane med navnet Data')
  rid=sheet.get('{%s}id'%NS['r']);rels=ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
  target=next((r.get('Target') for r in rels if r.get('Id')==rid),None)
  if not target:raise ValueError('Kunne ikke finde fanen Data i filen')
  import posixpath
  path=target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/'+target)
  if path not in z.namelist():raise ValueError('Data-fanen mangler i Excel-arkivet')
  headers={};mapped={};items=[]
  with z.open(path) as fh:
   for event,el in ET.iterparse(fh,events=('end',)):
    if not el.tag.endswith('}row'):continue
    rowno=int(el.get('r','0'))
    cells={re.match(r'[A-Z]+',c.get('r','')).group():cell_value(c,ss) for c in el.findall('m:c',NS) if re.match(r'[A-Z]+',c.get('r',''))}
    if rowno==1:
     headers=cells
     for key,aliases in FIELDS.items():
      col=next((c for alias in aliases for c,h in headers.items() if normalized(alias)==normalized(h)),None)
      if col:mapped[key]=col
     for required in ('product','serial','instance','expiry','owner'):
      if required not in mapped:raise ValueError('PMC Data mangler forventet kolonne: '+FIELDS[required][0])
    elif rowno>1 and cells:
     x={key:blanks.clean(str(cells.get(col,'') or '').strip()) for key,col in mapped.items()}   # #252: tommarkør = tom celle
     if not any(x.get(k) for k in ('product','serial','instance')):el.clear();continue
     x['row_number']=rowno
     items.append(x)
    el.clear()
  if not items:raise ValueError('Ingen PMC-datalinjer fundet')
  return items,{'columns':headers,'mapping':mapped,'rows':len(items),'sheets':[s.get('name') for s in sheets]}

def setup(db):
 with sqlite3.connect(db) as c:
  activity.setup(c)   # v1.30.0
  c.execute('CREATE TABLE IF NOT EXISTS pmc_imports (id INTEGER PRIMARY KEY,filename TEXT, imported TEXT, row_count INTEGER, mapping TEXT)')
  c.execute('CREATE TABLE IF NOT EXISTS pmc_rows (id INTEGER PRIMARY KEY, import_id INTEGER, row_number INTEGER, customer TEXT, product TEXT, serial TEXT, instance TEXT, service TEXT, expiry TEXT, owner TEXT, kam TEXT, status TEXT, offer TEXT, description TEXT, comment TEXT, quantity TEXT, cancelled TEXT, renewal_status TEXT)')
  existing={r[1] for r in c.execute('PRAGMA table_info(pmc_rows)')}
  for name in ('customer_status','opportunity','d_item_end','n_item_end','selection','source_table','xl_status','xl_comment','st_period','xl_period','cm_period','xl_cm_period'):
   if name not in existing:c.execute(f'ALTER TABLE pmc_rows ADD COLUMN {name} TEXT DEFAULT \'\'')
  # v1.22.0 (TODO 28): felter ændret i programmet efter v1.22.0 beholder programmets værdi ved nyt PMC-ark, indtil
  # brugeren vælger "Følg PMC-arket igen". Én række pr. linje og felt. Ældre rettelser (pmc_edits) får IKKE forrang.
  c.execute('CREATE TABLE IF NOT EXISTS field_overrides (line_key TEXT, field TEXT, value TEXT, changed TEXT, PRIMARY KEY(line_key,field))')
  c.execute('CREATE TABLE IF NOT EXISTS pmc_edits (line_key TEXT PRIMARY KEY, customer_status TEXT, comment TEXT, changed TEXT)')
  # v1.23.0: den periode (slutdato), en rettelse i programmet blev lavet for. Tom = før v1.23.0 (følger linjens periode i dag).
  for t in ('pmc_edits','field_overrides'):
   if 'period' not in {r[1] for r in c.execute(f'PRAGMA table_info({t})')}:c.execute(f"ALTER TABLE {t} ADD COLUMN period TEXT DEFAULT ''")
  # v1.23.0: arkets status hører til arkets udløbsdato (st_period). Eksisterende linjer får den udløbsdato, de har i dag.
  todo=c.execute("SELECT id,expiry FROM pmc_rows WHERE COALESCE(st_period,'')=''").fetchall()
  c.executemany('UPDATE pmc_rows SET st_period=? WHERE id=?',[(_per(e),i) for i,e in todo if _per(e)])
  todo=c.execute("SELECT id,expiry FROM pmc_rows WHERE COALESCE(xl_period,'')=''").fetchall()
  c.executemany('UPDATE pmc_rows SET xl_period=? WHERE id=?',[(_per(e),i) for i,e in todo if _per(e)])
  # v1.23.1: kommentaren får sin egen periode. Eksisterende linjer: samme periode som status (adfærden er uændret).
  c.execute("UPDATE pmc_rows SET cm_period=st_period WHERE COALESCE(cm_period,'')=''")
  c.execute("UPDATE pmc_rows SET xl_cm_period=xl_period WHERE COALESCE(xl_cm_period,'')=''")
  # v1.12.0: log of status changes (edit in the program or difference between two PMC imports) – used by Min uge.
  c.execute('CREATE TABLE IF NOT EXISTS pmc_status_events (id INTEGER PRIMARY KEY, line_key TEXT, owner TEXT, customer TEXT, old_status TEXT, new_status TEXT, expiry TEXT, opportunity TEXT, changed TEXT, source TEXT)')
  c.execute('CREATE INDEX IF NOT EXISTS pmc_status_events_changed ON pmc_status_events(changed)')
  c.execute('CREATE INDEX IF NOT EXISTS pmc_customer_idx ON pmc_rows(import_id,customer)')
  c.execute('CREATE INDEX IF NOT EXISTS pmc_owner_idx ON pmc_rows(import_id,owner)')

def _split_key(k):
 parts=str(k or '').rsplit('|',3)
 return parts if len(parts)==4 else None

def _apply_edits(c,iid,stats):
 """Læg programmets rettelser (pmc_edits) og forrang (field_overrides) på det nye PMC-ark.
 v1.22.0 (gennemgang): matchning i to trin. 1) Præcis linjenøgle. 2) Ellers instansnummer, så serienummer+produkt –
 men KUN hvis det er entydigt: passer en rettelse til flere nye linjer (fx samme instans- eller serienummer på flere
 linjer), lægges den ikke på nogen af dem. Den bevares uændret og tælles som "kræver afklaring" i stedet for at gætte.
 En rettelse flyttes aldrig over i en nøgle, der allerede har en rettelse (intet overskrives)."""
 edits=[r for r in c.execute('SELECT line_key,customer_status,comment,period FROM pmc_edits')]
 by_key={e[0]:e for e in edits}
 by_inst=collections.defaultdict(list);by_ser=collections.defaultdict(list)
 for e in edits:
  p=_split_key(e[0])
  if not p:continue
  cu,pr,se,ins=p
  if ins.strip():by_inst[ins.strip().upper()].append(e)
  if se.strip():by_ser[(se.strip().upper(),pr.strip().upper())].append(e)
 used=set();applied=0;moved=0;ambiguous=set();blocked=0
 rows=c.execute("SELECT id,customer,product,serial,instance,customer_status,comment FROM pmc_rows WHERE import_id=?",(iid,)).fetchall()
 overruled=0;kept=0;differs=0
 ov={}
 ovp={}
 for k,f,v,pr in c.execute("SELECT line_key,field,value,COALESCE(period,'') FROM field_overrides"):ov.setdefault(k,{})[f]=v;ovp.setdefault(k,{})[f]=pr
 keyof=lambda r:'|'.join(str(v or '') for v in r[1:5])
 # trin 1: præcise nøgler
 plan=[];exact=set()
 for r in rows:
  e=by_key.get(keyof(r))
  if e is not None:plan.append((r,e));exact.add(e[0])
 # trin 2: entydig matchning på instans / serie+produkt for linjer uden præcis nøgle
 fall=collections.defaultdict(list)
 for r in rows:
  if keyof(r) in by_key:continue
  rid,cu,pr,se,ins=r[:5];e=None
  if str(ins or '').strip():
   cand=by_inst.get(str(ins).strip().upper(),[])
   e=cand[0] if len(cand)==1 else None
  if e is None and str(se or '').strip():
   cand=by_ser.get((str(se).strip().upper(),str(pr or '').strip().upper()),[])
   e=cand[0] if len(cand)==1 else None
  if e is not None and e[0] not in exact:fall[e[0]].append((r,e))
 for k,lst in fall.items():
  if len(lst)==1:plan.append(lst[0])
  else:ambiguous.add(k)   # samme rettelse passer til flere linjer -> læg den ikke på nogen
 for r,e in plan:
  rid,cu,pr,se,ins,x_status,x_comment=r;key=keyof(r)
  # v1.19.0 (beslutning 8): Excel bestemmer. Et udfyldt felt i det nye PMC-ark vinder; kun et TOMT felt i arket
  # udfyldes med programmets værdi, så en tom celle aldrig sletter det, der er skrevet.
  sets=[];vals=[];lo=ov.get(e[0],{});lp=ovp.get(e[0],{});pers={}
  # v1.22.0: et felt, der er ændret i programmet (field_overrides), beholder programmets værdi – også når arket har en
  # anden værdi. Arkets værdi gemmes i xl_status/xl_comment, så forskellen kan vises. Kun "Følg PMC-arket igen" ophæver.
  for fld,ev,xv in (('customer_status',e[1],x_status),('comment',e[2],x_comment)):
   if fld in lo:
    kept+=1;sets.append(fld+'=?');vals.append(lo[fld] or '');pers[fld]=lp.get(fld) or e[3]
    if str(xv or '').strip() and str(xv or '').strip()!=str(lo[fld] or '').strip():differs+=1
   elif ev is not None and not str(xv or '').strip():sets.append(fld+'=?');vals.append(blanks.clean(ev));pers[fld]=e[3]   # #252: gemt "-" = tom
   elif ev is not None and str(xv or '').strip()!=str(ev or '').strip():
    overruled+=1;c.execute(f'UPDATE pmc_edits SET {fld}=? WHERE line_key=?',(str(xv).strip(),e[0]))
  if sets:
   c.execute('UPDATE pmc_rows SET '+','.join(sets)+' WHERE id=?',vals+[rid])
   # v1.23.0: en rettelse fra programmet gælder den periode, den blev lavet for (tom = før v1.23.0: linjens periode i dag)
   # v1.23.1: pr. felt – status og kommentar har hver sin periode
   for fld,col in (('customer_status','st_period'),('comment','cm_period')):
    if str(pers.get(fld) or '').strip():c.execute(f'UPDATE pmc_rows SET {col}=? WHERE id=?',(str(pers[fld])[:10],rid))
  applied+=1;used.add(e[0])
  if e[0]!=key:
   # Flyt rettelsen til den nye nøgle, så næste import matcher præcist – men kun hvis den nye nøgle er ledig
   # (ingen rettelse og ingen forrang dér). Ellers bevares begge uændret.
   if c.execute('SELECT 1 FROM pmc_edits WHERE line_key=?',(key,)).fetchone() or c.execute('SELECT 1 FROM field_overrides WHERE line_key=?',(key,)).fetchone():
    blocked+=1;continue
   c.execute('INSERT INTO pmc_edits(line_key,customer_status,comment,changed,period) SELECT ?,customer_status,comment,changed,period FROM pmc_edits WHERE line_key=?',(key,e[0]))
   c.execute('DELETE FROM pmc_edits WHERE line_key=?',(e[0],))
   c.execute('UPDATE field_overrides SET line_key=? WHERE line_key=?',(key,e[0]))
   moved+=1
 stats.update({'local_kept':kept,'local_differs':differs,'edits_overruled_by_excel':overruled,'edits_total':len(edits),'edits_applied':applied,
               'edits_rekeyed':moved,'edits_ambiguous':len(ambiguous),'edits_rekey_blocked':blocked,
               'edits_unmatched':len([e for e in edits if e[0] not in used and e[0] not in ambiguous])})

def save_import(db,filename,items,meta,stats=None):
 if stats is None:stats={}
 # #252: en tommarkør i arket er en tom celle – også for kaldere, der giver rækkerne direkte (samme regler som en tom celle)
 items=[blanks.clean_dict(x,skip=('row_number',)) for x in items]
 with sqlite3.connect(db) as c:
  cur=c.execute('INSERT INTO pmc_imports(filename,imported,row_count,mapping) VALUES(?,?,?,?)',(filename,datetime.datetime.now().isoformat(timespec='seconds'),len(items),json.dumps(meta,ensure_ascii=False)))
  iid=cur.lastrowid
  KEY="customer||'|'||product||'|'||serial||'|'||instance"
  before={r[0]:blanks.clean(r[1] or '') for r in c.execute(f'SELECT {KEY},customer_status FROM pmc_rows WHERE import_id<>?',(iid,))}   # #252: gemt "-" = tom
  # v1.23.0: det forrige arks udløbsdato og egne værdier pr. linje – til at genkende en status, der er ført videre fra sidste periode
  prev_xl={r[0]:(r[1] or '',blanks.clean(r[2] or ''),blanks.clean(r[3] or ''),r[4] or '',r[5] or '') for r in c.execute(f"SELECT {KEY},expiry,COALESCE(xl_status,''),COALESCE(xl_comment,''),COALESCE(xl_period,''),COALESCE(xl_cm_period,xl_period,'') FROM pmc_rows WHERE import_id<>?",(iid,))}
  keys=['row_number','customer','product','serial','instance','service','expiry','owner','kam','status','offer','description','comment','quantity','cancelled','renewal_status','customer_status','opportunity','d_item_end','n_item_end','selection','source_table']
  c.executemany('INSERT INTO pmc_rows(import_id,'+','.join(keys)+') VALUES('+','.join(['?']*(len(keys)+1))+')',((iid,)+tuple(x.get(k,'') for k in keys) for x in items))
  # Preserve user edits (columns AD Kommentar / AE Status på kunden) across imports.
  # v1.12.1: match on the exact line key first, then instance number, then serial + product – so a changed
  # customer name (Debitor Navn) in the new file does not lose the edit.
  # v1.22.0: arkets egne værdier (før programmets rettelser lægges på) – bruges til mærket "Excel: …" og "Følg PMC-arket igen"
  c.execute('UPDATE pmc_rows SET xl_status=COALESCE(customer_status,\'\'),xl_comment=COALESCE(comment,\'\') WHERE import_id=?',(iid,))
  # v1.23.0 (én fornyelse ad gangen): arkets status og kommentar hører til en periode (xl_period) – som udgangspunkt
  # arkets udløbsdato. Står linjen med PRÆCIS samme status og kommentar som i det forrige ark, arver værdierne det
  # forrige arks periode. Har linjen samtidig fået en ny, senere udløbsdato, er værdierne altså ført videre fra sidste
  # periode og tæller ikke som en ny booking (det sikre valg). Fordi perioden arves, holder det også, når det samme ark
  # indlæses igen og igen (gennemgang af PR #16). Først en ændret status eller kommentar i arket hører til den nye periode.
  # v1.23.1 (ejerens beslutning 21-10-2026): status og kommentar vurderes HVER FOR SIG. En uændret status beholder sin
  # periode, også når kommentaren er ændret – en ny kommentar kan altså ikke få en gammel "Booket" til at gælde den nye
  # periode. En ændret kommentar hører til arkets nye periode og vises som aktuel.
  carried=0;carried_c=0;upd=[]
  for rid,k,ex,xs,xc in c.execute(f"SELECT id,{KEY},expiry,xl_status,xl_comment FROM pmc_rows WHERE import_id=?",(iid,)).fetchall():
   per=_per(ex);sp=cp=per
   old=prev_xl.get(k)
   if old:
    if (xs or '').strip() and (xs or '').strip()==old[1].strip():
     oldp=old[3] or _per(old[0])
     if periods.is_new(oldp,per):sp=oldp;carried+=1
    if (xc or '').strip() and (xc or '').strip()==old[2].strip():
     oldp=old[4] or old[3] or _per(old[0])
     if periods.is_new(oldp,per):cp=oldp;carried_c+=1
   upd.append((sp,sp,cp,cp,rid))
  c.executemany('UPDATE pmc_rows SET xl_period=?,st_period=?,xl_cm_period=?,cm_period=? WHERE id=?',upd)
  stats['carried_old_period']=carried;stats['carried_old_comment']=carried_c
  _apply_edits(c,iid,stats)
  if before:
   now=datetime.datetime.now().isoformat(timespec='seconds')
   ev=[(k,o,cu,before[k],st or '',ex,op,now,'import') for k,o,cu,st,ex,op in c.execute(f'SELECT {KEY},owner,customer,customer_status,expiry,opportunity FROM pmc_rows WHERE import_id=?',(iid,)) if k in before and (st or '')!=before[k]]
   c.executemany('INSERT INTO pmc_status_events(line_key,owner,customer,old_status,new_status,expiry,opportunity,changed,source) VALUES(?,?,?,?,?,?,?,?,?)',ev)
  # Only keep the latest PMC snapshot; quote versions remain untouched.
  c.execute('DELETE FROM pmc_rows WHERE import_id<>?',(iid,))
  c.execute('DELETE FROM pmc_imports WHERE id<>?',(iid,))
 return iid

CUSTOMER_STATUSES=['Afventer kunden','Anden partner','AP’er fravalgt','Afventer salg','Booket','Booket til EOS','Cisco Case','Cisco Case Tabt','Cisco Case Vundet','Kunden har fravalgt','Kvalificeret','Linje annulleret','SFC/SEA','Sendt Til Riga','Take Over','Tilbud sendt','Tech refresh','Udbud','Ingen svar fra kunden']
BOOKED=statuses.BOOKED   # v1.24.0: fælles statuskategorier (statuses.py)
def update_line(db,line_id,field,value,reason='',enforce=False):
 """enforce=True (brugerens rute /api/pmc/edit, leverance 3 #63): manuel Booket kræver en ikke-tom årsag, og en låst
 linje (bookinglås) kan ikke skifte væk fra Booket her."""
 if field not in ('customer_status','comment'):raise ValueError('Ugyldigt felt')
 if field=='customer_status' and value and value not in CUSTOMER_STATUSES:raise ValueError('Ukendt kundestatus')
 if len(value)>3000:raise ValueError('Teksten er for lang')
 reason=str(reason or '').strip()
 with sqlite3.connect(db) as c:
  o=c.execute(f'SELECT COALESCE({field},\'\'),customer FROM pmc_rows WHERE id=?',(line_id,)).fetchone()
  if enforce and field=='customer_status' and o and (o[0] or '')!=value:
   import locks
   if value in statuses.BOOKED and not reason:raise ValueError('Skriv en årsag til den manuelle Booket-markering. Intet er gemt.')
   try:
    cur=c.cursor();cur.row_factory=sqlite3.Row
    rr=cur.execute('SELECT * FROM renewal_rows WHERE pmc_id=? ORDER BY minor, rid LIMIT 1',(line_id,)).fetchone()
   except sqlite3.OperationalError:rr=None
   msg=locks.guard_status_change(c,dict(rr),value) if rr else ''
   if msg:raise ValueError(msg+' Intet er gemt.')
  update_line_c(c,line_id,field,value)
  if o and (o[0] or '')!=value:   # v1.30.0: aktivitetslog i samme transaktion
   activity.log(c,'line_status' if field=='customer_status' else 'line_comment','pmc_line',_line_key(c,line_id),field=field,old=o[0] or '',new=value,
                period=current_period(c,line_id) or '',customer=o[1] or '',reason=reason if field=='customer_status' else '',details={'pmc_id':line_id})

def current_period(c,line_id):
 """v1.23.0: linjens nuværende periode = Ciscos slutdato i overblikket, ellers arkets udløbsdato."""
 try:
  r=c.execute('SELECT MAX(end_iso) FROM renewal_rows WHERE pmc_id=?',(line_id,)).fetchone()
  if r and r[0]:return r[0][:10]
 except sqlite3.OperationalError:pass
 e=(c.execute('SELECT expiry FROM pmc_rows WHERE id=?',(line_id,)).fetchone() or [''])[0]
 return _per(e)

def update_line_c(c,line_id,field,value,period=None):
 """Same as update_line on an open connection, so a mass update can run in one transaction (v1.21.3).
 v1.23.0: period = den periode (slutdato), rettelsen gælder for; standard er linjens nuværende periode."""
 if True:
  row=c.execute('SELECT id,customer,product,serial,instance FROM pmc_rows WHERE id=?',(line_id,)).fetchone()
  if not row:raise ValueError('Linjen findes ikke')
  key='|'.join(str(v or '') for v in row[1:])
  per=(period if period is not None else current_period(c,line_id)) or ''
  if field=='customer_status':
   o=c.execute('SELECT customer_status,owner,customer,expiry,opportunity FROM pmc_rows WHERE id=?',(line_id,)).fetchone()
   if (o[0] or '')!=value:
    c.execute('INSERT INTO pmc_status_events(line_key,owner,customer,old_status,new_status,expiry,opportunity,changed,source) VALUES(?,?,?,?,?,?,?,?,?)',(key,o[1],o[2],o[0] or '',value,o[3],o[4],datetime.datetime.now().isoformat(timespec='seconds'),'edit'))
  c.execute(f'UPDATE pmc_rows SET {field}=? WHERE id=?',(value,line_id))
  # v1.22.0: feltet er nu ændret i programmet og beholder sin værdi ved nyt PMC-ark (til "Følg PMC-arket igen")
  c.execute('INSERT INTO field_overrides(line_key,field,value,changed,period) VALUES(?,?,?,?,?) ON CONFLICT(line_key,field) DO UPDATE SET value=excluded.value,changed=excluded.changed,period=excluded.period',
            (key,field,value,datetime.datetime.now().isoformat(timespec='seconds'),per))
  c.execute('INSERT OR IGNORE INTO pmc_edits(line_key,changed) VALUES(?,?)',(key,datetime.datetime.now().isoformat(timespec='seconds')))
  c.execute(f'UPDATE pmc_edits SET {field}=?,changed=?,period=? WHERE line_key=?',(value,datetime.datetime.now().isoformat(timespec='seconds'),per,key))
  if per:c.execute(f"UPDATE pmc_rows SET {'st_period' if field=='customer_status' else 'cm_period'}=? WHERE id=?",(per,line_id))   # v1.23.1: pr. felt

def _line_key(c,line_id):
 row=c.execute('SELECT customer,product,serial,instance FROM pmc_rows WHERE id=?',(line_id,)).fetchone()
 if not row:raise ValueError('Linjen findes ikke')
 return '|'.join(str(v or '') for v in row)

def follow_pmc_c(c,line_id,field=''):
 """v1.22.0: "Følg PMC-arket igen" – ophæver programmets forrang for status og/eller kommentar på én PMC-linje.
 Har arket en værdi, bruges den; er arkets felt tomt, beholdes den nuværende værdi (en tom celle overskriver aldrig).
 Returnerer de felter, der havde forrang."""
 fields=[field] if field in ('customer_status','comment') else ['customer_status','comment']
 key=_line_key(c,line_id)
 done=[]
 for fld in fields:
  if not c.execute('SELECT 1 FROM field_overrides WHERE line_key=? AND field=?',(key,fld)).fetchone():continue
  c.execute('DELETE FROM field_overrides WHERE line_key=? AND field=?',(key,fld))
  xl=blanks.clean((c.execute(f"SELECT COALESCE({'xl_status' if fld=='customer_status' else 'xl_comment'},'') FROM pmc_rows WHERE id=?",(line_id,)).fetchone()[0] or '').strip())   # #252: arkets "-" = tom celle
  # v1.23.1 (gennemgang af PR #17): arkets værdi overtages med ARKETS periode. Hører den til en tidligere periode end
  # linjens nuværende (Ciscos slutdato), gælder den ikke nu: feltet bliver tomt i den nuværende periode, og arkets værdi
  # står fortsat i arket og i historikken. Ellers kunne en gammel "Booket" blive til en ny booking.
  pcol,xcol=('st_period','xl_period') if fld=='customer_status' else ('cm_period','xl_cm_period')
  xp=(c.execute(f"SELECT COALESCE({xcol},''),expiry FROM pmc_rows WHERE id=?",(line_id,)).fetchone() or ['',''])
  xp=xp[0] or _per(xp[1])
  cur_p=current_period(c,line_id)
  if xl and periods.is_new(xp,cur_p):
   if fld=='customer_status':
    o=c.execute('SELECT customer_status,owner,customer,expiry,opportunity FROM pmc_rows WHERE id=?',(line_id,)).fetchone()
    if (o[0] or ''):
     c.execute('INSERT INTO pmc_status_events(line_key,owner,customer,old_status,new_status,expiry,opportunity,changed,source) VALUES(?,?,?,?,?,?,?,?,?)',(key,o[1],o[2],o[0] or '','',o[3],o[4],datetime.datetime.now().isoformat(timespec='seconds'),'follow_pmc'))
   c.execute(f"UPDATE pmc_rows SET {fld}='',{pcol}=? WHERE id=?",(cur_p,line_id))
   c.execute(f'UPDATE pmc_edits SET {fld}=NULL WHERE line_key=?',(key,))
   done.append(fld);continue
  if xl:
   c.execute(f'UPDATE pmc_rows SET {pcol}=? WHERE id=?',(xp or cur_p,line_id))
   if fld=='customer_status':
    o=c.execute('SELECT customer_status,owner,customer,expiry,opportunity FROM pmc_rows WHERE id=?',(line_id,)).fetchone()
    if (o[0] or '')!=xl:
     c.execute('INSERT INTO pmc_status_events(line_key,owner,customer,old_status,new_status,expiry,opportunity,changed,source) VALUES(?,?,?,?,?,?,?,?,?)',(key,o[1],o[2],o[0] or '',xl,o[3],o[4],datetime.datetime.now().isoformat(timespec='seconds'),'follow_pmc'))
   c.execute(f'UPDATE pmc_rows SET {fld}=? WHERE id=?',(xl,line_id))
   c.execute(f'UPDATE pmc_edits SET {fld}=? WHERE line_key=?',(xl,key))
  done.append(fld)
 return done

def follow_pmc(db,line_id,field=''):
 with sqlite3.connect(db) as c:
  before=c.execute('SELECT customer_status,comment,customer FROM pmc_rows WHERE id=?',(int(line_id),)).fetchone()
  done=follow_pmc_c(c,int(line_id),field)
  if done and before:   # v1.30.0: aktivitetslog
   after=c.execute('SELECT customer_status,comment FROM pmc_rows WHERE id=?',(int(line_id),)).fetchone()
   for fld in done:
    i=0 if fld=='customer_status' else 1
    activity.log(c,'line_follow_pmc','pmc_line',_line_key(c,int(line_id)),field=fld,old=before[i] or '',new=after[i] or '',
                 period=current_period(c,int(line_id)) or '',customer=before[2] or '',details={'pmc_id':int(line_id)})
  return done

def override_info(c,ids):
 """{pmc_id: {felt: {'local': True, 'pmc': arkets værdi, 'differs': bool}}} for linjer med programmets forrang."""
 ids=[int(x) for x in ids if x is not None]
 if not ids:return {}
 out={}
 try:
  q=f"SELECT r.id,o.field,o.value,r.xl_status,r.xl_comment FROM pmc_rows r JOIN field_overrides o ON o.line_key=COALESCE(r.customer,'')||'|'||COALESCE(r.product,'')||'|'||COALESCE(r.serial,'')||'|'||COALESCE(r.instance,'') WHERE r.id IN ({','.join('?'*len(ids))})"
  for rid,fld,val,xs,xc in c.execute(q,ids):
   xl=blanks.clean((xs if fld=='customer_status' else xc) or '')   # #252
   out.setdefault(rid,{})[fld]={'local':True,'pmc':xl,'differs':bool(xl.strip()) and xl.strip()!=(val or '').strip()}
 except sqlite3.OperationalError:
  return {}
 return out

def _qcol(cols,name,default="''"):
 return name if name in cols else f'{default} AS {name}'

def quote_links_c(c):
 """Index quote lines by Cisco instance, falling back to serial; never match by customer name alone.
 v1.28.0 (issue #50): hver post fortæller også, om linjen er fravalgt i tilbuddet ('excluded'), om versionen er tilbuddets
 nyeste ('latest'), om tilbuddet er booket, tilbuddets ansvarlige og den fornyelsesperiode, tilbuddet blev koblet til
 ('period' = linjens slutdato hos Cisco, da tilbuddet blev gemt; tom = ukendt, fx tilbud gemt før v1.28.0).
 Fravalgte linjer er med (tilbudsreferencen skal kunne ses på dem), men tæller ikke som tilbudsbehandling."""
 try:
  cols={r[1] for r in c.execute('PRAGMA table_info(quotes)')}
  if not cols:return {}
  q=(f"SELECT id,draft,name,version,status,lines,{_qcol(cols,'kind',repr('renewal'))},{_qcol(cols,'owner')},{_qcol(cols,'booked_at')},"
     f"{_qcol(cols,'archived','0')} FROM quotes WHERE {'COALESCE(deleted,0)=0' if 'deleted' in cols else '1'} ORDER BY id DESC")
  quotes=[dict(zip(('id','draft','name','version','status','lines','kind','owner','booked_at','archived'),r)) for r in c.execute(q)]
 except sqlite3.OperationalError:return {}   # v1.27.0: ingen tilbudstabel endnu (ny database) = ingen tilbudsbehandling
 latest={}
 for q in quotes:
  k=(q['kind'] or 'renewal',q['draft'])
  if k not in latest or (q['version'] or 0)>latest[k]:latest[k]=q['version'] or 0
 # #64: tilbuddets interne behandlingsfrist (tre kalendermåneder). Udløbet = tilbuddet giver ikke længere tilbudsbehandling
 # (I gang). Booket/Fravalgt følger fortsat status. Mangler fristen (tilbud gemt for et øjeblik siden), er den ikke udløbet.
 import deadlines
 dmap=deadlines.quote_map(c);day=deadlines.today()
 expired={k for k,row in dmap.items() if deadlines.expired(deadlines.effective(row),day)}
 anchors={}
 try:
  for qid,key,per in c.execute('SELECT quote_id,key,period FROM quote_periods'):anchors[(qid,key)]=per
 except sqlite3.OperationalError:pass
 links={}
 for q in quotes:
  try: lines=json.loads(q['lines'] or '[]')
  except (ValueError,TypeError): continue
  seen=set()
  for line in lines:
   if not isinstance(line,dict):continue
   key=quote_key(line)
   if not key:continue
   # v1.35.1 (#80, gennemgang af PR #81): Ciscos Line Type NEW (ny dækning) er ikke en fornyelse og kobles ikke – ingen
   # afledt I gang, ansvarlig, overlap eller lås. Springes over FØR dubletreglen. Linjer uden Line Type kobles som hidtil.
   if str(line.get('line_type') or '').strip().upper()=='NEW':continue
   excluded=line.get('excluded') is True
   if key in seen:   # samme nummer to gange i ét tilbud: tilvalgt vinder
    if not excluded:
     for e in links[('I' if key[0]=='I' else 'S',key[2:])]:
      if e['id']==q['id']:e['excluded']=False
    continue
   seen.add(key)
   links.setdefault(('I' if key[0]=='I' else 'S',key[2:]),[]).append({'id':q['id'],'draft':q['draft'],'name':q['name'],'version':q['version'],
     'status':q['status'] or 'Kladde','kind':q['kind'] or 'renewal','owner':q['owner'] or '','booked':bool(q['booked_at']),
     'excluded':excluded,'latest':(q['version'] or 0)==latest[(q['kind'] or 'renewal',q['draft'])],'period':anchors.get((q['id'],key),''),
     'archived':bool(q['archived']),'minor':str(line.get('major_minor') or '').strip().casefold().startswith('minor'),
     'deadline_expired':(q['kind'] or 'renewal',q['draft']) in expired and not q['booked_at'] and str(q['status'] or 'Kladde').strip().casefold() in deadlines.HANDLING})
 annotate(links,db_resolver(c))
 return links

def _nk(v):
 """Samme nummerregel som renewal.num_key (overblikkets serial_n/instance_n)."""
 return history._norm(str(v or '').replace('\xa0','').replace('-','').replace(' ',''))

def db_resolver(c):
 """(kind, nummer) -> hovedlinjer (ident) i Fornyelsesoverblikket. None, hvis overblikket ikke er bygget endnu."""
 try:
  if 'instance_n' not in {r[1] for r in c.execute('PRAGMA table_info(renewal_rows)')}:return None
 except sqlite3.OperationalError:return None
 def resolve(pairs):
  out={}
  for kind,col in (('I','instance_n'),('S','serial_n')):
   nums=sorted({_nk(n) for k,n in pairs if k==kind})
   for i in range(0,len(nums),900):
    part=nums[i:i+900]
    for n,ident in c.execute(f'SELECT {col},ident FROM renewal_rows WHERE minor=0 AND {col} IN ({",".join("?"*len(part))})',part):
     out.setdefault((kind,n),set()).add(ident)
  return out
 return resolve

def rows_resolver(rows):
 """Samme opslag ud fra overblikkets rækker i hukommelsen (bruges under ombygningen)."""
 idx={}
 for r in rows:
  if r.get('minor'):continue
  for kind,v in (('I',r.get('instance')),('S',r.get('serial'))):
   if _nk(v):idx.setdefault((kind,_nk(v)),set()).add(r['ident'])
 return lambda pairs:{(k,_nk(n)):idx[(k,_nk(n))] for k,n in pairs if (k,_nk(n)) in idx}

def annotate(links,resolve):
 """v1.28.0 (gennemgang af PR #56): hver tilbudspost får den overbliks-linje (ident), den sikkert peger på. Peger nummeret
 på flere hovedlinjer, er koblingen usikker ('unsafe'): den giver hverken tilbudsbehandling, ansvarlig eller status."""
 if resolve is None:return links
 found=resolve(list(links))
 for (kind,num),lst in links.items():
  idents=found.get((kind,_nk(num)),set())
  for e in lst:
   e['ident']=next(iter(idents)) if len(idents)==1 else ''
   e['unsafe']=len(idents)>1
 return links

class Links(dict):
 """v1.31.0 (#59): tilbudskoblinger + aktive fornyelseskurve (attributten baskets). Opfører sig som før som en dict."""
 baskets=None

def links_c(c):
 links=Links(quote_links_c(c))
 try:links.baskets=baskets_mod.active_map(c)   # v1.31.0: kurvtilknytninger giver afledt "I fornyelseskurv"
 except sqlite3.OperationalError:links.baskets=None
 return links

def quote_links(db):
 with sqlite3.connect(db) as c:
  return links_c(c)

def quote_key(line):
 """v1.28.0: 'I:<instans>' – eller 'S:<serie>', når tilbudslinjen ikke har et instansnummer (samme forsigtige regel som før)."""
 instance=history._norm(line.get('instance'))
 if instance:return 'I:'+instance
 serial=history._norm(line.get('serial'))
 return 'S:'+serial if serial else ''

def row_period(row):
 """Linjens fornyelsesperiode: Ciscos slutdato i overblikket, ellers PMC-arkets udløbsdato."""
 return str(row.get('end_iso') or '')[:10] or _per(row.get('expiry'))

def link_is_old(link,row_per):
 """v1.28.0: tilbuddet hører til en tidligere fornyelsesperiode (Cisco har forlænget linjen, siden tilbuddet blev koblet)."""
 return bool(link.get('period') and row_per and periods.is_new(link['period'],row_per))

def matches_for_row(row,links):
 """Alle tilbudsposter for en linje: tilbudslinjer med samme instansnummer OG tilbudslinjer med samme serienummer, der
 ikke har et instansnummer (serie bruges kun fra dem). v1.28.0 (gennemgang af PR #56): begge slags samles, så samme enhed
 genkendes på tværs af tilbud. Usikre koblinger (nummeret findes på flere hovedlinjer) springes over. Én post pr. tilbud
 (tilvalgt vinder)."""
 instance=history._norm(row.get('instance'))
 serial=history._norm(row.get('serial'))
 ident=row.get('ident') or ''
 out={}
 for m in (links.get(('I',instance),[]) if instance else [])+(links.get(('S',serial),[]) if serial else []):
  if m.get('unsafe') or (ident and m.get('ident') and m['ident']!=ident):continue
  if m['id'] in out:
   if not m.get('excluded') and out[m['id']].get('excluded'):out[m['id']]=m
   continue
  out[m['id']]=m
 return list(out.values())

def link_for_row(row,links):
 """v1.31.0 (#59): tilbudsbehandling + fornyelseskurve. Et tilbud (Godkendt/Sendt/I tilbud) vises før kurven; en aktiv
 kurvtilknytning i linjens nuværende periode giver ellers "I fornyelseskurv" (kategorien I gang via statuses.classify –
 en skreven status og Servicetilstand Fravalgt vinder fortsat). Kurven skriver aldrig en status."""
 res=_quote_link_for_row(row,links)
 bm=getattr(links,'baskets',None)
 if bm:
  mem=baskets_mod.members_for(row,bm,row_period(row))
  res['baskets']=[{'id':m['id'],'number':m['number'],'name':m['name']} for m in mem]
  # v1.37.0 (#74, PR 2): foreløbigt fravalgt i gentegningskladden (nyeste sammenholdning) – afledt, ingen status skrevet
  res['basket_pending']=[f"{m['number']} ({m['pending']})" for m in mem if m.get('pending')]
  if mem and res['treatment'] in ('not_started','closed'):res['treatment']='in_basket'
 return res

def _quote_link_for_row(row,links):
 # Prefer exact instance; fallback to serial only if the quote line has no instance.
 # v1.28.0 (issue #50): kun hvert tilbuds nyeste version, kun den aktuelle fornyelsesperiode – og fravalgte linjer giver
 # ikke tilbudsbehandling (de vises som tilbudsreference og bliver Fravalgt via status).
 per=row_period(row)
 matches=[m for m in matches_for_row(row,links) if m.get('latest',True) and not link_is_old(m,per)]
 shown=sorted(matches,key=lambda m:-m['id'])[:8]
 active=[m for m in matches if not m.get('excluded') and not m.get('deadline_expired')]   # #64: udløbet frist = ingen behandling
 drafts={(m.get('kind'),m['draft']) for m in matches}
 # v1.37.0 (#74, ejerens beslutning 1 og A): fravalgt i et UBOOKET Renewal-tilbud under behandling = foreløbigt fravalgt
 # (I gang, afledt – der skrives ingen status). Kun tilbuddets nyeste version i linjens nuværende fornyelse (som ovenfor), ikke
 # EA-tilbud, ikke bookede tilbud, kun behandlingsstatus (Kladde/Sendt/Afventer/Godkendt – en manuel Afvist/Fravalgt/Udløbet
 # giver det ikke) og kun før fristen (#64) er udløbet. Et tilvalg i et andet tilbud under behandling vinder.
 import deadlines
 pending=[m for m in matches if m.get('excluded') and (m.get('kind') or 'renewal')=='renewal' and not m.get('booked')
          and not m.get('deadline_expired') and str(m.get('status') or 'Kladde').strip().casefold() in deadlines.HANDLING]
 pend=[f"{m.get('draft','')} v{m.get('version','')}" for m in sorted(pending,key=lambda m:-m.get('id',0))]
 if not active:
  return {'treatment':'declined_pending' if pend else 'not_started','quote_links':shown,'quote_conflict':len(drafts)>1,'pending':pend}
 quote_statuses=[str(q['status']).lower() for q in active]   # v1.24.0: må ikke hedde 'statuses' (modulet)
 if any(st in ('godkendt',) for st in quote_statuses) or any(q.get('booked') for q in active): treatment='approved'
 elif any(st in ('sendt til kunden','afventer svar') for st in quote_statuses):treatment='sent'
 elif any(st=='kladde' for st in quote_statuses):treatment='in_quote'
 else:treatment='declined_pending' if pend else 'closed'
 return {'treatment':treatment,'quote_links':shown,'quote_conflict':len(drafts)>1,'pending':pend}

# #165: kolonnerne i PMC-arkets kolonnevalg (nøglerne i index.html = kolonnefiltrenes navne). Kun disse kan gemmes på en profil.
VIEW_COLS=('sel','customer','product','serial','instance','service','selection','source_table','expiry','d_item_end','n_item_end',
           'owner','kam','status','customer_status','treatment','comment','offer')
COLUMN_EXPR={'customer':'customer','product':'product','serial':'serial','instance':'instance','service':'service','selection':'selection','source_table':'source_table','expiry':'ISODATE(expiry)','d_item_end':'ISODATE(d_item_end)','n_item_end':'ISODATE(n_item_end)','owner':'OWNERMAP(owner)','kam':'kam','status':'status','customer_status':'customer_status','treatment':'TREATMENT(instance,serial,expiry)','comment':'comment','offer':'offer'}
TREATMENT_LABELS={'not_started':'Ikke startet','in_quote':'I tilbud','sent':'Sendt til kunde','approved':'Godkendt','closed':'Afsluttet','in_basket':'I gentegningskladde',
 'declined_pending':'Foreløbigt fravalgt i tilbud'}   # v1.37.0 (#74)
BASKET_PENDING_LABEL='Foreløbigt fravalgt i gentegningskladde'   # v1.37.0 (#74, PR 2): afledt fra sammenholdning – kategorien er fortsat I gang
def _per(value):
 """v1.23.0: en dato som 'YYYY-MM-DD' (periode), ellers ''."""
 x=iso_date(value)[:10]
 return x if periods._d(x) else ''

def iso_date(value):
 v=str(value or '').strip()
 if re.match(r'\d{4}-\d{2}-\d{2}',v):return v[:10]
 try:
  n=float(v.replace(',','.'))
  if 1<=n<=80000:return (datetime.date(1899,12,30)+datetime.timedelta(days=int(n))).isoformat()
 except ValueError:pass
 for fmt in ('%d-%b-%Y','%d-%b-%y','%d-%m-%Y','%d.%m.%Y','%d/%m/%Y'):
  try:return datetime.datetime.strptime(v[:11].strip(),fmt).date().isoformat()
  except ValueError:pass
 return v
def _col_expr(col):
 return 'COALESCE(TRIM(BLANK('+COLUMN_EXPR[col]+')),\'\')'   # #252: gemte tommarkører vises og filtreres som tomme
def _parse_column_filters(raw):
 if not raw:return {}
 try:data=json.loads(raw)
 except ValueError:raise ValueError('Ugyldigt kolonnefilter')
 if not isinstance(data,dict):raise ValueError('Ugyldigt kolonnefilter')
 out={}
 for col,f in data.items():
  if col not in COLUMN_EXPR or not isinstance(f,dict):continue
  if isinstance(f.get('in'),list):out[col]={'in':[str(x)[:500] for x in f['in'][:20000]]}
  elif isinstance(f.get('out'),list):out[col]={'out':[str(x)[:500] for x in f['out'][:20000]]}
  elif str(f.get('contains','')).strip():out[col]={'contains':str(f['contains']).strip()[:200]}
 return out
def _prepare(c,db):
 c.row_factory=sqlite3.Row
 # SQLite LIKE is not Unicode-case-insensitive (e.g. Ø/ø).
 c.create_function('UNICODE_CASEFOLD',1,lambda value: str(value or '').casefold(),deterministic=True)
 mapping={}
 try:
  for emp in c.execute('SELECT display_name,initials,aliases FROM employees WHERE active=1'):
   for token in [emp['display_name'],emp['initials'],*json.loads(emp['aliases'] or '[]')]:
    if token and token.strip():mapping[token.strip().casefold()]=emp['display_name']
 except sqlite3.OperationalError:pass
 links=quote_links(db)
 c.create_function('OWNERMAP',1,lambda v: mapping.get(str(v or '').strip().casefold(),v or ''),deterministic=True)
 c.create_function('ISODATE',1,iso_date,deterministic=True)
 c.create_function('BLANK',1,blanks.clean,deterministic=True)   # #252
 ea_inst,ea_ser=eastate.load(c)
 c.create_function('EASTATE',3,lambda i,se,lvl: eastate.lookup(ea_inst,ea_ser,i,se,lvl),deterministic=True)
 c.create_function('TREATMENT',3,lambda i,s,e: TREATMENT_LABELS[link_for_row({'instance':i,'serial':s,'expiry':e},links)['treatment']],deterministic=True)
 # #178: den fælles beregnede kategori (samme regel som dashboardet herunder og Min side i PMC-tilstanden)
 c.create_function('CATEGORY',6,lambda st,sel,off,i,s,e: statuses.category(st,statuses.is_optout(sel),off,link_for_row({'instance':i,'serial':s,'expiry':e},links)['treatment']),deterministic=True)
 return mapping,links
def _where(filters,imp_id,mapping,skip_col=None):
 where=['import_id=?'];params=[imp_id]
 q=str(filters.get('q','')).strip()[:120]
 if q:
  qn=''.join(ch for ch in q.casefold() if ch not in '- ')
  # #252 (review AFL-263-2, P3): søgningen læser de samme rensede værdier, som vises (en gemt "N/A" er et tomt felt)
  norm=[f"instr(replace(replace(lower(BLANK({col})),'-',''),' ',''),?)>0" for col in ('serial','instance')] if len(qn)>=4 else []
  where.append('('+' OR '.join([f'instr(UNICODE_CASEFOLD(BLANK({col})), ?) > 0' for col in ['customer','product','serial','instance','description','offer']]+norm)+')');params.extend([q.casefold()]*6+[qn]*len(norm))
 owner=str(filters.get('owner','')).strip()[:120]
 if owner:
  equivalents=[key for key,val in mapping.items() if val==owner]
  if equivalents:where.append('UNICODE_CASEFOLD(owner) IN ('+','.join('?' for _ in equivalents)+')');params.extend(equivalents)
  else:where.append('owner=?');params.append(owner)
 customer=str(filters.get('customer','')).strip()[:160]
 if customer:where.append('customer=?');params.append(customer)
 # #178: klik fra Min sides "Kunder at tage fat i" i PMC-tilstanden – kun de valgte beregnede kategorier (fx none,in_progress).
 # Kun afgrænsning af listen; ingen status ændres.
 cats=[x for x in str(filters.get('cats','')).split(',') if x in statuses.ORDER]
 if cats:where.append('CATEGORY(customer_status,selection,offer,instance,serial,expiry) IN (SELECT value FROM json_each(?))');params.append(json.dumps(cats))
 expiry=str(filters.get('expiry','')).strip()
 if expiry in ('30','90','365'):
  # v1.11.9: compare normalised dates (ISO text, Excel serials and text dates like 16-Nov-2026).
  today=datetime.date.today()
  end=today+datetime.timedelta(days=int(expiry))
  where.append("(ISODATE(expiry) LIKE '____-__-__' AND ISODATE(expiry) BETWEEN ? AND ?)")
  params.extend([today.isoformat(),end.isoformat()])
 # Optional inclusive date bounds. Missing from-date means earliest record.
 date_from=str(filters.get('from','')).strip()
 date_to=str(filters.get('to','')).strip()
 for label,value,op in [('Fra dato',date_from,'>='),('Til dato',date_to,'<=')]:
  if value:
   try:date=datetime.date.fromisoformat(value)
   except ValueError:raise ValueError(label+' er ugyldig')
   where.append(f"(ISODATE(expiry) LIKE '____-__-__' AND ISODATE(expiry) {op} ?)")
   params.append(date.isoformat())
 if date_from and date_to and date_from>date_to:raise ValueError('Fra dato er efter Til dato')
 # v1.11.11: lines covered by an Enterprise Agreement are renewed through the EA – hidden unless asked for.
 # #208: afgrænsning fra Datakontrol (kontrol 3) – id'erne sættes kun af serveren. Afgrænsningen viser alle kontrollens rækker,
 # også dem under EA (som "Vis EA"), så antallet er det samme som på siden.
 dk=filters.get('_dk')
 if isinstance(dk,list):where.append('id IN (SELECT value FROM json_each(?))');params.append(json.dumps(dk))
 ea=str(filters.get('ea',''))
 if ea=='only':where.append("EASTATE(instance,serial,service)<>''")
 elif ea!='show' and not isinstance(dk,list):where.append("EASTATE(instance,serial,service)=''")
 # Excel-style column filters (selected values, excluded values or "contains").
 for col,f in _parse_column_filters(filters.get('cf','')).items():
  if col==skip_col:continue
  expr=_col_expr(col)
  if 'in' in f:
   if not f['in']:where.append('0');continue
   where.append(expr+' IN (SELECT value FROM json_each(?))');params.append(json.dumps(f['in']))
  elif 'out' in f:
   if f['out']:where.append(expr+' NOT IN (SELECT value FROM json_each(?))');params.append(json.dumps(f['out']))
  else:
   where.append('instr(UNICODE_CASEFOLD('+expr+'), ?) > 0');params.append(f['contains'].casefold())
 return ' AND '.join(where),params

def column_values(db,filters):
 """Distinct values for one column, respecting every other active filter (like Excel)."""
 col=str(filters.get('col',''))
 if col not in COLUMN_EXPR:raise ValueError('Ukendt kolonne')
 with sqlite3.connect(db) as c:
  mapping,_=_prepare(c,db)
  imp=c.execute('SELECT id FROM pmc_imports ORDER BY id DESC LIMIT 1').fetchone()
  if not imp:return {'values':[],'more':False,'distinct':0}
  clause,params=_where(filters,imp['id'],mapping,skip_col=col)
  expr=_col_expr(col)
  search=str(filters.get('search','')).strip()[:200]
  inner='SELECT '+expr+' AS v FROM pmc_rows WHERE '+clause
  sql='SELECT v,COUNT(*) AS n FROM ('+inner+')'+(' WHERE instr(UNICODE_CASEFOLD(v), ?) > 0' if search else '')+' GROUP BY v ORDER BY v=\'\', UNICODE_CASEFOLD(v)'
  args=params+([search.casefold()] if search else [])
  rows=c.execute(sql+' LIMIT 1001',args).fetchall()
  distinct=c.execute('SELECT COUNT(*) FROM ('+sql+')',args).fetchone()[0] if len(rows)>1000 else len(rows)
 return {'col':col,'values':[{'v':r['v'],'n':r['n']} for r in rows[:1000]],'more':len(rows)>1000,'distinct':distinct}

def _currency(c):
 """#256 (beslutning 7): valutaen fra indstillingen \"Valuta for PMC-priser\" – samme kilde som Min uge. '' = ikke bekræftet."""
 import renewal
 return renewal.currency(c)

def search(db,filters):
 with sqlite3.connect(db) as c:
  mapping,links=_prepare(c,db)
  imp=c.execute('SELECT * FROM pmc_imports ORDER BY id DESC LIMIT 1').fetchone()
  if not imp:return {'import':None,'total':0,'rows':[],'customers':0,'owners':[]}
  clause,params=_where(filters,imp['id'],mapping)
  total=c.execute('SELECT COUNT(*) FROM pmc_rows WHERE '+clause,params).fetchone()[0]
  offset=max(0,int(filters.get('offset',0) or 0))   # #222 del 2: ingen loftgrænse – "Alle" henter side efter side
  limit=20000 if str(filters.get('all',''))=='1' else colfilter.page_limit(filters,50)
  order='customer,expiry,product'
  sort=str(filters.get('sort',''))
  if sort in COLUMN_EXPR:
   direction='DESC' if str(filters.get('dir',''))=='desc' else 'ASC'
   expr=_col_expr(sort)
   order=f"{expr}='' ,UNICODE_CASEFOLD({expr}) {direction},customer,product"
  # #252: et gemt ark fra før reglen kan have "-"/"N/A" – de vises som tomme felter (intet omskrives i databasen)
  rows=[blanks.clean_dict(dict(r),skip=('id','import_id','row_number')) for r in c.execute('SELECT * FROM pmc_rows WHERE '+clause+' ORDER BY '+order+' LIMIT ? OFFSET ?',params+[limit,0 if limit==20000 else offset])]
  ea_i,ea_s=eastate.load(c)
  for row in rows:
   row['ea']=eastate.lookup(ea_i,ea_s,row.get('instance'),row.get('serial'),row.get('service'))
   row.update(link_for_row(row,links))
   row['owner']=mapping.get(str(row.get('owner') or '').strip().casefold(),row.get('owner',''))
  info=override_info(c,[r['id'] for r in rows])  # v1.22.0: programmets forrang + arkets værdi
  for r in rows:
   if r['id'] in info:r['ov']=info[r['id']]
  owners=sorted({mapping.get(str(r[0]).strip().casefold(),r[0]) for r in c.execute("SELECT DISTINCT owner FROM pmc_rows WHERE import_id=? AND owner<>'' ORDER BY owner",(imp['id'],)) if blanks.clean(r[0])})
  customers=c.execute('SELECT COUNT(DISTINCT customer) FROM pmc_rows WHERE '+clause,params).fetchone()[0]
  ea_total=c.execute("SELECT COUNT(*) FROM pmc_rows WHERE import_id=? AND EASTATE(instance,serial,service)<>''",(imp['id'],)).fetchone()[0]
  summary=[blanks.clean_dict(dict(x)) for x in c.execute('SELECT customer_status,opportunity,selection,offer,instance,serial,expiry FROM pmc_rows WHERE '+clause,params)]
  def money(v):
   try:return float(str(v or '0').replace(',','.'))
   except (ValueError,TypeError):return 0.0
  # v1.27.0 (#42): samme fælles regel som Fornyelsesoverblik, Min uge og konkurrence (statuses.classify)
  cat=lambda x:statuses.category(x['customer_status'],statuses.is_optout(x['selection']),x['offer'],link_for_row({'instance':x['instance'],'serial':x['serial'],'expiry':x['expiry']},links)['treatment'])
  cats=[cat(x) for x in summary]
  booked=[x for x,k in zip(summary,cats) if k==statuses.BOOKED_CAT]
  outstanding=[x for x,k in zip(summary,cats) if k in (statuses.NONE,statuses.IN_PROGRESS)]
  optout=sum(1 for x in summary if statuses.is_optout(x['selection']))
  dashboard={'lines':len(summary),'booked':len(booked),'outstanding':len(outstanding),'booked_value':sum(money(x['opportunity']) for x in booked),'outstanding_value':sum(money(x['opportunity']) for x in outstanding),'total_value':sum(money(x['opportunity']) for x in summary),'booked_percent':round(100*len(booked)/len(summary),1) if summary else 0,'optout':optout}

  return {'import':{'filename':imp['filename'],'imported':imp['imported'],'row_count':imp['row_count'],'mapping':json.loads(imp['mapping'])},'total':total,'rows':rows,'customers':customers,'owners':owners,'offset':offset,'dashboard':dashboard,'statuses':CUSTOMER_STATUSES,'ea_total':ea_total,'currency':_currency(c)}   # #256: valuta for PMC-beløbene
