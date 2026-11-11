"""Local subscription snapshot import; no cloud integration."""
import activity
import colfilter
import json
import periods
import statuses
import csv
import sqlite3,zipfile,io,xml.etree.ElementTree as ET,re,datetime,posixpath
N={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main','r':'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
FIELDS={'customer':'End Customer','offer':'Offer Name','sub_id':'Subscription ID','agent':'Service Agent','status':'Status','notice':'Notice','renewal':'Renewal Date','end':'End Date','start':'Start Date','currency':'Currency','monthly':'Monthly Charge','po':'Purchase Order Number','cisco_status':'Status'}
STATES=('Booket','Fravalgt','I gang','Cancelled','Expired')
def setup(db):
 with sqlite3.connect(db) as c:
  activity.setup(c)   # v1.30.0
  c.execute('CREATE TABLE IF NOT EXISTS sub_rows (sub_id TEXT PRIMARY KEY,customer TEXT,offer TEXT,agent TEXT,status TEXT,notice TEXT,renewal TEXT,end TEXT,start TEXT,currency TEXT,monthly TEXT,po TEXT,cisco_status TEXT)')
  c.execute('CREATE TABLE IF NOT EXISTS sub_edits (sub_id TEXT PRIMARY KEY,status TEXT,notice TEXT,agent TEXT)')
  editcols={x[1] for x in c.execute('PRAGMA table_info(sub_edits)')}
  if 'agent' not in editcols:c.execute('ALTER TABLE sub_edits ADD COLUMN agent TEXT')
  c.execute('CREATE TABLE IF NOT EXISTS sub_imports (id INTEGER PRIMARY KEY,filename TEXT,imported TEXT,count INTEGER)')
  if 'source' not in {x[1] for x in c.execute('PRAGMA table_info(sub_imports)')}:c.execute("ALTER TABLE sub_imports ADD COLUMN source TEXT DEFAULT ''")
  c.execute('CREATE TABLE IF NOT EXISTS sub_lines (sub_id TEXT,line_key TEXT,item TEXT,major_minor TEXT,quantity TEXT,description TEXT,renewal TEXT,end TEXT,PRIMARY KEY(sub_id,line_key))')
  linecols={x[1] for x in c.execute('PRAGMA table_info(sub_lines)')}
  for name in ('unit_net_price','unit_list_price','line_monthly','line_currency'):
   if name not in linecols:c.execute("ALTER TABLE sub_lines ADD COLUMN "+name+" TEXT DEFAULT ''")
  existing={x[1] for x in c.execute('PRAGMA table_info(sub_rows)')}
  for name in ('last_seen','source_type','agent_source','auto_renew_term','change_deadline','status_period'):
   if name not in existing:c.execute("ALTER TABLE sub_rows ADD COLUMN "+name+" TEXT DEFAULT ''")
  # v1.23.0: status og notice hører til én fornyelse. Eksisterende værdier knyttes til den periode, de har i dag.
  periods.setup(c)
  _norm_stored_dates(c)   # #161: Excel-serietal fra tidligere importer -> ISO-dato (før perioderne udfyldes)
  todo=[(r[0],r[1],r[2]) for r in c.execute("SELECT sub_id,renewal,end FROM sub_rows WHERE COALESCE(status_period,'')=''")]
  c.executemany('UPDATE sub_rows SET status_period=? WHERE sub_id=?',[(period_of(rn,en),sid) for sid,rn,en in todo if period_of(rn,en)])
# #161: Excel gemmer en dato som et tal (dage siden 1899-12-30) med et datoformat på cellen. Et ark kan blande sådanne celler
# med tekstdatoer i samme kolonne, så hver celle vurderes for sig: tal + datoformat -> ISO-dato. Tekst er uændret.
_DATE_FMT_IDS=set(range(14,23))|set(range(27,37))|set(range(45,48))|set(range(50,59))
def _is_date_fmt(code):
 code=re.sub(r'"[^"]*"|\\.|\[[^\]]*\]','',str(code or '')).casefold()   # tekst i anførselstegn, \x og [farve/sprog] tæller ikke
 code=code.split(';')[0]
 return bool(re.search(r'[dy]',code)) or ('m' in code and not re.search(r'[hs:]',code))   # m alene = måned, med h/s/: = minut
def _date_styles(z):
 """Indeks på cellestile (s="n"), hvis talformat er et datoformat."""
 if 'xl/styles.xml' not in z.namelist():return set()
 root=ET.fromstring(z.read('xl/styles.xml'))
 custom={int(x.get('numFmtId','-1')):x.get('formatCode','') for x in root.findall('m:numFmts/m:numFmt',N)}
 out=set()
 for i,xf in enumerate(root.findall('m:cellXfs/m:xf',N)):
  try:fid=int(xf.get('numFmtId','0'))
  except ValueError:continue
  if fid in _DATE_FMT_IDS or (fid in custom and _is_date_fmt(custom[fid])):out.add(i)
 return out
def excel_serial(v,date1904=False,lo=1,hi=2958465):
 """Excel-seriedato ('46509' eller '46509.5') -> 'YYYY-MM-DD', ellers ''. Klokkeslæt (decimaler) ignoreres."""
 t=str(v if v is not None else '').strip()
 if not re.fullmatch(r'\d{1,7}(?:\.\d+)?',t):return ''
 n=int(float(t))
 if not lo<=n<=hi:return ''
 try:return ((datetime.date(1904,1,1) if date1904 else datetime.date(1899,12,30))+datetime.timedelta(days=n)).isoformat()
 except OverflowError:return ''
# Et rent tal i en datokolonne (fx en celle uden datoformat eller en CSV-celle) kan kun være en seriedato. Kun 1970–2100,
# så andre tal aldrig bliver til en opdigtet dato.
SERIAL_LO,SERIAL_HI=25569,73415
D1904_DAYS=1462   # 1904-datosystemet (fx ældre Mac-Excel) tæller fra 1904-01-01: samme dato har et 1.462 lavere tal
def norm_date(v,date1904=False):
 """#161: datofelt fra en import. Et Excel-serietal bliver til ISO-dato i arkets eget datosystem (review AFL-162-2: også
 i et 1904-ark); alt andet (tekstdatoer, tomt, ugyldigt) er uændret. Årgrænsen 1970–2100 gælder i begge systemer."""
 off=D1904_DAYS if date1904 else 0
 return excel_serial(v,date1904,lo=SERIAL_LO-off,hi=SERIAL_HI-off) or v
def _norm_item_dates(parsed):
 d1904=bool(parsed.pop('date1904',False))   # kun fra en XLSX-fil (_sheets); CSV har intet datosystem og bruger 1900
 for x in parsed['items']:
  for k in ('renewal','end','start'):x[k]=norm_date(x.get(k,''),d1904)
 for x in parsed['lines'] or []:
  for k in ('renewal','end'):x[k]=norm_date(x.get(k,''),d1904)
 return parsed
def _norm_stored_dates(c):
 """#161: tidligere importer gemte Excel-serietal som tekst (fx '46509'). De omskrives én gang til ISO-dato – samme dato,
 ingen ny periode. Perioden for status/notice (status_period) fulgte dengang slutdatoen, fordi Renewal Date ikke kunne læses;
 den flyttes til den læste Renewal Date, så den samme fornyelse ikke ligner en ny periode ved næste import. Intet slettes,
 og historikken (period_history) er uændret."""
 glob="TRIM(COALESCE({0},'')) GLOB '[0-9]*' AND TRIM({0}) NOT GLOB '*[^0-9.]*'"
 for table,cols in (('sub_rows',('renewal','end','start')),('sub_lines',('renewal','end')),('sub_sheet_rows',('renewal','end','start'))):
  if not c.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?",(table,)).fetchone():continue
  have={x[1] for x in c.execute(f'PRAGMA table_info({table})')}
  for col in cols:
   if col not in have:continue
   rows=c.execute(f'SELECT rowid,{col}'+(",renewal,end,status_period" if table=='sub_rows' else '')+f' FROM {table} WHERE '+glob.format(col)).fetchall()
   for r in rows:
    iso=excel_serial(r[1],lo=SERIAL_LO,hi=SERIAL_HI)
    if not iso:continue
    if table=='sub_rows' and col=='renewal':
     old_p=_iso_text(r[3] or '')   # perioden, som den blev beregnet før rettelsen (Renewal Date ulæselig -> slutdato)
     if r[4] and r[4]==old_p and old_p!=iso:c.execute('UPDATE sub_rows SET status_period=? WHERE rowid=?',(iso,r[0]))
    c.execute(f'UPDATE {table} SET {col}=? WHERE rowid=?',(iso,r[0]))
def _sheets(blob):
 if len(blob)>30000000:raise ValueError('Filen er for stor (maks. 30 MB)')
 with zipfile.ZipFile(io.BytesIO(blob)) as z:
  if len(z.namelist())>500:raise ValueError('Ugyldig Excel-fil')
  ss=[]
  if 'xl/sharedStrings.xml' in z.namelist():ss=[''.join(x.itertext()) for x in ET.fromstring(z.read('xl/sharedStrings.xml'))]
  dates=_date_styles(z)   # #161
  wb=ET.fromstring(z.read('xl/workbook.xml'))
  pr=wb.find('m:workbookPr',N);d1904=pr is not None and str(pr.get('date1904','')).lower() in ('1','true')
  rels=ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
  targets={x.get('Id'):x.get('Target') for x in rels}
  for sh in wb.findall('m:sheets/m:sheet',N):
   target=targets.get(sh.get('{%s}id'%N['r']))
   if not target:continue
   path=target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/'+target)
   if path not in z.namelist():continue
   root=ET.fromstring(z.read(path));rows=[]
   for row in root.findall('.//m:sheetData/m:row',N):
    vals={}
    for cell in row.findall('m:c',N):
     ref=re.match(r'[A-Z]+',cell.get('r',''))
     if not ref:continue
     v=cell.find('m:v',N);inline=cell.find('m:is',N)
     val=v.text if v is not None and v.text else ''.join(inline.itertext()) if inline is not None else ''
     if cell.get('t')=='s' and val:val=ss[int(val)]
     elif cell.get('t') in (None,'n') and val and str(cell.get('s','')).isdigit() and int(cell.get('s')) in dates:val=excel_serial(val,d1904) or val   # #161: datocelle
     vals[ref.group()]=str(val).strip()
    if vals:rows.append(vals)
   yield sh.get('name',''),rows,d1904

def _csv_rows(blob):
 """Decode Cisco/Atea CSV (UTF-8 BOM or Windows-1252), detect common delimiters."""
 if len(blob)>30000000:raise ValueError('Filen er for stor (maks. 30 MB)')
 try:raw=blob.decode('utf-8-sig')
 except UnicodeDecodeError:raw=blob.decode('cp1252')
 sample=raw[:16384]
 try:delimiter=csv.Sniffer().sniff(sample,delimiters=',;\t|').delimiter
 except csv.Error:delimiter=';' if sample.count(';')>sample.count(',') else ','
 reader=csv.reader(io.StringIO(raw,newline=''),delimiter=delimiter)
 data=[]
 for i,row in enumerate(reader):
  if i>150000:raise ValueError('CSV-filen har for mange rækker')
  if any(v.strip() for v in row):data.append({str(j):v.strip() for j,v in enumerate(row)})
 return data

def _clean_export_value(value):
 """Unwrap Cisco CSV cells serialized as JSON arrays, preserving ordinary values."""
 value=str(value or '').strip()
 if value.startswith('[') and value.endswith(']'):
  try:
   parsed=json.loads(value)
   if isinstance(parsed,list):return ', '.join(str(v) for v in parsed if v is not None)
  except (ValueError,TypeError):pass
 return value

def _cisco_state(value):
 """Normalize explicit Cisco lifecycle states; do not infer expiry from dates."""
 return _clean_export_value(value).strip().upper()

def _parse_csv(blob):
 rows=_csv_rows(blob)
 if not rows:raise ValueError('CSV-filen er tom')
 # Cisco exports can start with report metadata above the actual column headings.
 header_index=next((i for i,r in enumerate(rows[:30]) if any(v.casefold().strip()=='subscription id' for v in r.values())),None)
 if header_index is None:raise ValueError('CSV mangler kolonnen Subscription ID')
 header=rows[header_index]
 cols={v.strip().casefold():k for k,v in header.items() if v.strip()}
 def get(r,*labels):
  for label in labels:
   key=cols.get(label.casefold())
   if key is not None:return _clean_export_value(r.get(key,''))
  return ''
 body=rows[header_index+1:]
 if 'item name' in cols or 'major/minor' in cols:
  items={};lines=[];n=0
  for i,r in enumerate(body,header_index+2):
   sid=get(r,'Subscription ID');item=get(r,'Item Name')
   if not sid:continue
   n+=1
   if sid not in items:
    items[sid]={'sub_id':sid,'customer':get(r,'End Customer','End Customer Name'),'offer':get(r,'Offer Name'),'agent':'','status':'','notice':'','renewal':get(r,'Renewal Date'),'end':get(r,'End Date'),'start':get(r,'Start Date'),'currency':get(r,'Currency'),'monthly':get(r,'Monthly Charge'),'po':get(r,'Purchase Order Number','PO Number'),'cisco_status':get(r,'Subscription Status','Status'),'auto_renew_term':get(r,'Auto Renewal Term')}
   if item:
    lines.append({'sub_id':sid,'line_key':str(i),'item':item,'major_minor':get(r,'Major/Minor'),'quantity':get(r,'Quantity'),'description':get(r,'Suite Name','TF Groups','Description'),'renewal':get(r,'Renewal Date'),'end':get(r,'End Date'),'unit_net_price':get(r,'Unit Net Price'),'unit_list_price':get(r,'Unit List Price'),'line_monthly':get(r,'Monthly Charge'),'line_currency':get(r,'Currency')})
  if not items:raise ValueError('Ingen subscriptions fundet i CSV')
  return {'source':'Cisco Line Level CSV','items':list(items.values()),'lines':lines,'rows':n}
 # Header-level Cisco CSV must never inject Cisco employees into our Atea service agents.
 # Atea-specific CSV exports are identified by their explicit Service Agent column.
 atea='service agent' in cols
 items={};n=0
 for r in body:
  sid=get(r,'Subscription ID')
  if not sid:continue
  n+=1
  items[sid]={'sub_id':sid,'customer':get(r,'End Customer','End Customer Name'),'offer':get(r,'Offer Name'),'agent':get(r,'Service Agent') if atea else '', 'status':get(r,'Status') if atea else '', 'notice':get(r,'Notice') if atea else '', 'renewal':get(r,'Renewal Date'),'end':get(r,'End Date'),'start':get(r,'Start Date'),'currency':get(r,'Currency'),'monthly':get(r,'Monthly Charge','Monthly Cost'),'po':get(r,'Purchase Order Number','PO Number'),'cisco_status':get(r,'Subscription Status','Status'),'auto_renew_term':get(r,'Auto Renewal Term')}
 if not items:raise ValueError('Ingen subscriptions fundet i CSV')
 return {'source':'Atea Header' if atea else 'Cisco Header CSV','items':list(items.values()),'lines':None,'rows':n}

def parse_file(blob,filename):
 # #256 (N1): svaret har også 'rows' = antal rækker i filen med et Subscription ID (til aktivitetsloggen)
 if filename.lower().endswith('.csv'):return _norm_item_dates(_parse_csv(blob))
 if filename.lower().endswith('.xlsx'):return _norm_item_dates(parse(blob))
 raise ValueError('Vælg en .xlsx- eller .csv-fil')

def parse(blob):
 """Accept Cisco's line-level export and Atea's existing Header workbook."""
 for name,rows,d1904 in _sheets(blob):
  if not rows:continue
  headers=rows[0]
  def col(label,occurrence=0):
   found=[c for c,v in headers.items() if v.strip().casefold()==label.casefold()]
   return found[occurrence] if len(found)>occurrence else None
  if name.casefold()=='subscription details-line level':
   if not col('Subscription ID') or not col('Item Name'):raise ValueError('Cisco-filen mangler Subscription ID eller Item Name')
   def get(v,label):return v.get(col(label),'') if col(label) else ''
   items={};lines=[];n=0
   for index,v in enumerate(rows[1:],2):
    sid=get(v,'Subscription ID');item=get(v,'Item Name')
    if not sid:continue
    n+=1
    if sid not in items:
     items[sid]={'sub_id':sid,'customer':get(v,'End Customer'),'offer':get(v,'Offer Name'),'agent':'','status':'','notice':'','renewal':get(v,'Renewal Date'),'end':get(v,'End Date'),'start':get(v,'Start Date'),'currency':get(v,'Currency'),'monthly':get(v,'Monthly Charge'),'po':get(v,'Purchase Order Number'),'cisco_status':get(v,'Status'),'auto_renew_term':get(v,'Auto Renewal Term')}
    else:
     for field,label in [('start','Start Date'),('end','End Date')]:
      if not items[sid][field] and get(v,label):items[sid][field]=get(v,label)
    if item:
     lines.append({'sub_id':sid,'line_key':str(index),'item':item,'major_minor':get(v,'Major/Minor'),'quantity':get(v,'Quantity'),'description':get(v,'Suite Name') or get(v,'TF Groups'),'renewal':get(v,'Renewal Date'),'end':get(v,'End Date'),'unit_net_price':get(v,'Unit Net Price'),'unit_list_price':get(v,'Unit List Price'),'line_monthly':get(v,'Monthly Charge'),'line_currency':get(v,'Currency')})
   if not items:raise ValueError('Ingen subscriptions fundet')
   return {'source':'Cisco Line Level','items':list(items.values()),'lines':lines,'date1904':d1904,'rows':n}
  if name.casefold()=='subscription details-header':
   if not col('Subscription ID'):raise ValueError('Mangler Subscription ID')
   items={};n=0
   for v in rows[1:]:
    def get(label,occ=0):return v.get(col(label,occ),'') if col(label,occ) else ''
    sid=get('Subscription ID')
    if not sid:continue
    n+=1
    x={k:get(label) for k,label in FIELDS.items()};x['cisco_status']=get('Status',1) or get('Subscription Status');x['sub_id']=sid;x['auto_renew_term']=get('Auto Renewal Term')
    items[sid]=x
   if not items:raise ValueError('Ingen subscriptions fundet')
   return {'source':'Atea Header','items':list(items.values()),'lines':None,'date1904':d1904,'rows':n}
 raise ValueError('Ukendt Subscription Excel-format. Forventet fane: Subscription Details-Line Level (Cisco) eller Subscription Details-Header (Atea).')

def _roll_period(c,sid):
 """v1.23.0: viser importen en ny periode (Renewal Date mere end 30 dage efter den periode, status/notice blev sat for),
 flyttes status og notice til historikken, og subscriptionen er åben igen. Ansvarlig (agent) følger med – den hører
 ikke til en periode. Cisco-livscyklus (Cancelled/Expired) sættes bagefter som hidtil. Returnerer 1, hvis der skiftede."""
 r=c.execute('SELECT renewal,end,status_period,status,notice,customer,agent,offer FROM sub_rows WHERE sub_id=?',(sid,)).fetchone()
 if not r:return 0
 newp=period_of(r[0],r[1]);oldp=r[2] or ''
 if not oldp:
  if newp:c.execute('UPDATE sub_rows SET status_period=? WHERE sub_id=?',(newp,sid))
  return 0
 if not periods.is_new(oldp,newp):return 0
 ed=c.execute('SELECT status,notice FROM sub_edits WHERE sub_id=?',(sid,)).fetchone()
 src='program' if ed and (ed[0] is not None or ed[1] is not None) else 'ark'
 st=(r[3] or '').strip()
 periods.archive(c,'sub',sid,oldp,'' if st in ('Cancelled','Expired') else st,r[4],src,owner=r[6],category='subscription',customer=r[5],meta={'product':r[7] or ''})
 c.execute("UPDATE sub_rows SET status='',notice='',status_period=? WHERE sub_id=?",(newp,sid))
 c.execute('UPDATE sub_edits SET status=NULL,notice=NULL WHERE sub_id=?',(sid,))
 return 1

def save(db,filename,parsed):
 items=parsed['items'];lines=parsed['lines'];source=parsed['source']
 rolled=0;stale=0
 keys=['sub_id','customer','offer','agent','renewal','end','start','currency','monthly','po','cisco_status','last_seen','source_type','agent_source','auto_renew_term','change_deadline']
 stamp=datetime.datetime.now().isoformat(timespec='seconds')
 with sqlite3.connect(db) as c:
  for x in items:
   sid=x['sub_id'];existing=c.execute('SELECT sub_id,status,cisco_status,agent,agent_source FROM sub_rows WHERE sub_id=?',(sid,)).fetchone()
   old_sheet=False   # v1.23.0: rækken er fra teamets ark og fra en tidligere periode end den nuværende
   vals=[(stamp if k=='last_seen' else source if k=='source_type' else ('atea' if source=='Atea Header' and x.get('agent') else '') if k=='agent_source' else x.get(k,'')) for k in keys]
   if existing:
    updates=[k for k in keys if k not in ('sub_id','agent','agent_source')]
    # Cisco may never assign Atea service agents; Atea workbook may fill/update non-manual agents.
    updatevals=[vals[keys.index(k)] for k in updates]
    # v1.23.0 (gennemgang af PR #16): en række i teamets ark fra en TIDLIGERE periode end den nuværende må ikke flytte
    # subscriptionens datoer (eller andre felter) tilbage – ellers kommer den åbne nye periode til at stå på den gamle
    # dato, hvor den gamle booking også tæller i Min uge. Arkets status/notice gemmes kun i historikken (længere nede).
    if source=='Atea Header':
     cur_p=(c.execute('SELECT status_period FROM sub_rows WHERE sub_id=?',(sid,)).fetchone() or [''])[0] or ''
     old_sheet=bool(cur_p and periods.is_new(period_of(x.get('renewal'),x.get('end')),cur_p))
    # Missing fields in one export must not blank values learned from the other source.
    if not old_sheet:
     c.execute('UPDATE sub_rows SET '+','.join(k+"=COALESCE(NULLIF(?,''),"+k+")" for k in updates)+' WHERE sub_id=?',updatevals+[sid])
    rolled+=_roll_period(c,sid)
    manual=c.execute('SELECT agent FROM sub_edits WHERE sub_id=?',(sid,)).fetchone()
    if old_sheet:
     pass   # v1.23.0: en række fra en tidligere periode ændrer heller ikke ansvarlig (den kan være skiftet siden)
    elif source=='Atea Header' and not (manual and manual[0] is not None):
     # Blank Atea assignments mean unassigned, including when Cisco supplied a legacy agent.
     c.execute('UPDATE sub_rows SET agent=?,agent_source=? WHERE sub_id=?',(x.get('agent',''),'atea' if x.get('agent') else '',sid))
    elif source=='Cisco Line Level' and not (manual and manual[0] is not None) and existing[4] not in ('atea','manual') and existing[3]:
     # Remove legacy Cisco-sourced agents, but never touch confirmed Atea/manual assignments.
     c.execute("UPDATE sub_rows SET agent='',agent_source='' WHERE sub_id=?",(sid,))
    if source=='Atea Header':
     # v1.10.0: the internal sheet also updates status/notes when the subscription already exists
     # (e.g. Workbench imported first). Fields edited manually in the tool (sub_edits) still win.
     ed=c.execute('SELECT status,notice FROM sub_edits WHERE sub_id=?',(sid,)).fetchone()
     # v1.23.0: arkets status/notice gælder kun, hvis arkets række ikke er fra en tidligere periode end den nuværende.
     # Ellers gemmes arkets værdier i historikken for den gamle periode og "genopliver" ikke den gamle booking.
     sheet_p=period_of(x.get('renewal'),x.get('end'));cur_p=(c.execute('SELECT status_period FROM sub_rows WHERE sub_id=?',(sid,)).fetchone() or [''])[0] or ''
     if cur_p and periods.is_new(sheet_p,cur_p):
      st=str(x.get('status') or '').strip()
      stale+=periods.archive(c,'sub',sid,sheet_p,'' if st in ('Cancelled','Expired') else st,x.get('notice',''),'ark',owner=x.get('agent',''),
                             category='subscription',customer=x.get('customer',''),meta={'product':x.get('offer') or ''})
     else:
      for i,f in enumerate(('status','notice')):
       if not (ed and ed[i] is not None):c.execute(f'UPDATE sub_rows SET {f}=? WHERE sub_id=?',(x.get(f,''),sid))
   else:
    c.execute('INSERT INTO sub_rows ('+','.join(keys)+') VALUES ('+','.join('?' for _ in keys)+')',vals)
    c.execute('UPDATE sub_rows SET status_period=? WHERE sub_id=?',(period_of(x.get('renewal'),x.get('end')),sid))
   # Keep locally edited status/notes; imported legacy fields are only initial defaults.
   edit=c.execute('SELECT status,notice,agent FROM sub_edits WHERE sub_id=?',(sid,)).fetchone()
   if edit:
    c.execute('UPDATE sub_rows SET status=COALESCE(?,status),notice=COALESCE(?,notice),agent=COALESCE(?,agent) WHERE sub_id=?',(*edit,sid))
    if edit[2] is not None:c.execute("UPDATE sub_rows SET agent_source='manual' WHERE sub_id=?",(sid,))
   elif not existing:
    c.execute('UPDATE sub_rows SET status=?,notice=? WHERE sub_id=?',(x.get('status',''),x.get('notice',''),sid))
   # Cisco lifecycle status is authoritative for Cancelled/Expired; never change agent or notes.
   # v1.23.0 (gennemgang af PR #16): en række fra en tidligere periode i teamets ark må ikke sætte eller fjerne
   # Cancelled/Expired på den nuværende periode – dens status står kun i historikken.
   if old_sheet:continue
   cs=_cisco_state(x.get('cisco_status'))
   lifecycle={'CANCELLED':'Cancelled','CANCELED':'Cancelled','EXPIRED':'Expired'}.get(cs)
   # v1.22.0 (ejerens beslutning 21-10-2026): Cisco EXPIRED må ikke overskrive "Booket", som teamet har sat (i programmet
   # eller i teamets ark). Ciscos status står fortsat i cisco_status. CANCELLED overskriver stadig.
   cur=(c.execute('SELECT status FROM sub_rows WHERE sub_id=?',(sid,)).fetchone() or [''])[0] or ''
   if lifecycle=='Expired' and cur.strip().casefold()=='booket':pass
   elif lifecycle:
    c.execute('UPDATE sub_rows SET status=? WHERE sub_id=?',(lifecycle,sid))
   elif existing and existing[1] in ('Cancelled','Expired') and cs:
    # Clear only the old Cisco-derived lifecycle status when Cisco reactivates.
    # v1.10.5: when the internal sheet reactivates a subscription, its own status is used (manual edits still win).
    c.execute("UPDATE sub_rows SET status=COALESCE((SELECT status FROM sub_edits WHERE sub_id=?),?) WHERE sub_id=?",(sid,x.get('status','') if source=='Atea Header' else '',sid))
  if lines is not None:
   # Replace line details only for subscriptions included in this export.
   c.executemany('DELETE FROM sub_lines WHERE sub_id=?',[(x['sub_id'],) for x in items])
   # Stable per-subscription duplicate SKU counter rather than sheet row index.
   seen={};payload=[]
   for x in lines:
    base=(x['sub_id'],x['item'],x['major_minor']);seen[base]=seen.get(base,0)+1
    payload.append((x['sub_id'],x['item']+'|'+x['major_minor']+'|'+str(seen[base]),x['item'],x['major_minor'],x['quantity'],x['description'],x['renewal'],x['end'],x.get('unit_net_price',''),x.get('unit_list_price',''),x.get('line_monthly',''),x.get('line_currency','')))
   c.executemany('INSERT INTO sub_lines(sub_id,line_key,item,major_minor,quantity,description,renewal,end,unit_net_price,unit_list_price,line_monthly,line_currency) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)',payload)
  import_id=c.execute('INSERT INTO sub_imports(filename,imported,count,source) VALUES(?,?,?,?)',(filename,stamp,len(items),source)).lastrowid   # #256: kvitteringen hører til netop denne import
  if source=='Atea Header':
   # v1.19.0: keep the team's own sheet exactly as uploaded (kilde-visningen "Subscriptions-ark").
   c.execute('CREATE TABLE IF NOT EXISTS sub_sheet_rows (sub_id TEXT,customer TEXT,offer TEXT,agent TEXT,status TEXT,notice TEXT,renewal TEXT,end TEXT,start TEXT,monthly TEXT,currency TEXT,po TEXT,filename TEXT,imported TEXT)')
   c.execute('DELETE FROM sub_sheet_rows')
   c.executemany('INSERT INTO sub_sheet_rows VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)',[(x.get('sub_id',''),x.get('customer',''),x.get('offer',''),x.get('agent',''),x.get('status',''),x.get('notice',''),x.get('renewal',''),x.get('end',''),x.get('start',''),x.get('monthly',''),x.get('currency',''),x.get('po',''),filename,stamp) for x in items])
 return {'count':len(items),'line_count':len(lines) if lines is not None else None,'source':source,'new_period':rolled,'old_period_values':stale,'import_id':import_id}

def details(db,sid):
 with sqlite3.connect(db) as c:
  c.row_factory=sqlite3.Row
  return [dict(r) for r in c.execute("SELECT item,major_minor,quantity,description,renewal,end,unit_net_price,unit_list_price,line_monthly,line_currency FROM sub_lines WHERE sub_id=? ORDER BY CASE WHEN major_minor='Major' THEN 0 ELSE 1 END,item",(sid,))]

def edit(db,sid,field,value):
 if field not in ('status','notice','agent'):raise ValueError('Ugyldigt felt')
 if field=='status' and value not in STATES and value!='':raise ValueError('Ukendt status')
 if len(value)>3000:raise ValueError('Teksten er for lang')
 if field=='agent' and len(value)>120:raise ValueError('Agentnavnet er for langt')
 with sqlite3.connect(db) as c:
  if not c.execute('SELECT 1 FROM sub_rows WHERE sub_id=?',(sid,)).fetchone():raise ValueError('Subscription ikke fundet')
  o=c.execute('SELECT COALESCE('+field+",''),customer,renewal,end FROM sub_rows WHERE sub_id=?",(sid,)).fetchone()
  c.execute('UPDATE sub_rows SET '+field+'=? WHERE sub_id=?',(value,sid))
  if (o[0] or '')!=value:   # v1.30.0: aktivitetslog i samme transaktion
   activity.log(c,'sub_'+field,'subscription',sid,field=field,old=o[0] or '',new=value,period=period_of(o[2],o[3]),customer=o[1] or '')
  if field in ('status','notice'):   # v1.23.0: værdien hører til den nuværende periode
   rn=c.execute('SELECT renewal,end FROM sub_rows WHERE sub_id=?',(sid,)).fetchone()
   c.execute("UPDATE sub_rows SET status_period=COALESCE(NULLIF(status_period,''),?) WHERE sub_id=?",(period_of(rn[0],rn[1]),sid))
  c.execute('INSERT OR IGNORE INTO sub_edits(sub_id) VALUES(?)',(sid,))
  c.execute('UPDATE sub_edits SET '+field+'=? WHERE sub_id=?',(value,sid))
  if field=='agent':c.execute("UPDATE sub_rows SET agent_source='manual' WHERE sub_id=?",(sid,))
def period_of(renewal,end):
 """v1.23.0: perioden for én subscription = Renewal Date, ellers End Date ('YYYY-MM-DD' eller '')."""
 return iso_date(renewal or '') or iso_date(end or '')
def _iso_text(s):
 for fmt in ('%d %b %Y','%Y-%m-%d','%d-%m-%Y'):
  try:return datetime.datetime.strptime(s,fmt).date().isoformat()
  except ValueError:pass
 return ''
def iso_date(s):
 """Tekstdato -> 'YYYY-MM-DD'. #161: også et Excel-serietal (1970–2100), så sortering, filtre og perioder læser det som dato."""
 return _iso_text(s) or excel_serial(s,lo=SERIAL_LO,hi=SERIAL_HI)
def _auto_renew_label(v):
 n=str(v if v is not None else '').strip()
 if not n:return ''
 if n=='0':return 'Nej'
 if re.fullmatch(r'\d+(?:\.0+)?',n):return str(int(float(n)))+' mdr.'
 return n
CF_GET={'customer':lambda x:x.get('customer'),'sub_id':lambda x:x.get('sub_id'),'offer':lambda x:x.get('offer'),'agent':lambda x:x.get('agent'),'renewal':lambda x:iso_date(x.get('renewal')) or str(x.get('renewal') or ''),'end':lambda x:iso_date(x.get('end')) or str(x.get('end') or ''),'auto_renew':lambda x:_auto_renew_label(x.get('auto_renew_term')),'monthly':lambda x:x.get('monthly'),'currency':lambda x:x.get('currency'),'status':lambda x:x.get('status'),'notice':lambda x:x.get('notice'),'po':lambda x:x.get('po')}
CF_NUMERIC={'monthly'}
# #161: kolonnerne i Subscriptions' kolonnevalg (nøglerne i index.html). Kun disse kan gemmes på en profil.
VIEW_COLS=('sel','customer','sub_id','offer','agent','status','notice','renewal','end','monthly','currency','po','auto_renew','deadline','sources','debitor')   # #295 A2: Debitor (kan vælges til)
# #165: kolonnerne i Subscriptions-arkets kolonnevalg (data-sort i index.html). Kun disse kan gemmes på en profil.
SHEET_COLS=('customer','sub_id','offer','agent','status','notice','renewal','end','monthly','currency','po')
WINDOWS=('all','counts','fyrr','pyrr','pyrr_done','later','history','nodate')
WINDOW_LABELS={'fyrr':'Næste 12 mdr.','pyrr':'Udløbet seneste 12 mdr., ikke booket','pyrr_done':'Udløbet seneste 12 mdr., booket/fravalgt',
               'later':'Senere end 12 mdr.','history':'Historik (ældre end 12 mdr.)','nodate':'Uden dato'}

def window_of(d,group):
 """Tidsvindue for én subscription (d = Renewal Date, ellers End Date, som 'YYYY-MM-DD')."""
 import recon
 if not d:return 'nodate'
 today=datetime.date.today()
 lo,hi=recon.add_months(today,-12).isoformat(),recon.add_months(today,12).isoformat()
 if d>hi:return 'later'
 if d<lo:return 'history'
 if d>=today.isoformat():return 'fyrr'
 return 'pyrr_done' if group in ('booked','declined','cancelled','expired') else 'pyrr'

GRACE_DAYS=30
EXPIRED_REASON='Udløbet uden booking'   # v1.24.0: årsag, når en udløbet subscription tæller under Fravalgt

def grace_left(x,today=None):
 """v1.22.0 (ejerens beslutning 21-10-2026): en udløbet subscription kan bookes i 30 dage efter udløb (End Date).
 Returnerer antal dage tilbage (0–30) i den periode, ellers None."""
 if lifecycle(x)!='expired':return None
 end=iso_date(x.get('end') or '') or str(x.get('end') or '')[:10]
 try:days=((today or datetime.date.today())-datetime.date.fromisoformat(end)).days
 except ValueError:return None
 return GRACE_DAYS-days if 0<=days<=GRACE_DAYS else None

def lifecycle(x):
 """'cancelled' / 'expired' ud fra intern status ELLER Ciscos status (Cisco er autoritativ for livscyklus, jf. import),
 ellers None. Bruges ens i Subscriptions-overblikket, tidsvinduerne og Min uge."""
 st=(x.get('status') or '').strip().casefold();cs=_cisco_state(x.get('cisco_status'))
 if st=='cancelled' or cs in ('CANCELLED','CANCELED'):return 'cancelled'
 if st=='expired' or cs=='EXPIRED':return 'expired'
 return None

def period_cat(x):
 """v1.39.6 (#153): (kategori, årsag) for én subscriptions nuværende fornyelse – den regel, Min uge har brugt siden v1.24.0,
 nu ét sted til Min side, Subscriptions' målinger og periodeopslaget. Opsagt (Cancelled) -> (None, '') = indgår ikke i
 grundlaget. Booket forbliver Booket – også efter 30-dages-fristen. Udløbet over 30 dage uden booking = Fravalgt med årsag."""
 st=(x.get('status') or '').strip().casefold();lc=lifecycle(x)
 if lc=='cancelled':return None,''
 if st=='booket':return 'booked',''
 if st=='fravalgt':return 'declined',''
 if lc=='expired' and grace_left(x) is None:return 'declined',EXPIRED_REASON
 return ('in_progress' if st=='i gang' else 'none'),''

# v1.39.6 (#153, PR B): klik på et periodekort viser aftalerne i kortets kategorier (samme regel som tallet: period_cat)
PERIOD_CARDS={'p_booked':('booked',),'p_done':('booked','declined'),'p_declined':('declined',),'p_missing':('none','in_progress')}
# Review AFL-157-2: statusfilterets øvrige valg som kategorier for tidligere perioder (Opsagt/Udløbet/Kræver handling: ingen)
CARD_CATS={'booked':('booked',),'declined':('declined',),'in_progress':('in_progress',),'unhandled':('none',),'cancelled':(),'expired':(),'focus':()}

def current_periods(db):
 """v1.39.6 (#153, review AFL-156-2): {subscription-ID: [nuværende periode]} for ALLE aftaler – også opsagte og udløbne.
 Bruges af Min uge (work_lines) og periodeopslaget, så en tidligere periode aldrig tælles oven i samme fornyelse."""
 out={}
 with sqlite3.connect(db) as c:
  for sid,rn,en in c.execute('SELECT sub_id,renewal,end FROM sub_rows'):
   p=period_of(rn,en)
   if sid and p:out.setdefault(sid,[]).append(p)
 return out

def work_lines(db,today=None):
 """v1.22.0: subscriptions i tidsvinduet til Min uge (prognose, kvartaler, konkurrence) – tælles som antal (intet beløb,
 fordi månedsprisen er i forskellige valutaer). Opsagte (Cancelled) tæller aldrig; udløbne (Expired) tæller som tabt."""
 out=[]
 for x in search(db,{'window':'counts','show_inactive':'1','show_declined':'1'},_raw=True)+search(db,{'window':'pyrr_done','show_inactive':'1','show_declined':'1'},_raw=True):
  cat,reason=period_cat(x)
  if cat is None:continue   # opsagte tæller aldrig
  try:d=datetime.date.fromisoformat(x['renewal_iso'])
  except (ValueError,TypeError):continue
  state={'booked':'booked','declined':'lost'}.get(cat,'open')
  out.append({'customer':x.get('customer') or '(ukendt kunde)','owner':x.get('agent') or '','date':d,'state':state,'status':x.get('status') or '','cat':cat,'reason':reason,
              'value':0.0,'kind':'subscription','sub_id':x.get('sub_id'),'gu_name':'','gu':'','customer_id':'','instance':'','serial':'','product':x.get('offer') or ''})
 # v1.23.0: en tidligere periode, der blev booket (eller fravalgt), tæller fortsat på sin egen dato – også når Cisco har
 # forlænget subscriptionen, og den nuværende periode er åben igen.
 # v1.39.6 (#153): men aldrig to gange – er aftalens nuværende periode samme fornyelse, gælder den nuværende.
 import recon
 today=today or datetime.date.today()
 # Review AFL-156-2: opslaget bygges af ALLE aftalers nuværende periode (også opsagte) – samme som periodeopslaget – og
 # historikposter med kun en rettet dato er samme fornyelse (periods.collapse).
 cur=current_periods(db)
 with sqlite3.connect(db) as c:
  lo,hi=recon.add_months(today,-12).isoformat(),recon.add_months(today,12).isoformat()
  # Review AFL-156-4: hele historikken samles først (kæder kan række ud over ±12 mdr.), derefter afgrænses til vinduet.
  for h in periods.collapse(periods.history_lines(c,'sub',periods.ALL_FROM,periods.ALL_TO,{'Booket'},{'Fravalgt'}),cur):
   if not lo<=h['date'].isoformat()<=hi:continue
   out.append({'customer':h['customer'],'owner':h['owner'],'date':h['date'],'state':h['state'],'status':h['status'],'cat':{'booked':'booked','lost':'declined'}[h['state']],'value':0.0,'kind':'subscription',
               'sub_id':h['key'],'gu_name':'','gu':'','customer_id':'','instance':'','serial':'','product':h['meta'].get('product',''),'period':'tidligere'})
 return out

def column_values(db,args):
 col=str(args.get('col',''))
 if col not in CF_GET:raise ValueError('Ukendt kolonne')
 rows=search(db,args,_skip=col,_raw=True)
 return colfilter.py_values((CF_GET[col](x) for x in rows),str(args.get('search','')).strip()[:200])
def last_import(db):
 """#256: den seneste Subscriptions-import (teamets ark, Cisco-fil eller CCW-R) til overblikkets overskrift. None = ingen import."""
 try:
  with sqlite3.connect(db) as c:
   r=c.execute('SELECT id,filename,imported,count,source FROM sub_imports ORDER BY id DESC LIMIT 1').fetchone()
 except sqlite3.OperationalError:
  return None
 return {'id':r[0],'filename':r[1] or '','imported':r[2] or '','count':r[3] or 0,'source':r[4] or ''} if r else None

def search(db,args,_skip=None,_raw=False):
 with sqlite3.connect(db) as c:
  c.row_factory=sqlite3.Row
  rows=[dict(x) for x in c.execute('SELECT * FROM sub_rows')]
  # Display and filter with canonical Atea employee names; keep original imported values in DB.
  mapping={}
  try:
   for emp in c.execute('SELECT display_name,initials,aliases FROM employees WHERE active=1'):
    try:alias=json.loads(emp['aliases'] or '[]')
    except (ValueError,TypeError):alias=[]
    for name in [emp['display_name'],emp['initials'],*alias]:
     if name and name.strip():mapping[name.strip().casefold()]=emp['display_name']
  except sqlite3.OperationalError:pass
  for row in rows:
   raw=(row.get('agent') or '').strip()
   row['agent']=mapping.get(raw.casefold(),raw)
  # v1.39.4 (#146 Del B): hvilke kilder har aftalen? Cisco = seneste CCW-R-eksport (Subscriptions), arket = teamets
  # seneste ark. Kun aflæsning på subscription-ID – ingen navnekobling og intet gemmes.
  try:in_cisco={r[0].strip() for r in c.execute("SELECT DISTINCT contract_id FROM ccwr_lines WHERE category='subscription' AND in_latest=1 AND contract_id<>''")}
  except sqlite3.OperationalError:in_cisco=set()
  try:in_sheet={str(r[0] or '').strip() for r in c.execute('SELECT sub_id FROM sub_sheet_rows')}
  except sqlite3.OperationalError:in_sheet=set()

 q=args.get('q','').casefold().strip()
 owner=args.get('agent','')
 from_date=args.get('from','')
 to_date=args.get('to','')
 # v1.39.6 (#153): ét eller flere Cisco-kvartaler (efter Renewal Date, ellers End Date) – samme vindue som periodens målinger
 import period_status
 qranges=period_status.ranges({'quarters':args.get('quarters')}) if str(args.get('quarters','')).strip() else None
 card=args.get('card','')
 # #178: klik fra Min sides "Kunder at tage fat i · Subscriptions" – præcis kunde (samme navn som kassen) og de valgte
 # fælles kategorier (period_cat: none/in_progress). Kun afgrænsning af listen; ingen regel eller status ændres.
 customer=str(args.get('customer','')).strip()[:200]
 go_cats={x for x in str(args.get('cats','')).split(',') if x in ('none','in_progress','booked','declined')}
 show_declined=args.get('show_declined','')=='1'
 show_inactive=args.get('show_inactive','')=='1'
 if card not in ('','total','booked','in_progress','declined','unhandled','cancelled','expired','focus')+tuple(PERIOD_CARDS):
  card=''
 # v1.39.4 (#146 Del B): fanen "Mine aftaler" (scope=me) = aftaler, hvor profilen er ansvarlig. Navnet sættes af serveren
 # (profilen), aldrig af browseren; samme navneopslag (navn, initialer, aliaser) som ansvarlig-kolonnen. Uden profil: ingen.
 mine=None
 if str(args.get('scope',''))=='me':
  me=str(args.get('me','') or '').strip()
  mine=mapping.get(me.casefold(),me) if me else ''
 source=str(args.get('source',''))
 if source not in ('','cisco','sheet','both'):source=''
 # v1.22.0: samme tidsvindue som Fornyelsesoverblikket, efter Renewal Date (mangler den: End Date).
 # 'all' (standard for andre moduler) = ingen begrænsning; Subscriptions-overblikket sender 'counts'.
 window=str(args.get('window','all'))
 if window not in WINDOWS:window='all'
 today=datetime.date.today().isoformat()
 nexp=str(args.get('nexp',''))=='1'
 cutoff=(datetime.date.today()+datetime.timedelta(days=30)).isoformat()
 agents=sorted({x['agent'] for x in rows if x['agent']})
 def status_group(x):
  st=(x.get('status') or '').strip().casefold()
  lc=lifecycle(x)
  # v1.22.0: opsagt (CANCELLED) gælder altid. Booket går forud for udløbet (EXPIRED) – samme regel som i Min uge.
  if lc=='cancelled':return 'cancelled'
  if st=='booket':return 'booked'
  if lc:return lc
  if st=='fravalgt':return 'declined'
  if st=='i gang':return 'in_progress'
  return 'unhandled'
 def due(x):
  d=x['renewal_iso']
  if status_group(x)=='expired':   # inden for 30 dage efter udløb kan den stadig bookes -> kræver handling
   st=(x.get('status') or '').strip().casefold()
   return grace_left(x) is not None and st not in ('booket','fravalgt')
  return status_group(x) not in ('booked','declined','cancelled','expired') and bool(d) and d<=cutoff
 # Visibility is based ONLY on Cisco lifecycle status, never an old renewal/end date.
 # ACTIVE/OVERDUE subscriptions remain visible even years after their dates.
 # All cards count the SAME base population: agent, search and selected date range.
 cf=colfilter.parse(args.get('cf',''),CF_GET)
 cf={k:v for k,v in cf.items() if k!=_skip}
 only=args.get('_subs')  # v1.15.0: koncern/selskab (set by the server, never from the URL)
 if isinstance(only,set):rows=[x for x in rows if x.get('sub_id') in only]
 base=[];pool=[]
 for x in rows:
  if cf and not all(colfilter.match(CF_GET[k](x),f) for k,f in cf.items()):continue
  if owner=='__unassigned__' and (x.get('agent') or '').strip():continue
  elif owner and owner!='__unassigned__' and x['agent']!=owner:continue
  if mine is not None and not q and (not mine or x['agent']!=mine):continue   # som Del A: en søgning gælder alle aftaler uanset fane
  if q and not any(q in str(x.get(k,'')).casefold() for k in ('customer','offer','sub_id','notice','po')):continue
  if customer and (x.get('customer') or '(ukendt kunde)')!=customer:continue
  sid0=str(x.get('sub_id') or '').strip();x['in_cisco']=sid0 in in_cisco;x['in_sheet']=sid0 in in_sheet
  if source=='cisco' and not (x['in_cisco'] and not x['in_sheet']):continue
  if source=='sheet' and not (x['in_sheet'] and not x['in_cisco']):continue
  if source=='both' and not (x['in_cisco'] and x['in_sheet']):continue
  x['renewal_iso']=iso_date(x['renewal']) or iso_date(x['end'])
  end_iso=iso_date(x.get('end',''));x['end_iso']=end_iso
  x['overdue_days']=max(0,(datetime.date.today()-datetime.date.fromisoformat(end_iso)).days) if end_iso else 0
  x['overdue_level']='red' if x['overdue_days']>30 else 'yellow' if x['overdue_days']>0 else ''
  d=x['renewal_iso']
  if from_date and (not d or d<from_date):continue
  if to_date and (not d or d>to_date):continue
  if qranges is not None and not period_status.inside(qranges,d):continue
  if nexp and d and d<today:continue   # #244: "Medtag udløbne" slået fra – fornyelse i dag eller senere + aftaler uden dato
  x['grace_left']=grace_left(x)
  # v1.24.0 (ejerens beslutning): udløbet over 30 dage uden booking står under Fravalgt – årsagen skal fremgå tydeligt
  x['cat_reason']=EXPIRED_REASON if (lifecycle(x)=='expired' and x['grace_left'] is None and (x.get('status') or '').strip().casefold() not in ('booket','fravalgt')) else ''
  # udløbne vises kun med "Vis EXPIRED / CANCELLED" – undtagen de første 30 dage, hvor de stadig kan bookes
  if not show_inactive and _cisco_state(x.get('cisco_status')) in ('EXPIRED','CANCELLED','CANCELED') and x['grace_left'] is None:continue
  st0=(x.get('status') or '').strip().casefold()
  x['window']=window_of(d,('open' if st0 not in ('booket','fravalgt') else status_group(x)) if x['grace_left'] is not None else status_group(x))
  dl=x.get('change_deadline') or ''
  x['deadline_days']=(datetime.date.fromisoformat(dl)-datetime.date.today()).days if len(dl)==10 else None
  pool.append(x)
 wcounts={k:sum(x['window']==k for x in pool) for k in ('fyrr','pyrr','pyrr_done','later','history','nodate')}
 wcounts['counts']=wcounts['fyrr']+wcounts['pyrr'];wcounts['all']=len(pool)
 # #82 (v1.35.2): en søgning i standardvinduet finder subscriptions i ALLE tidsvinduer – samme regel som Fornyelsesoverblikket
 # (renewal.py: "search finds hidden lines too"). Et bevidst valgt vindue respekteres. Tal og statuskort følger søgningen.
 search_all=bool(q) and window=='counts'
 for x in pool:
  if search_all or window=='all' or x['window']==window or (window=='counts' and x['window'] in ('fyrr','pyrr')):base.append(x)
 if go_cats:base=[x for x in base if period_cat(x)[0] in go_cats]   # #178: gælder kort, tal og liste ens
 for x in base:x['group']=status_group(x)   # v1.39.4: statuskategori pr. aftale (samme regel som kortene)
 stats={'total':len(base),'booked':sum(status_group(x)=='booked' for x in base),'declined':sum(status_group(x)=='declined' for x in base),'in_progress':sum(status_group(x)=='in_progress' for x in base),'unhandled':sum(status_group(x)=='unhandled' for x in base),'cancelled':sum(status_group(x)=='cancelled' for x in base),'expired':sum(status_group(x)=='expired' for x in base)}
 # v1.39.4 (#146 Del B): "Aftaler i visningen" = præcis de aftaler, listen viser uden statusfilter (alle kategorier, også
 # Fravalgt – undtagen når fravalgte bevidst er skjult). Kort og liste bruger altid samme søgeresultat.
 stats['view_total']=stats['total']-(0 if show_declined else stats['declined'])
 # v1.39.6 (#153): fælles målinger (statuses.measure) – én pr. aftale; opsagte indgår ikke, udløbet over 30 dage uden booking
 # er Fravalgt (period_cat). "Vis fravalgte" ændrer ikke grundlaget.
 measure=statuses.measure(cat for cat in (period_cat(x)[0] for x in base) if cat is not None)
 focus_due=[x for x in base if due(x)]
 focus_expired=sum(x['renewal_iso']<today for x in focus_due)
 if card=='focus':filtered=focus_due
 elif card in PERIOD_CARDS:filtered=[x for x in base if period_cat(x)[0] in PERIOD_CARDS[card]]   # v1.39.6 (PR B): periodekortene
 elif card and card!='total':filtered=[x for x in base if status_group(x)==card]
 else:filtered=base if show_declined else [x for x in base if status_group(x)!='declined']
 if _raw:return filtered
 filtered.sort(key=lambda x:(x['renewal_iso'] or '9999-99-99',x['customer'],x['sub_id']))
 sort=str(args.get('sort',''))
 if sort in CF_GET:
  desc=str(args.get('dir',''))=='desc'
  def skey(x):
   v=str(CF_GET[sort](x) or '').strip()
   if sort in CF_NUMERIC:
    n=colfilter.num(v);return (n if n is not None else 0,)
   return (v.casefold(),)
  filled=[x for x in filtered if str(CF_GET[sort](x) or '').strip()]
  empty=[x for x in filtered if not str(CF_GET[sort](x) or '').strip()]
  filtered=sorted(filled,key=skey,reverse=desc)+empty
 try:offset=max(0,int(args.get('offset','0')))
 except ValueError:offset=0
 page=filtered[offset:offset+colfilter.page_limit(args,50)]   # #222 del 2: Linjer pr. side
 # v1.23.0: tidligere perioders status og notice (historik) for de viste subscriptions
 with sqlite3.connect(db) as c:prev=periods.lookup(c,'sub',[x['sub_id'] for x in page])
 page=[dict(x,prev=prev.get(x['sub_id'],[])) for x in page]
 period=None
 ok=None   # periodens grundlag følger fanen "Mine aftaler"/ansvarlig og serverens kundeafgrænsning
 if mine is not None:ok=lambda a:bool(mine) and a==mine
 elif owner=='__unassigned__':ok=lambda a:not (a or '').strip()
 elif owner:ok=lambda a:a==owner
 only_set=only if isinstance(only,set) else None
 if not q and (qranges or (str(args.get('period',''))=='1' and (from_date or to_date))):   # v1.39.6 (#153): periodestatus for vinduet (nuværende + tidligere perioder)
  rs=qranges or period_status.ranges({'efrom':from_date,'eto':to_date})
  # Review AFL-157-2: tidligere perioder følger det valgte kort/statusfilter (som listen) – målingerne gør ikke
  pcats=PERIOD_CARDS.get(card) or CARD_CATS.get(card)
  period=period_status.window(db,rs,'sub',ok,show_declined=show_declined or card in ('declined','p_declined','p_done'),only=only_set,cats=pcats) if rs else None   # review AFL-156-2: samme kundeafgrænsning
 # v1.39.6 (PR B): antal ved hvert Cisco-kvartal = periodens grundlag (samme tal som kortene) – ét opslag for alle ni kvartaler.
 # Kun når siden beder om det (qcounts=1), så andre kald (fx Min side) ikke betaler for opslaget.
 # #295 A2 (E4, tillæg 3 afsnit 4 D): aftalens debitor (knyttet af teamet) og kundekortet (koncernen) – kun på den viste side
 if page and not _raw:
  try:
   import kundekort
   with sqlite3.connect(db) as c:
    st=kundekort.load(c);kk=kundekort.subs(c,st)
   for x in page:
    k=kk.get(str(x.get('sub_id') or '').strip())
    if not k:continue
    x['debitor']=k['debitor'];x['debitor_name']=st.name(k['debitor']) if k['debitor'] else ''
    x['kk_koncern']=k['koncern'];x['kk_koncern_name']=st.name(k['koncern']) if k['koncern'] else ''
    x['kk_how']=k['how'];x['kk_by']=k.get('by','');x['kk_at']=k.get('at','')
  except Exception:
   pass
 opts=period_status.quarter_options()
 if str(args.get('qcounts',''))=='1':
  qitems=period_status.sub_items(db,[(opts[0]['from'],opts[-1]['to'])],ok,only_set)
  qopts=[dict(o,n=sum(1 for x in qitems if o['from']<=x['period']<=o['to'])) for o in opts]
 else:qopts=opts
 return {'quarter_options':qopts,'declined_hidden':0 if (show_declined or card) else stats['declined'],'period':period,'measure':measure,'rows':page,'total':len(filtered),'agents':agents,'card':card,'focus':card=='focus','focus_total':len(focus_due),'focus_expired_total':focus_expired,'focus_next30_total':len(focus_due)-focus_expired,'focus_expired':sum(x['renewal_iso']<today for x in filtered) if card=='focus' else 0,'focus_next30':sum(today<=x['renewal_iso']<=cutoff for x in filtered) if card=='focus' else 0,'stats':stats,'show_declined':show_declined,'show_inactive':show_inactive,'window':window,'window_counts':wcounts,'search_all':search_all,'scope':'me' if mine is not None else '','me':mine or '','source':source,'last_import':last_import(db)}


# #244: boksen "Uden serviceansvarlig" på Min uge – aftaler uden ansvarlig i Subscriptions-overblikket med alle datoer (window=all),
# alle fire statusser og fravalgte vist. Samme argumenter som kliklisten sender, så tallet altid er listens antal (én pr. aftale:
# sub_rows har subscription-ID som nøgle). Synlighed som overblikket (EXPIRED/CANCELLED efter de 30 dage vises ikke; opsagte tæller
# ikke – period_cat). Ingen egen regel for ansvarlig: tom ansvarlig = filteret "Ikke tildelt" ('__unassigned__').
NOOWNER_ARGS={'agent':'__unassigned__','window':'all','show_declined':'1','cats':'none,in_progress,booked,declined'}

def noowner_counts(db,today=None):
 t=(today or datetime.date.today()).isoformat()
 rows=search(db,dict(NOOWNER_ARGS),_raw=True)
 exp=sum(1 for x in rows if x.get('renewal_iso') and x['renewal_iso']<t)
 return {'with':len(rows),'without':len(rows)-exp,'expired':exp,'nodate':sum(1 for x in rows if not x.get('renewal_iso'))}


def sheet(db,args):
 """v1.19.0: the team's subscription sheet as uploaded (read-only source view)."""
 q=str(args.get('q','')).strip().casefold()[:120]
 try:off=max(0,int(args.get('offset','0') or 0))
 except ValueError:off=0
 cols=['sub_id','customer','offer','agent','status','notice','renewal','end','start','monthly','currency','po']
 with sqlite3.connect(db) as c:
  try:rows=c.execute('SELECT '+','.join(cols)+',filename,imported FROM sub_sheet_rows').fetchall()
  except sqlite3.OperationalError:rows=[]
 meta={'filename':rows[0][-2],'imported':rows[0][-1]} if rows else {}
 data=[dict(zip(cols,r[:len(cols)])) for r in rows]
 for d in data:   # #161: læsbar dato ved siden af arkets egen værdi
  for k in ('renewal','end','start'):d[k+'_iso']=iso_date(str(d.get(k) or ''))
 if q:data=[d for d in data if any(q in str(v or '').casefold() for v in d.values())]
 sort=str(args.get('sort','end'));sort=sort if sort in cols else 'end'
 rev=str(args.get('dir',''))=='desc'
 def key(d):
  v=str(d.get(sort) or '')
  if sort in ('renewal','end','start'):v=iso_date(v) or v
  return (v=='',v.casefold())
 data.sort(key=key,reverse=rev)
 return {'rows':data[off:off+colfilter.page_limit(args,50)],'total':len(data),'offset':off,'meta':meta}   # #222 del 2
