"""Read-only 360-degree customer overview, linked to saved quote lines."""
import sqlite3,json,io,zipfile,re
import blanks   # #252
from xml.sax.saxutils import escape

def _norm(s):return ' '.join(str(s or '').strip().casefold().split())
def _keys(row):
 instance=_norm(row.get('instance'))
 serial=_norm(row.get('serial'))
 return set(([('instance',instance)] if instance else [])+([('serial',serial)] if serial else []))
def overview(db,customer,only_unquoted=False):
 customer=str(customer or '').strip()
 if not customer or len(customer)>160:raise ValueError('Vælg en kunde')
 with sqlite3.connect(db) as c:
  c.row_factory=sqlite3.Row
  aliases=[customer]+[r[0] for r in c.execute('SELECT alias FROM customer_aliases WHERE customer=? COLLATE NOCASE',(customer,))]
  allowed={_norm(a) for a in aliases}
  pmc_rows=[blanks.clean_dict(dict(x),skip=('id',)) for x in c.execute('SELECT id,customer,product,serial,instance,service,expiry,owner,offer,description FROM pmc_rows') if _norm(x['customer']) in allowed]   # #252
  subs=[dict(x) for x in c.execute('SELECT sub_id,customer,offer,agent,status,renewal,end FROM sub_rows') if _norm(x['customer']) in allowed]
  quote_rows=c.execute('SELECT id,name,draft,version,status,lines FROM quotes WHERE COALESCE(deleted,0)=0').fetchall()
  # Quote/customer match is mandatory. A serial number alone cannot connect two customers.
  index={};sub_index={}
  for q in quote_rows:
   if _norm(q['name']) not in allowed:continue
   try:lines=json.loads(q['lines'] or '[]')
   except (TypeError,ValueError):continue
   link={'id':q['id'],'draft':q['draft'],'version':q['version'],'status':q['status'] or 'Kladde'}
   for line in lines:
    if line.get('excluded') is True:continue
    for key in _keys(line):
     if key[0]=='serial' and _norm(line.get('instance')):continue
     index.setdefault(key,{})[q['id']]=link
    sid=_norm(line.get('subscription_id') or line.get('subscription') or line.get('sub_id'))
    if sid:sub_index.setdefault(sid,{})[q['id']]=link
  for row in pmc_rows:
   # Prefer instance ID; only use serial if neither side provides an instance.
   instance=_norm(row.get('instance'));serial=_norm(row.get('serial'))
   found=index.get(('instance',instance),{}) if instance else {}
   if not found and serial:found=index.get(('serial',serial),{})
   row['quotes']=list(found.values());row['quoted']=bool(found)
  for row in subs:
   found=sub_index.get(_norm(row['sub_id']),{})
   row['quotes']=list(found.values());row['quoted']=bool(found)
  stats={'pmc_total':len(pmc_rows),'pmc_quoted':sum(r['quoted'] for r in pmc_rows),'subscriptions_total':len(subs),'subscriptions_quoted':sum(r['quoted'] for r in subs)}
  if only_unquoted:
   pmc_rows=[r for r in pmc_rows if not r['quoted']]
   subs=[r for r in subs if not r['quoted']]
  return {'customer':customer,'aliases':aliases,'pmc':pmc_rows,'subscriptions':subs,'stats':stats,'note':'Subscription markeres kun tilbudt, hvis tilbudslinjen indeholder et matchende Subscription ID. Manglende kobling betyder ikke nødvendigvis, at kunden ikke har fået et tilbud.'}

def excel_export(data,tab):
 import atea_style as A
 rows=data['pmc'] if tab=='pmc' else data['subscriptions']
 if tab=='pmc':
  cols=[('customer','Kunde'),('product','Produkt'),('serial','Serienummer'),('instance','Instansnummer'),('service','Service Level'),('expiry','Udløb'),('quoted','Tilbudt'),('offer','Kilde-tilbudsnummer'),('description','Beskrivelse')]
 else:
  cols=[('customer','Kunde'),('sub_id','Subscription ID'),('offer','Offer Name'),('agent','Ansvarlig'),('status','Status'),('renewal','Renewal Date'),('end','End Date'),('quoted','Tilbudt')]
 matrix=[[name for _,name in cols]]+[[('Ja' if r.get(k) else 'Nej') if k=='quoted' else str(r.get(k,'') or '') for k,_ in cols] for r in rows]
 def col(n):
  s=''
  while n:n,i=divmod(n-1,26);s=chr(65+i)+s
  return s
 xmlrows=[]
 for ri,values in enumerate(matrix,1):
  style=' s="1"' if ri==1 else ''  # v1.14.1: overskriftsrække i Atea-stil
  cells=''.join(f'<c r="{col(ci)}{ri}"{style} t="inlineStr"><is><t>{escape(str(v))}</t></is></c>' for ci,v in enumerate(values,1))
  xmlrows.append(f'<row r="{ri}">{cells}</row>')
 sheet='<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'+A.sheet_view_frozen_header()+A.cols_xml([max(12,min(48,max(len(str(r[i])) for r in matrix)+2)) for i in range(len(cols))])+'<sheetData>'+''.join(xmlrows)+'</sheetData><autoFilter ref="A1:'+col(len(cols))+str(max(1,len(matrix)))+'"/></worksheet>'
 content='<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'+A.STYLES_CONTENT_TYPE+'</Types>'
 rels='<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
 book='<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Kundeoverblik" sheetId="1" r:id="rId1"/></sheets></workbook>'
 bookrels='<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'+A.STYLES_RELATIONSHIP+'</Relationships>'
 out=io.BytesIO()
 with zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as z:
  for name,value in {'[Content_Types].xml':content,'_rels/.rels':rels,'xl/workbook.xml':book,'xl/_rels/workbook.xml.rels':bookrels,'xl/worksheets/sheet1.xml':sheet,'xl/styles.xml':A.STYLES_XML}.items():z.writestr(name,value)
 return out.getvalue()
