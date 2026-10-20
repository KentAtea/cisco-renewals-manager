"""Customer directory. Manual data is isolated from source imports."""
import sqlite3
import unicodedata

def setup(db):
 with sqlite3.connect(db) as c:
  c.execute('CREATE TABLE IF NOT EXISTS customer_cards (name TEXT PRIMARY KEY COLLATE NOCASE, owner TEXT NOT NULL DEFAULT "", notes TEXT NOT NULL DEFAULT "")')
  c.execute('CREATE TABLE IF NOT EXISTS customer_aliases (alias TEXT PRIMARY KEY COLLATE NOCASE, customer TEXT NOT NULL COLLATE NOCASE, source TEXT NOT NULL DEFAULT "manual")')
  c.execute('CREATE TABLE IF NOT EXISTS customer_contacts (id INTEGER PRIMARY KEY, customer TEXT NOT NULL COLLATE NOCASE, name TEXT NOT NULL, email TEXT NOT NULL DEFAULT "", phone TEXT NOT NULL DEFAULT "", role TEXT NOT NULL DEFAULT "", product_area TEXT NOT NULL DEFAULT "", subscription_id TEXT NOT NULL DEFAULT "", notes TEXT NOT NULL DEFAULT "")')

def normalize(name):
 # Transliteration only helps identify candidates; it does not merge legal entities.
 text=str(name or '').strip().casefold().replace('ø','o').replace('æ','ae').replace('å','aa')
 text=''.join(ch for ch in unicodedata.normalize('NFKD',text) if not unicodedata.combining(ch))
 return ' '.join(text.split())

def resolve(db,raw):
 raw=str(raw or '').strip()
 if not raw:return {'customer':'','status':'missing','candidates':[]}
 with sqlite3.connect(db) as c:
  aliases=c.execute('SELECT customer FROM customer_aliases WHERE alias=?',(raw,)).fetchall()
  if len(aliases)==1:return {'customer':aliases[0][0],'status':'alias','candidates':[]}
  names=set(r[0] for r in c.execute('SELECT name FROM customer_cards'))
  for table,col in [('sub_rows','customer'),('quotes','name'),('pmc_rows','customer')]:
   try:names.update(r[0].strip() for r in c.execute(f'SELECT DISTINCT {col} FROM {table} WHERE TRIM(COALESCE({col},""))<>""') if r[0])
   except sqlite3.OperationalError:pass
  exact=[n for n in names if n.casefold()==raw.casefold()]
  if len(exact)==1:return {'customer':exact[0],'status':'exact','candidates':[]}
  candidates=sorted((n for n in names if normalize(n)==normalize(raw)),key=str.casefold)
  if len(candidates)==1:return {'customer':candidates[0],'status':'normalized','candidates':[]}
  return {'customer':raw,'status':'review' if candidates else 'new','candidates':candidates[:20]}

def add_alias(db,d):
 alias=clean(d,'alias',160);customer=clean(d,'customer',160)
 if not alias or not customer:raise ValueError('Kunde og alias skal udfyldes')
 if alias.casefold()==customer.casefold():raise ValueError('Alias og kundenavn er identiske')
 with sqlite3.connect(db) as c:
  row=c.execute('SELECT customer FROM customer_aliases WHERE alias=?',(alias,)).fetchone()
  if row and row[0].casefold()!=customer.casefold():raise ValueError('Alias er allerede knyttet til en anden kunde')
  c.execute('INSERT INTO customer_aliases(alias,customer) VALUES(?,?) ON CONFLICT(alias) DO UPDATE SET customer=excluded.customer',(alias,customer))
 return {'ok':True}

def list_customers(db,q=''):
 with sqlite3.connect(db) as c:
  c.row_factory=sqlite3.Row
  names=set(r[0] for r in c.execute('SELECT name FROM customer_cards'))
  for table,col in [('sub_rows','customer'),('quotes','name'),('pmc_rows','customer')]:
   try:names.update(r[0].strip() for r in c.execute(f'SELECT DISTINCT {col} FROM {table} WHERE TRIM(COALESCE({col},""))<>""') if r[0])
   except sqlite3.OperationalError:pass
  aliases={r[0]:r[1] for r in c.execute('SELECT alias,customer FROM customer_aliases')}
  names.difference_update(aliases.keys())
  counts={r[0].casefold():r[1] for r in c.execute('SELECT customer,COUNT(*) FROM customer_contacts GROUP BY customer')}
  return {'customers':[{'name':n,'contacts':counts.get(n.casefold(),0)} for n in sorted(names,key=str.casefold) if q.casefold() in n.casefold()][:300]}

def detail(db,name):
 name=name.strip()
 if not name or len(name)>160:raise ValueError('Ugyldigt kundenavn')
 with sqlite3.connect(db) as c:
  c.row_factory=sqlite3.Row
  card=c.execute('SELECT * FROM customer_cards WHERE name=?',(name,)).fetchone()
  aliases=[r[0] for r in c.execute('SELECT alias FROM customer_aliases WHERE customer=? ORDER BY alias',(name,))]
  contacts=[dict(r) for r in c.execute('SELECT * FROM customer_contacts WHERE customer=? ORDER BY name',(name,))]
  subs=[];quotes=[]
  try:subs=[dict(r) for r in c.execute('SELECT sub_id,offer,agent FROM sub_rows WHERE customer=? COLLATE NOCASE ORDER BY sub_id LIMIT 100',(name,))]
  except sqlite3.OperationalError:pass
  try:quotes=[dict(r) for r in c.execute('SELECT id,draft,version,status FROM quotes WHERE name=? COLLATE NOCASE AND COALESCE(deleted,0)=0 ORDER BY id DESC LIMIT 100',(name,))]
  except sqlite3.OperationalError:pass
  return {'customer':dict(card) if card else {'name':name,'owner':'','notes':''},'contacts':contacts,'aliases':aliases,'subscriptions':subs,'quotes':quotes}

def clean(d,k,maxlen):
 v=str(d.get(k,'') or '').strip()
 if len(v)>maxlen:raise ValueError(k+' er for lang')
 return v

def save(db,d):
 name=clean(d,'name',160);old=clean(d,'old_name',160)
 if not name:raise ValueError('Kundenavn mangler')
 owner=clean(d,'owner',100);notes=clean(d,'notes',10000)
 with sqlite3.connect(db) as c:
  if old and old.casefold()!=name.casefold():
   existing=c.execute('SELECT 1 FROM customer_cards WHERE name=?',(name,)).fetchone()
   if existing:raise ValueError('Kunden findes allerede. Sammenfletning kræver særskilt godkendelse.')
   c.execute('UPDATE customer_contacts SET customer=? WHERE customer=?',(name,old))
   c.execute('UPDATE customer_aliases SET customer=? WHERE customer=?',(name,old))
   c.execute('DELETE FROM customer_cards WHERE name=?',(old,))
  c.execute('INSERT INTO customer_cards(name,owner,notes) VALUES(?,?,?) ON CONFLICT(name) DO UPDATE SET owner=excluded.owner,notes=excluded.notes',(name,owner,notes))
 return {'ok':True,'name':name}

def save_contact(db,d):
 customer=clean(d,'customer',160);name=clean(d,'name',120)
 if not customer or not name:raise ValueError('Kunde og kontaktnavn er påkrævet')
 values=(customer,name,clean(d,'email',200),clean(d,'phone',60),clean(d,'role',100),clean(d,'product_area',120),clean(d,'subscription_id',100),clean(d,'notes',2000))
 with sqlite3.connect(db) as c:
  if d.get('id'):
   row=c.execute('SELECT customer FROM customer_contacts WHERE id=?',(d['id'],)).fetchone()
   if not row or row[0].casefold()!=customer.casefold():raise ValueError('Kontaktperson findes ikke på kunden')
   c.execute('UPDATE customer_contacts SET customer=?,name=?,email=?,phone=?,role=?,product_area=?,subscription_id=?,notes=? WHERE id=?',values+(int(d['id']),))
  else:c.execute('INSERT INTO customer_contacts(customer,name,email,phone,role,product_area,subscription_id,notes) VALUES(?,?,?,?,?,?,?,?)',values)
 return {'ok':True}
