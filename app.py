import sys as _vendor_sys
from pathlib import Path as _vendor_Path
_vendor_sys.path.insert(0, str(_vendor_Path(__file__).resolve().parent / 'xlsxwriter_vendor.zip'))
"""Local-only Cisco Renewals Manager prototype. No external dependencies."""
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse
import statuses
import users, postman, jokes
import ea_accounts, ea_import, ea_demo
import pmc
import deadlines
import portal   # #95 fase B (v1.39.0): kundeportal – kun intern "Vis som kunde"
import qs
import pmc_assistant
import ea_finder
import subscriptions
import customers
import customer360
import ccwr_lines
import ea_engine
import home
import kam
import fun
import koncern
import debitors   # #230 (v1.50.0): Kundematch – debitornummer og -navn fra QS
import kundekort   # #295 (v1.58.0): kundekort på Navision-debitorer
import colfilter
import finder, recon, history, renewal
import activity
import auth   # #183 (v1.40.0): lokal login – konti, sessioner og administratorens skrivebeskyttede brugerskift
import dktime   # v1.36.1 (#102): dansk dato til Ugens postmand ved deaktivering
import temaer   # #275 (v1.60.0): sæsontemaer – temapakker, kontrol, perioder og aktivt tema (temaer i databasen)
import stp   # #348 (v1.66.0): Ciscos Service til produkt – import pr. serviceprogram og serviceforslag på udækkede enheder
import gpl   # #347 (v1.65.0): Ciscos listepriser (GPL) – import, listepris på servicelinjer, dækning og internt udtræk
import prisstigning   # #329 (v1.62.2): Ciscos varslede prisstigning – prisliste og kortet på Min uge
import hwcalc   # #291 (v1.57.0): Beregning HW Support – IB Assessment → EA-teamets beregningsark (intet gemmes)
import quote_sync
import baskets   # v1.31.0 (#59): fornyelseskurve
import basket_compare   # v1.37.0 (#74, PR 2): sammenhold med CCWR-eksport
import datakontrol   # #208 (v1.46.0): Datakontrol – kun aflæsning
import flere_ansvarlige   # #235 (v1.53.0): Datakontrol – kunder med flere serviceansvarlige, kun aflæsning
import urllib.request, logging, traceback
import secrets, hmac
VERSION='1.65.2'
# Security (v1.11.6+): only the program's own page may call the local API.
# A new random key is created at every start and placed in the page served at '/'.
# Other websites cannot read that key, and browsers block them from sending the custom header.
API_TOKEN=secrets.token_urlsafe(32)
ALLOWED_HOSTS={'127.0.0.1:8765','localhost:8765'}
ALLOWED_ORIGINS={'http://127.0.0.1:8765','http://localhost:8765'}
import os, sys, subprocess, hashlib, shutil, time, json, zipfile, xml.etree.ElementTree as ET, io, sqlite3, datetime, decimal, webbrowser, threading, re, tempfile
_sqlite_connect = sqlite3.connect
def _connect_wait(*args, **kwargs):
 kwargs.setdefault('timeout', 30)
 return _sqlite_connect(*args, **kwargs)
sqlite3.connect = _connect_wait
# #292: "database is locked" vises aldrig rå. Venter en skrivning forgæves (30 sek.) på en anden, får brugeren denne besked.
DB_BUSY_TEXT='Programmet er optaget af en anden handling, der gemmer i databasen (fx import af en stor fil). Intet er gemt. Vent et øjeblik, og prøv igen.'
def db_busy(exc):
 """#292: er fejlen, at databasen er optaget (låst) af en anden skrivning?"""
 if not isinstance(exc,sqlite3.OperationalError):return False
 m=str(exc).lower();return 'locked' in m or 'busy' in m

def db_wal(db):
 """v1.21.3: WAL – søgninger (læsning) og gem (skrivning) blokerer ikke hinanden. Indstillingen gemmes i databasefilen."""
 try:
  with _sqlite_connect(db, timeout=30) as c:return c.execute('PRAGMA journal_mode=WAL').fetchone()[0]
 except sqlite3.Error as exc:
  logging.warning('WAL kunne ikke slås til: %s', exc);return ''

def db_checkpoint(db, tries=10):
 """Skriv alt fra WAL-filen ind i renewals.db (før opdatering). Returnerer True kun, hvis det lykkedes helt.
 Kører en søgning eller import samtidig, prøves igen i op til ca. 5 sek."""
 for _ in range(tries):
  try:
   c=_sqlite_connect(db, timeout=30)
   try:busy,log,done=c.execute('PRAGMA wal_checkpoint(TRUNCATE)').fetchone()
   finally:c.close()
  except sqlite3.Error as exc:
   logging.warning('Checkpoint fejlede: %s', exc);busy,log,done=1,0,0
  if not busy and (log==-1 or log==done):return True   # -1 = databasen kører ikke i WAL-tilstand (intet at skrive over)
  time.sleep(0.5)
 return False
ROOT=Path(__file__).parent
DB=ROOT/'renewals.db'
# #222 del 2 (review AFL-224-2): databasens ændringsnummer til "Linjer pr. side = Alle". En fast, kun-læsende forbindelse spørger
# SQLite om PRAGMA data_version, som skifter, når en anden forbindelse (også en anden tråd eller proces) har gemt en ændring.
# Forbindelsen åbner aldrig en transaktion og holder ingen lås (WAL-checkpoint, sikkerhedskopi og opdatering påvirkes ikke).
_REV_LOCK=threading.Lock();_REV={}
def data_rev(db=None):
 """Returnér et nummer, der er ens for to kald, hvis og kun hvis ingen ændring er gemt i databasen imellem (None ved fejl)."""
 db=str(db or DB)
 with _REV_LOCK:
  try:
   c=_REV.get(db)
   if c is None:c=_REV[db]=_sqlite_connect(db,timeout=30,check_same_thread=False,isolation_level=None)
   return c.execute('PRAGMA data_version').fetchall()[0][0]
  except sqlite3.Error:
   _REV.pop(db,None);return None
# v1.29.0 (#52): samme kode på Windows og Mac. Kun start af hjælpeprocesser og navnet på PDF-installationen afhænger af styresystemet.
IS_MAC=sys.platform=='darwin'
PDF_INSTALLER='INSTALL_PDF_MAC.command' if IS_MAC else 'INSTALL_PDF.bat'
# v1.29.0 (gennemgang af PR #53): ZIP-opdatering og gendannelse er endnu ikke afprøvet på en fysisk Mac. På Mac er opdatering
# derfor ikke understøttet til almindelig brug: den kræver en særskilt bekræftelse af, at det er en test med testdata.
# Windows er uændret. Fjernes, når opdatering, genstart, databevarelse og gendannelse er afprøvet på en rigtig Mac.
MAC_UPDATE_TEST_HEADER='X-CRM-Mac-Update-Test'
MAC_UPDATE_UNTESTED_MSG=('Opdatering på Mac er endnu ikke afprøvet på en rigtig Mac og er ikke understøttet til almindelig brug. '
                         'Intet er ændret. Brug kun opdateringen som test med testdata, og bekræft det i dialogen.')
def mac_update_allowed(headers,is_mac=None):
 """True, hvis en opdatering må gå videre: altid på Windows/Linux; på Mac kun med den særskilte testbekræftelse."""
 if not (IS_MAC if is_mac is None else is_mac):return True
 return str(headers.get(MAC_UPDATE_TEST_HEADER) or '').strip().lower()=='ja'
MAC_LAUNCHERS=('START_MAC.command','INSTALL_PDF_MAC.command')
def spawn_detached(args,cwd):
 """Start en proces, der lever videre, når programmet lukker (opdateringen). Windows: uændret (ny procesgruppe).
 Mac/Linux: egen session, så processen ikke stoppes, når Terminal-vinduet med programmet lukker."""
 if os.name=='nt':return subprocess.Popen(args,cwd=str(cwd),creationflags=getattr(subprocess,'CREATE_NEW_PROCESS_GROUP',0))
 return subprocess.Popen(args,cwd=str(cwd),start_new_session=True)
def ensure_mac_launchers():
 """Startfilerne til Mac skal kunne dobbeltklikkes (eksekverbare). Gøres ved hver start, så en udpakning eller opdatering,
 der har mistet rettigheden, retter sig selv. Gør intet på Windows."""
 if os.name=='nt':return
 for name in MAC_LAUNCHERS:
  f=ROOT/name
  try:
   if f.exists() and not os.access(f,os.X_OK):f.chmod(f.stat().st_mode|0o755)
  except OSError as exc:logging.warning('Kunne ikke gøre %s eksekverbar: %s',name,exc)
# v1.14.0: Atea-designfiler. Kun disse faste filer kan hentes – ingen fri adgang til mappen.
ASSETS={
 '/assets/atea-tokens.css':'text/css; charset=utf-8',
 '/assets/atea-logo-grey.svg':'image/svg+xml',
 '/assets/atea-logo-white.svg':'image/svg+xml',
 '/assets/fonts/Inter-Regular.woff2':'font/woff2',
 '/assets/fonts/Inter-Medium.woff2':'font/woff2',
 '/assets/fonts/Inter-SemiBold.woff2':'font/woff2',
 '/assets/fonts/Inter-Bold.woff2':'font/woff2',
 '/assets/fonts/Caveat-Bold.woff2':'font/woff2',   # #227: kun håndskriften i billedet på kortet Snart fredag (OFL, Caveat-LICENSE.txt)
}
D=decimal.Decimal
CENT=D('0.01')
# Only technical diagnostics are logged. Never log request bodies, quote data or credentials.
LOG=ROOT/'renewals-system.log'
logging.basicConfig(filename=str(LOG),level=logging.WARNING,format='%(asctime)s %(levelname)s %(message)s',encoding='utf-8')
import fx_net

def log_failure(where,exc):
 """v1.11.7: log what went wrong and where in the code - never request bodies or quote data."""
 if isinstance(exc,ValueError):
  # Our own validation messages (shown to the user as well).
  logging.warning('Request rejected at %s: %s',where,str(exc)[:200]);return
 frames=traceback.extract_tb(exc.__traceback__)[-4:]
 place=' <- '.join(f'{Path(f.filename).name}:{f.lineno} {f.name}' for f in reversed(frames))
 logging.error('Request failed at %s: %s: %s | %s',where,type(exc).__name__,str(exc)[:200],place)

BACKUP_DIR=ROOT/'backups'
BACKUP_KEEP=30
_backup_lock=None

def backup_database(force=False):
 """v1.11.7: daily safe copy of renewals.db (SQLite backup API, also while the program runs)."""
 if not DB.exists():return None
 global _backup_lock
 if _backup_lock is None:_backup_lock=threading.Lock()
 with _backup_lock:
  BACKUP_DIR.mkdir(exist_ok=True)
  stamp=datetime.datetime.now()
  target=BACKUP_DIR/(f'renewals_{stamp:%Y-%m-%d}.db' if not force else f'renewals_{stamp:%Y-%m-%d_%H%M%S}_manuel.db')
  if target.exists() and not force:return target
  tmp=target.with_suffix('.tmp')
  try:
   src,dst=sqlite3.connect(DB),sqlite3.connect(tmp)
   try:src.backup(dst)   # SQLites backup – tager også det med, der endnu kun ligger i WAL-filen
   finally:
    dst.close();src.close()   # v1.21.3: lukkes før omdøbning (Windows kan ikke omdøbe en åben fil)
   os.replace(tmp,target)
  except Exception as exc:
   try:tmp.unlink(missing_ok=True)
   except OSError:pass
   log_failure('backup',exc);return None
  files=sorted(BACKUP_DIR.glob('renewals_*.db'))
  for old in files[:-BACKUP_KEEP]:
   try:old.unlink()
   except OSError:pass
  logging.warning('Backup OK: %s (%d backups i alt)',target.name,min(len(files),BACKUP_KEEP))
  return target

def backup_list():
 files=sorted(BACKUP_DIR.glob('renewals_*.db'),reverse=True) if BACKUP_DIR.exists() else []
 return {'folder':str(BACKUP_DIR),'count':len(files),'keep':BACKUP_KEEP,
         'latest':[{'name':f.name,'size_kb':round(f.stat().st_size/1024),'time':datetime.datetime.fromtimestamp(f.stat().st_mtime).isoformat(timespec='minutes')} for f in files[:5]]}

def _backup_loop():
 while True:
  time.sleep(6*3600)
  try:backup_database()
  except Exception as exc:log_failure('backup',exc)

MONTHS={m:i for i,m in enumerate(['jan','feb','mar','apr','may','jun','jul','aug','sep','oct','nov','dec'],1)}
MONTHS.update({'maj':5,'okt':10})
def ccwr_date(value):
 """Unambiguous CCW-R dates -> ISO (YYYY-MM-DD). Ambiguous formats like 03/04/2027 are NOT guessed."""
 raw=str(value or '').strip()
 if not raw:return ''
 try:
  n=float(raw)
  if 20000<=n<=80000:return (datetime.date(1899,12,30)+datetime.timedelta(days=int(n))).isoformat()
  return ''
 except ValueError:pass
 m=re.fullmatch(r'(\d{4})-(\d{2})-(\d{2})(?:[ T].*)?',raw)
 if m:
  try:return datetime.date(int(m[1]),int(m[2]),int(m[3])).isoformat()
  except ValueError:return ''
 m=re.fullmatch(r'(\d{1,2})[- ./]([A-Za-z]{3})[A-Za-z]*\.?[- ./,]*(\d{4})',raw) or None
 if m and m[2].lower() in MONTHS:
  try:return datetime.date(int(m[3]),MONTHS[m[2].lower()],int(m[1])).isoformat()
  except ValueError:return ''
 m=re.fullmatch(r'([A-Za-z]{3})[A-Za-z]*\.?[ -](\d{1,2}),?[ -](\d{4})',raw)
 if m and m[1].lower() in MONTHS:
  try:return datetime.date(int(m[3]),MONTHS[m[1].lower()],int(m[2])).isoformat()
  except ValueError:return ''
 return ''

def quote_valid_until(quote):
 """Business rule: valid 30 days, but at most until 5 days before Cisco Price Protection ends."""
 issue=datetime.date.fromisoformat(str(quote['created'])[:10]);expiry=issue+datetime.timedelta(days=30)
 pp=str(quote['price_protection'] or '').strip() if 'price_protection' in quote.keys() else ''
 if pp:
  limit=datetime.date.fromisoformat(pp)-datetime.timedelta(days=5)
  if limit<issue:raise ValueError('Cisco Price Protection udløber '+datetime.date.fromisoformat(pp).strftime('%d.%m.%Y')+'. Fem dage før er før tilbudsdatoen, så tilbuddet kan ikke få en gyldig dato. Ret datoen eller hent et nyt CCW-R-tilbud.')
  expiry=min(expiry,limit)
 return expiry

def _fx_download(url):
 """v1.11.7: several connection methods, see fx_net.py. Certificate checks stay on."""
 return fx_net.download(url,DB)

def latest_ecb_rates():
 """ECB reference rates via ECB or ECB-derived Frankfurter; never synthetic defaults."""
 errors=[];dead_hosts=set()
 for url in ('https://www.ecb.europa.eu/stats/eurofxref/eurofxref-daily.xml',
             'https://www.ecb.europa.eu/stats/eurofxref/eurofxref-hist-90d.xml',
             'https://api.frankfurter.dev/v1/latest?base=USD&symbols=DKK,EUR,NOK,SEK'):
  host=url.split('/')[2]
  if host in dead_hosts:continue
  try:
   try:raw=_fx_download(url)
   except RuntimeError:
    dead_hosts.add(host);raise
   if 'frankfurter.dev' in url:
    payload=json.loads(raw.decode('utf-8-sig'))
    date=payload['date']; values=payload['rates']
    if not re.fullmatch(r'\d{4}-\d{2}-\d{2}',date):raise ValueError('Ugyldig kursdato')
    rates={k:D(str(values[k])) for k in ('DKK','EUR','NOK','SEK')}
    rates['USD']=D('1')
    source='Frankfurter (ECB-baserede referencekurser)'
   else:
    root=ET.fromstring(raw)
    cubes=[node for node in root.iter() if node.tag.rsplit('}',1)[-1]=='Cube' and node.get('time')]
    if not cubes:raise ValueError('ECB XML mangler kursdato')
    cube=max(cubes,key=lambda node:node.attrib['time']);date=cube.attrib['time']
    eur={'EUR':D('1')}
    for node in cube:
     if node.get('currency') and node.get('rate'):eur[node.get('currency')]=D(node.get('rate'))
    usd=eur['USD']
    rates={k:(eur[k]/usd) for k in ('DKK','EUR','NOK','SEK')};rates['USD']=D('1')
    source='ECB – referencekurser'
   if any(not r.is_finite() or r<=0 for r in rates.values()):raise ValueError('Ugyldig kursværdi')
   # Reject stale feeds rather than silently applying an old rate.
   age=(datetime.date.today()-datetime.date.fromisoformat(date)).days
   if age<0 or age>7:raise ValueError('Kursdato uden for 7-dages interval: '+date)
   logging.warning('FX lookup successful: source=%s date=%s',source,date)
   return {'date':date,'source':source+' (ikke Navision-kurser)',
    'usd_dkk':str(rates['DKK'].quantize(D('0.000001'))),
    'rates':{k:str(v.quantize(D('0.000001'))) for k,v in rates.items()}}
  except Exception as exc:
   logging.warning('FX provider %s failed: %s: %s',url.split('/')[2],type(exc).__name__,str(exc)[:240])
   errors.append(url.split('/')[2]+': '+type(exc).__name__)
 logging.warning('FX all providers failed: %s',', '.join(errors))
 raise RuntimeError('Automatisk kurs kunne ikke hentes. Kontroller internet/proxy, eller brug manuel kurs. Se Systemlog.')

def with_markup(d,markup):
 """v1.22.0: kildekurser (ECB) + teamets tillæg. Kildekurserne bevares uændret i 'usd_dkk'/'rates'."""
 m=D(str(markup))
 f=lambda v:str((D(str(v))*(D('1')+m/D('100'))).quantize(D('0.000001')))
 return d|{'markup':str(m),'with_markup':{'usd_dkk':f(d['usd_dkk']),'rates':{k:(v if k=='USD' else f(v)) for k,v in d['rates'].items()}}}

def check_fx_meta(data,prior=None):
 """v1.22.0: kontrol af kursoplysninger på et tilbud. prior = (fx, fx_date, fx_meta-tekst) for det gemte tilbud, der
 opdateres, eller seneste version af samme tilbud ved "Gem som ny version"; None for et helt nyt tilbud.
 - auto: kurs = ECB-kildekurs × (1 + tillæg) – ellers afvist (fx dobbelt tillæg).
 - manual: den indtastede, endelige kurs (intet tillæg) – kræver begrundelse. Tidspunktet sættes af serveren.
 - legacy (tilbud fra før v1.22.0): kun tilladt for et eksisterende tilbud uden kursoplysninger, og kun hvis kurs og
   kursdato er uændrede. Et nyt tilbud kan ikke bruge undtagelsen.
 Historik sendt fra browseren ignoreres; den skrives af serveren i quote_fx_events."""
 raw=data.get('fx_meta')
 meta=raw if isinstance(raw,dict) else {}
 mode=str(meta.get('mode','legacy'))
 if mode not in ('auto','manual','legacy'):raise ValueError('Ukendt kurstype')
 fx=D(str(data['fx']))
 fx_date=str(data.get('fx_date','')).strip()
 try:pm=json.loads(prior[2] or '{}') if prior else {}
 except (ValueError,TypeError):pm={}
 out={'mode':mode,'fx_date':fx_date}
 if mode=='auto':
  src=D(str(meta.get('source_rate','0')));m=D(str(meta.get('markup','0')))
  if not src.is_finite() or src<=0 or not m.is_finite() or not D('0')<=m<=D('20'):raise ValueError('Ugyldig kildekurs eller tillæg')
  want=(src*(D('1')+m/D('100'))).quantize(D('0.000001'))
  if abs(fx-want)>D('0.000002'):raise ValueError('Kursen passer ikke med kildekurs + tillæg. Hent kursen igen.')
  out|={'source_rate':str(src),'markup':str(m),'source':str(meta.get('source',''))[:120]}
 elif mode=='manual':
  reason=str(meta.get('reason','')).strip()
  if not reason:raise ValueError('Skriv en kort begrundelse for den manuelle kurs')
  same=prior and pm.get('mode')=='manual' and D(str(prior[0]))==fx and pm.get('reason')==reason[:300]
  out|={'reason':reason[:300],'declared_by':str(meta.get('declared_by',meta.get('by',''))).strip()[:120],'markup':'0',
        'at':pm.get('at') if same and pm.get('at') else datetime.datetime.now().isoformat(timespec='seconds')}
 else:
  if not prior or pm.get('mode') not in (None,'legacy'):raise ValueError('Kursen mangler oplysning om kilde. Hent dagskursen eller angiv en manuel kurs med begrundelse.')
  if D(str(prior[0]))!=fx or str(prior[1] or '')!=fx_date:raise ValueError('Et tilbud fra før v1.22.0 kan kun beholde sin oprindelige kurs. Hent dagskursen eller angiv en manuel kurs med begrundelse.')
 return json.dumps(out,ensure_ascii=False)

def log_fx_event(c,quote_id,fx,fx_meta_text):
 """Skriv en række i kurshistorikken, når kursen på tilbuddet er ny eller ændret (serverens tidspunkt)."""
 m=json.loads(fx_meta_text or '{}')
 last=c.execute('SELECT mode,fx,fx_date,reason FROM quote_fx_events WHERE quote_id=? ORDER BY id DESC LIMIT 1',(quote_id,)).fetchone()
 cur=(m.get('mode',''),str(fx),m.get('fx_date',''),m.get('reason',''))
 if last and tuple(str(x or '') for x in last)==tuple(str(x or '') for x in cur):return
 c.execute('INSERT INTO quote_fx_events(quote_id,at,mode,fx,fx_date,source_rate,markup,source,reason,declared_by) VALUES(?,?,?,?,?,?,?,?,?,?)',
  (quote_id,datetime.datetime.now().isoformat(timespec='seconds'),m.get('mode',''),str(fx),m.get('fx_date',''),m.get('source_rate',''),m.get('markup',''),m.get('source',''),m.get('reason',''),m.get('declared_by','')))

def money(value):
 return D(str(value)).quantize(CENT,rounding=decimal.ROUND_HALF_EVEN)

def line_total(lines,key):
 return sum((money(x.get(key,'0')) for x in lines),D('0.00'))

def journal_unit_price(total,qty):
 """Keep precision so quantity * unit price reconciles to the rounded line total.

 Navision import must still be tested for its accepted precision.
 """
 total=money(total);qty=D(str(qty))
 if qty<=0:raise ValueError('Antal skal være positivt')
 for places in range(2,13):
  unit=(total/qty).quantize(D(1).scaleb(-places),rounding=decimal.ROUND_HALF_EVEN)
  if money(unit*qty)==total:return unit
 raise ValueError('Journalens enhedspris kan ikke afstemmes med linjens salgspris')

def journal_date(value):
 """#137: Fra-/Tildato til Navision-journalen som et rigtigt Excel-datotal (dage siden 30-12-1899).
 Navision-importen læser ikke tekstdatoer som '23-Nov-2026', så alle entydige CCW-R-formater (Excel-tal, ÅÅÅÅ-MM-DD,
 DD-Mon-ÅÅÅÅ, Mon DD, ÅÅÅÅ) omregnes med ccwr_date. Tom eller tvetydig dato (fx 03/04/2027) giver None – datoen gættes ikke."""
 iso=ccwr_date(value)
 if not iso:return None
 return (datetime.date.fromisoformat(iso)-datetime.date(1899,12,30)).days
NS={'x':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}

def init():
 db_wal(DB)
 activity.APP_VERSION=VERSION
 temaer.APP_VERSION=VERSION   # #275: temapakkens laveste programversion
 with sqlite3.connect(DB) as c:activity.setup(c)   # v1.30.0: fælles aktivitetslog (kan kun tilføjes til)
 with sqlite3.connect(DB) as c:portal.setup(c)   # #95: kundebrugere og deres kundekonti (egne tabeller)
 pmc.setup(DB)
 qs.setup(DB)   # #66: QS-import (eget lager)
 ea_finder.setup(DB)
 subscriptions.setup(DB)
 customers.setup(DB)
 koncern.setup(DB)
 debitors.setup(DB)   # #230: debitornumre, aliaser og Kundematch (kun tilføjelse – bevares, krav 21)
 kundekort.setup(DB)   # #295: kundekort på Navision-debitorer (kun tilføjelse)
 ccwr_lines.setup(DB)
 ea_engine.setup(DB)
 home.setup(DB)
 renewal.setup(DB)
 gpl.clear_stages(DB)   # #347: mellemlagre fra en forhåndsvisning før genstart fjernes (intet er gemt fra dem)
 stp.clear_stages(DB)   # #348: samme for Service til produkt
 kundekort.upgrade(DB)   # #295 (E2/E3): gamle kundekort og kortregler omsættes én gang – intet slettes
 fx_net.setup(DB)
 ccwr_lines.sync_subscriptions_once(DB)
 with sqlite3.connect(DB) as c:
  c.execute('CREATE TABLE IF NOT EXISTS employees (id INTEGER PRIMARY KEY, display_name TEXT NOT NULL, initials TEXT DEFAULT \"\", aliases TEXT DEFAULT \"[]\", active INTEGER DEFAULT 1)')
  # Fictive example team, only for a brand-new installation (empty employee list). Existing local employees,
  # initials and aliases are never touched; rename or deactivate the examples under Indstillinger.
  if not c.execute('SELECT 1 FROM employees LIMIT 1').fetchone():
   for display_name, initials in [('Anna','ANDA'),('Bo','BOHE'),('Carl','CAMO'),('Dorthe','DOLU'),('Erik','ERMA'),('Frida','FRPE'),('Gustav','GUSO')]:
    c.execute('INSERT INTO employees(display_name,initials,aliases,active) VALUES(?,?,?,1)',(display_name,initials,'[]'))
  users.setup(c)   # v1.25.0: teams, administrator og flueben
  auth.setup(c)   # #183 (v1.40.0): login-konti (kun hash af adgangskoder; sessioner ligger kun i hukommelsen)
  postman.setup(c)   # v1.25.1: ugens postmand (rotation og billeder gemmes kun lokalt)
  postman.migrate_from_old(c)   # v1.36.1 (#115): rotation fra før v1.36.1 – denne uges postmand bevares (engang)
  ea_accounts.setup(c)   # v1.26.0: EA-test (#32) – egne eaa_-tabeller med datasæt 'real'/'demo'
  c.execute('CREATE TABLE IF NOT EXISTS quote_autosave (slot TEXT PRIMARY KEY, payload TEXT NOT NULL, updated TEXT NOT NULL)')
  c.execute('CREATE TABLE IF NOT EXISTS quotes (id INTEGER PRIMARY KEY, name TEXT, draft TEXT, dg TEXT, fx TEXT, fx_date TEXT, version INTEGER, created TEXT, source TEXT, lines TEXT)')
  columns={x[1] for x in c.execute('PRAGMA table_info(quotes)')}
  c.execute('CREATE TABLE IF NOT EXISTS owner_events (id INTEGER PRIMARY KEY, quote_id INTEGER NOT NULL, previous_owner TEXT, new_owner TEXT, changed_at TEXT NOT NULL)')
  # v1.22.0 (gennemgang): kurshistorik pr. tilbud – skrives af serveren med serverens tidspunkt og kan ikke ændres
  # eller slettes bagefter (kun nye rækker). Browseren kan ikke sende eller rette historik.
  c.execute('CREATE TABLE IF NOT EXISTS quote_fx_events (id INTEGER PRIMARY KEY, quote_id INTEGER NOT NULL, at TEXT NOT NULL, mode TEXT, fx TEXT, fx_date TEXT, source_rate TEXT, markup TEXT, source TEXT, reason TEXT, declared_by TEXT)')
  c.execute("CREATE TRIGGER IF NOT EXISTS quote_fx_events_no_update BEFORE UPDATE ON quote_fx_events BEGIN SELECT RAISE(ABORT,'Kurshistorik kan ikke ændres'); END")
  c.execute("CREATE TRIGGER IF NOT EXISTS quote_fx_events_no_delete BEFORE DELETE ON quote_fx_events BEGIN SELECT RAISE(ABORT,'Kurshistorik kan ikke slettes'); END")
  for col,kind,default in [('fx_meta','TEXT',"'{}'"),('debtor_number','TEXT',"''"),('currency','TEXT',"'DKK'"),('currency_rate','TEXT',"''"),('language','TEXT',"'da'"),('owner','TEXT',"''"),('status','TEXT',"'Kladde'"),('archived','INTEGER','0'),('deleted','INTEGER','0'),('price_protection','TEXT',"''"),('kind','TEXT',"'renewal'"),('include_cost','INTEGER','0'),('basket_id','INTEGER','NULL'),('basket_compare_id','INTEGER','NULL'),('show_list','INTEGER','0')]:   # include_cost: v1.36.1 (#89) – fra rettelsen 26-10-2026 kun historik, læses og skrives aldrig; show_list: "Vis listepris og rabat" (standard fra)
   if col not in columns:c.execute(f'ALTER TABLE quotes ADD COLUMN {col} {kind} DEFAULT {default}')
  quote_sync.setup(c)   # v1.28.0 (#50): booking, genåbning, tilbudshistorik og tilbuddets periode pr. linje
  baskets.setup(c)   # v1.31.0 (#59): fornyelseskurve og kurvtilknytninger (kan ikke slettes)
  basket_compare.setup(c)   # v1.37.0 (#74, PR 2): sammenholdninger med CCWR-eksport (kan ikke ændres eller slettes)
  deadlines.setup(c)   # #64: aktiveringsdato (én gang), tilbudsfrister og notifikationer
  prisstigning.setup(c)   # #329: prislister (kun tilføjelse)
  gpl.setup(c)   # #347: Ciscos listepriser (kun tilføjelse)
  stp.setup(c)   # #348: Service til produkt (kun tilføjelse)
  temaer.setup(c)   # #275: sæsontemaer (kun tilføjelse – overlever opdateringer og kommer med i sikkerhedskopien)

def employee_list():
 with sqlite3.connect(DB) as c:
  c.row_factory=sqlite3.Row
  return [dict(r)|{'aliases':json.loads(r['aliases'] or '[]')} for r in c.execute('SELECT * FROM employees ORDER BY display_name COLLATE NOCASE')]

def save_employee(data):
 with sqlite3.connect(DB) as c:
  eid=_save_employee(c,data)
 if not data.get('active',True):auth.drop_employee(eid)   # #183: en deaktiveret medarbejder er logget ud med det samme
 return eid

def _save_employee(c,data):
 """Gem en medarbejder på forbindelsen c (i kalderens transaktion). #183: førstegangsopsætningen gemmer medarbejder og login
 samlet, så en afvist adgangskode ikke efterlader en medarbejder (review AFL-191-2, fund 2)."""
 name=str(data.get('display_name','')).strip();initials=str(data.get('initials','')).strip()
 if not name or len(name)>80 or len(initials)>30:raise ValueError('Angiv visningsnavn (maks. 80 tegn) og initialer (maks. 30 tegn)')
 aliases=[x.strip() for x in (data.get('aliases') or []) if isinstance(x,str) and x.strip()]
 if len(aliases)>30 or any(len(x)>100 for x in aliases):raise ValueError('For mange eller for lange aliaser')
 if True:
  c.row_factory=sqlite3.Row
  eid=data.get('id')
  existing=[dict(r) for r in c.execute('SELECT * FROM employees')]
  if eid and not any(str(e['id'])==str(eid) for e in existing):raise ValueError('Medarbejder findes ikke')
  seen={}
  for e in existing:
   if eid and str(e['id'])==str(eid):continue
   if not e['active']:continue
   for token in [e['display_name'],e['initials'],*json.loads(e['aliases'] or '[]')]:
    if token.strip():seen[token.strip().casefold()]=e['display_name']
  if data.get('active',True):
   for token in [name,initials,*aliases]:
    if token.strip().casefold() in seen:raise ValueError('Alias/navn bruges allerede af '+seen[token.strip().casefold()]+': '+token)
  if eid and not data.get('active',True):users.guard_deactivate(c,eid)   # v1.25.0: den sidste administrator kan ikke deaktiveres
  was=next((bool(e['active']) for e in existing if str(e['id'])==str(eid)),None) if eid else None
  now_active=bool(data.get('active',True))
  pm_this=postman.person_for(postman._state(c),dktime.today()) if eid and was is not None and was!=now_active else None   # v1.36.1 (#102)
  changed_active=bool(eid) and was is not None and was!=now_active
  if eid:c.execute('UPDATE employees SET display_name=?,initials=?,aliases=?,active=? WHERE id=?',(name,initials,json.dumps(aliases,ensure_ascii=False),int(bool(data.get('active',True))),eid))
  else:
   c.execute('INSERT INTO employees(display_name,initials,aliases,active) VALUES(?,?,?,?)',(name,initials,json.dumps(aliases,ensure_ascii=False),int(bool(data.get('active',True)))))
   eid=c.execute('SELECT last_insert_rowid()').fetchone()[0]
   # Gennemgang AFL-103-2 (P1): den gamle kolonne teams har standardværdien ["renewal"]. En NY bruger skal også i de gamle
   # kolonner have ingen teams og ingen adgang – ellers giver afstemningen ved næste opstart (eller en ældre version)
   # Renewal-adgang, som ingen administrator har valgt. Samme transaktion som oprettelsen.
   cols={r[1] for r in c.execute('PRAGMA table_info(employees)')}
   if 'teams' in cols:c.execute("UPDATE employees SET teams='[]' WHERE id=?",(eid,))
   if 'perms' in cols:c.execute('UPDATE employees SET perms=NULL WHERE id=?',(eid,))
   if 'is_admin' in cols:c.execute('UPDATE employees SET is_admin=0 WHERE id=?',(eid,))
   # v1.36.1 (#99): en ny bruger hører straks til den nye adgangsmodel (ingen teams, roller eller adgang endnu)
   users.register_new(c,eid,str(data.get('_actor') or ''))
  # v1.36.1 (#102, regel 2): deaktiveres/genaktiveres en deltager i Ugens postmand, gælder det fra næste mandag
  if changed_active:postman.active_change(c,eid,now_active,pm_this,str(data.get('_actor') or ''))
  # v1.36.1 (#99): en åben kladde under Brugere og adgang bygger på brugerlisten – en ændring her gør den forældet (409)
  if users._has_table(c,'access_users'):users._bump(c)
  # #183 (review AFL-191-2, fund 3): deaktivering lukker login-sessionerne i samme transaktion (ny generation), så en gammel
  # session aldrig genopstår, hvis medarbejderen genaktiveres
  if changed_active and not now_active and users._has_table(c,'login_accounts'):c.execute('UPDATE login_accounts SET gen=gen+1 WHERE employee_id=?',(int(eid),))
  c.row_factory=None
  return int(eid)

def employee_responsibilities(eid):
 """v1.36.1 (#99/#30): åbne ansvar for en medarbejder – vises før deaktivering. Intet omfordeles eller blokeres (#30 er
 ikke afklaret). Tæller på navn, initialer og aliaser (samme regel som overdragelsen)."""
 with sqlite3.connect(DB) as c:
  r=c.execute('SELECT display_name,initials,aliases,active,is_admin FROM employees WHERE id=?',(int(eid),)).fetchone()
  if not r:raise ValueError('Medarbejder findes ikke')
  # Gennemgang AFL-103-2 (P2): samme Unicode-regel på begge sider (Python casefold – som overdragelsen). SQLites LOWER
  # kender kun A–Z, så "TEST ÆBLE" ville ikke matche "test æble".
  names=sorted({x.strip().casefold() for x in [r[0],r[1],*json.loads(r[2] or '[]')] if x and x.strip()})
  c.create_function('CRM_CF',1,lambda v:str(v or '').strip().casefold(),deterministic=True)
  ph=','.join('?'*len(names)) or "''"
  out=[]
  def count(label,sql,args=()):
   try:n=c.execute(sql,(*names,*args)).fetchone()[0]
   except sqlite3.OperationalError:return
   if n:out.append({'label':label,'count':n})
  count('Subscriptions (ansvarlig)',f"SELECT COUNT(*) FROM sub_rows WHERE CRM_CF(agent) IN ({ph})")
  closed=sorted(statuses.CLOSED)
  count('Åbne fornyelseslinjer (Service Ansvarlig)',f"SELECT COUNT(*) FROM renewal_rows WHERE minor=0 AND CRM_CF(owner) IN ({ph}) "
        f"AND COALESCE(customer_status,'') NOT IN ({','.join('?'*len(closed))})",closed)
  count('Tilbud, der ikke er booket',f"SELECT COUNT(*) FROM quotes WHERE CRM_CF(owner) IN ({ph}) AND COALESCE(deleted,0)=0 AND COALESCE(booked_at,'')=''")
  count('Åbne gentegningskladder',f"SELECT COUNT(*) FROM baskets WHERE CRM_CF(owner) IN ({ph}) AND state='open'")
  try:
   if c.execute('SELECT 1 FROM postman_rotation WHERE employee_id=?',(int(eid),)).fetchone():out.append({'label':'Med i Ugens postmand','count':1})
  except sqlite3.OperationalError:pass
  return {'id':int(eid),'name':r[0],'active':bool(r[3]),'is_admin':bool(r[4]),'items':out}

def employee_discovery():
 """Read names from imported Atea data, without creating accounts or changing assignments."""
 with sqlite3.connect(DB) as c:
  c.row_factory=sqlite3.Row
  result=[]
  for source,sql in [
   ('PMC',"SELECT owner AS name, COUNT(*) AS n FROM pmc_rows WHERE import_id=(SELECT MAX(id) FROM pmc_imports) AND TRIM(COALESCE(owner,''))<>'' GROUP BY owner"),
   ('Subscriptions',"SELECT agent AS name, COUNT(*) AS n FROM sub_rows WHERE TRIM(COALESCE(agent,''))<>'' GROUP BY agent"),
   ('Tilbud',"SELECT owner AS name, COUNT(*) AS n FROM quotes WHERE TRIM(COALESCE(owner,''))<>'' GROUP BY owner")]:
   try:
    for row in c.execute(sql):result.append({'source':source,'name':row['name'],'count':row['n']})
   except sqlite3.OperationalError:pass
  return result

def transfer_subscriptions(data):
 """Reassign current subscription owners, preserving original imports and audit history."""
 old=str(data.get('from','')).strip();new=str(data.get('to','')).strip()
 if not old or not new or old.casefold()==new.casefold():raise ValueError('Vælg to forskellige medarbejdere')
 with sqlite3.connect(DB) as c:
  c.row_factory=sqlite3.Row
  emps=[dict(r) for r in c.execute('SELECT * FROM employees')]
  target=next((e for e in emps if e['display_name'].casefold()==new.casefold() and e['active']),None)
  if not target:raise ValueError('Modtager skal være en aktiv medarbejder')
  source=next((e for e in emps if e['display_name'].casefold()==old.casefold()),None)
  names=[old]
  if source:names=[source['display_name'],source['initials'],*json.loads(source['aliases'] or '[]')]
  names=[x.casefold() for x in names if x]
  c.execute('CREATE TABLE IF NOT EXISTS employee_transfer_log (id INTEGER PRIMARY KEY, source TEXT NOT NULL, destination TEXT NOT NULL, sub_id TEXT NOT NULL, changed_at TEXT NOT NULL)')
  rows=[dict(r) for r in c.execute('SELECT sub_id,agent,customer,renewal,end FROM sub_rows') if (r['agent'] or '').strip().casefold() in names]
  stamp=datetime.datetime.now(datetime.timezone.utc).isoformat()
  ref=f'Overdragelse {old} → {target["display_name"]} ({len(rows)} subscriptions, {stamp[:19]})'
  for r in rows:
   sid=r['sub_id']
   c.execute('UPDATE sub_rows SET agent=?,agent_source=? WHERE sub_id=?',(target['display_name'],'manual',sid))
   c.execute('INSERT INTO sub_edits(sub_id,agent) VALUES(?,?) ON CONFLICT(sub_id) DO UPDATE SET agent=excluded.agent',(sid,target['display_name']))
   c.execute('INSERT INTO employee_transfer_log(source,destination,sub_id,changed_at) VALUES(?,?,?,?)',(old,new,sid,stamp))
   # v1.30.0: én hændelse pr. subscription i samme transaktion (fejler én, gemmes intet) med fælles reference
   activity.log(c,'subs_transfer','subscription',sid,field='agent',old=r['agent'] or '',new=target['display_name'],
                period=subscriptions.period_of(r['renewal'],r['end']),customer=r['customer'] or '',ref=ref,details={'antal i overdragelsen':len(rows)})
  return len(rows)

EA_HEADERS={'product':'Product Number','description':'Product Description','last_support':'Last Date of Support','serial':'PAK/Serial Number',
 'instance':'Instance Number','major_minor':'Major/Minor','parent_instance':'Parent Instance Number','service':'Service Level','start':'Start Date',
 'end':'End Date','qty':'Quantity','net':'Extended Net Price','gu':'End Customer GU Name','site':'End Customer Name','addr1':'End Customer Address Line 1',
 'addr2':'End Customer Address Line 2','city':'End Customer City','pp':'Price Protection Expiry Date','suite':'Service Suite','coverage':'Source Coverage Status'}

def _sheet_rows(data):
 """All rows of sheet 1 as (row number, {column letter: text})."""
 with zipfile.ZipFile(io.BytesIO(data)) as z:
  strings=[]
  if 'xl/sharedStrings.xml' in z.namelist():
   strings=[''.join(t.itertext()) for t in ET.fromstring(z.read('xl/sharedStrings.xml'))]
  rows=[]
  for row in ET.fromstring(z.read('xl/worksheets/sheet1.xml')).findall('.//x:sheetData/x:row',NS):
   vals={}
   for cell in row.findall('x:c',NS):
    ref=cell.attrib.get('r','');col=''.join(k for k in ref if k.isalpha())
    v=cell.find('x:v',NS);inline=cell.find('x:is',NS)
    val=v.text if v is not None and v.text else ''.join(inline.itertext()) if inline is not None else ''
    if cell.attrib.get('t')=='s' and val:val=strings[int(val)]
    vals[col]=val
   rows.append((int(row.attrib['r']),vals))
 return rows

def _ea_layout(rows):
 """v1.17.0: Cisco CX EA 'IB Assessment' export – header row found by its column names (not by position)."""
 for r,v in rows[:80]:
  names={str(t).strip():k for k,t in v.items() if str(t).strip()}
  if v.get('A')=='Product Number' and 'Extended Net Price' in names and 'End Customer GU Name' in names and 'IB Assessment' not in str(v):
   return r,{f:names.get(label) for f,label in EA_HEADERS.items()}
 return None,None

def _ea_text_date(value):
 """Excel serial -> '16-Jan-2028' (same text style as the CCW-R quote export); text dates are kept."""
 raw=str(value or '').strip()
 try:
  n=float(raw)
  if 20000<=n<=80000:return (datetime.date(1899,12,30)+datetime.timedelta(days=int(n))).strftime('%d-%b-%Y')
 except ValueError:pass
 return raw

def parse_ea(rows):
 hr,col=_ea_layout(rows)
 if not hr:return None
 g=lambda v,f:(v.get(col[f],'') if col.get(f) else '')
 result=[]
 for row,v in rows:
  if row<=hr or not v.get('A') or not g(v,'net'):continue
  try:qty=D(g(v,'qty') or '0');net=D(g(v,'net'))
  except decimal.InvalidOperation:continue
  if qty<=0:continue
  result.append({'row':row,'product':v.get('A',''),'description':g(v,'description'),'last_support':excel_date(g(v,'last_support')),
   'address':' '.join(x.strip() for x in (g(v,'addr1'),g(v,'addr2')) if x.strip()),'city':g(v,'city'),'serial':g(v,'serial'),
   'instance':g(v,'instance'),'major_minor':g(v,'major_minor'),'parent_instance':g(v,'parent_instance'),'service':g(v,'service'),
   'start':_ea_text_date(g(v,'start')),'end':_ea_text_date(g(v,'end')),'qty':str(qty),'net_usd':str(net),
   'end_customer':str(g(v,'gu') or g(v,'site')).strip(),'site':str(g(v,'site')).strip(),'service_suite':g(v,'suite'),
   'source_coverage':g(v,'coverage'),'price_protection':ccwr_date(g(v,'pp')),'fmt':'ea'})
 if not result:raise ValueError('Ingen linjer fundet i Cisco EA-filen')
 return result

def preview_ea(rows,lines):
 meta={}
 for r,v in rows[:40]:
  for k,val in ((v.get('B',''),v.get('C','')),(v.get('E',''),v.get('F',''))):
   if str(k).strip():meta[str(k).strip().casefold()]=str(val).strip()
 def num(x):
  try:return str(int(float(x)))
  except ValueError:return str(x or '').strip()
 proposal=num(meta.get('cx ea proposal number',''));ib=num(meta.get('ib assessment number',''))
 creator=meta.get('ib assessment created by','')
 m=re.search(r'\(([^()@\s]+)@[^()]+\)',creator)
 gus=sorted({x['end_customer'] for x in lines if x['end_customer']})
 raw=gus[0] if len(gus)==1 else ''
 resolved=customers.resolve(DB,raw) if raw else {'customer':'','status':'missing','candidates':[]}
 if len(gus)>1:resolved={'customer':'','status':'multiple','candidates':gus}
 sites=sorted({x['site'] for x in lines if x.get('site')})
 return {'format':'ea','customer_raw':raw,'customer_status':resolved['status'],'customer_candidates':resolved['candidates'],'customer_ids':[],
         'lines_count':len(lines),'quote_number':proposal or ib,'quote_name':meta.get('ib assessment name',''),'created_by':creator,
         'creator_initials':m.group(1).upper() if m else '','currency':meta.get('ib assessment currency',''),'customer':resolved['customer'],
         'navision_draft':'EA-'+(proposal or ib) if (proposal or ib) else '','ib_assessment':ib,'ea_proposal':proposal,'sites':sites,
         'price_protection':min([x['price_protection'] for x in lines if x.get('price_protection')] or ['']),'price_protection_by_customer':{},
         'notes':['Cisco CX EA-fil (IB Assessment). Kunde aflæses fra End Customer GU Name – alle selskaber i koncernen kommer med.']}

class QuoteLines(list):
 """Tilbudslinjer fra CCW-R-filen med oplysning om listeprisen (list_info) til importsvaret. Opfører sig som en liste.
 #272: customer_info = antal linjer pr. slutkunde og en eventuel fælles koncern (_customer_info)."""
 list_info=None
 customer_info=None

def list_price(value):
 """#89: Prorated List Price i USD som tekst – tom, hvis feltet mangler eller ikke kan læses entydigt som et ikke-negativt tal.
 AFL-I89-7/AFL-136-2: rigtige CCW-R-eksporter kan have tallet som tekst. Tilladt (valuta "USD", "US$" eller "$" kun før
 eller efter tallet): 498.31 · 1,498.31 · 1.498,31 · 1 498,31 · 498,31 (1–2 decimaler efter komma) · 1,498 (tusindtal).
 Alt andet (fx "1,49.83", "1USD2", eksponent) afvises. Svaret er altid et almindeligt decimaltal uden eksponent, som
 funktionen selv kan læse igen (idempotent)."""
 if value is None or isinstance(value,bool):return ''
 if isinstance(value,(int,float)):
  if value!=value or value in (float('inf'),float('-inf')) or value<0:return ''
  value=format(D(repr(float(value))) if isinstance(value,float) else D(value),'f')
 raw=str(value).replace('\xa0',' ').replace('\u202f',' ').strip()
 if not raw:return ''
 m=re.fullmatch(r'(?i)(?:(?:usd|us\$|\$)\s*)?([0-9][0-9., ]*[0-9]|[0-9])(?:\s*usd)?',raw)
 if not m:return ''
 t=m.group(1)
 if re.fullmatch(r'\d+(\.\d+)?',t):pass
 elif re.fullmatch(r'\d{1,3}(,\d{3})+(\.\d+)?',t):t=t.replace(',','')
 elif re.fullmatch(r'\d{1,3}(\.\d{3})+(,\d+)?',t):t=t.replace('.','').replace(',','.')
 elif re.fullmatch(r'\d{1,3}( \d{3})+([.,]\d+)?',t):t=t.replace(' ','').replace(',','.')
 elif re.fullmatch(r'\d+,\d{1,2}',t):t=t.replace(',','.')
 else:return ''
 v=D(t)
 if v.as_tuple().exponent<-6:v=v.quantize(D('0.000001'))
 out=format(v.normalize(),'f')
 return out.rstrip('0').rstrip('.') if '.' in out else out

def _norm_head(t):
 """Overskrift sammenlignet uden forskel på store/små bogstaver, mellemrum, linjeskift og usynlige tegn."""
 return re.sub(r'[\s\u200b\u200c\u200d\ufeff]+',' ',str(t or '')).strip().lower()

def list_price_column(header):
 """#89 (AFL-I89-7): kolonnen med Ciscos "Prorated List Price" – fundet på overskriften, også med usynlige tegn,
 linjeskift eller en enhed bagefter (fx "(USD)"). Returnerer (kolonnebogstav, overskrift) eller (None, '')."""
 for k,t in header.items():
  n=_norm_head(t)
  if n=='prorated list price' or re.fullmatch(r'prorated list price\s*[\(\[]\s*usd\s*[\)\]]',n):return k,str(t)
 return None,''

def _customer_info(lines,header,rows):
 """#272 (ejerens beslutning 06-11-2026): slutkunderne i en CCW-R-tilbudsfil.
 counts = antal linjer pr. End Customer Name – præcis de linjer, der kommer med, når navnet vælges (samme filter som
 /api/import). group = den fælles koncern, når ALLE linjer har samme End Customer GU, og der er mindst to slutkunder;
 ellers None. GU findes på overskriften (End Customer GU ID, ellers End Customer GU Name) – ikke på placering. Mangler GU
 på bare én linje, eller er der flere GU'er, er der ingen fælles koncern (reglen fra v1.11.7 gælder så uændret)."""
 counts={}
 for x in lines:
  n=x.get('end_customer') or ''
  if n:counts[n]=counts.get(n,0)+1
 gid_col=next((k for k,t in header.items() if _norm_head(t)=='end customer gu id'),None)
 gname_col=next((k for k,t in header.items() if _norm_head(t)=='end customer gu name'),None)
 group=None
 if len(counts)>1 and (gid_col or gname_col):
  byrow=dict(rows);keys=set();names={}
  for x in lines:
   v=byrow.get(x['row'],{})
   gid=str(v.get(gid_col,'') if gid_col else '').strip();gname=str(v.get(gname_col,'') if gname_col else '').strip()
   key=('id:'+gid if gid else '') if gid_col else ('name:'+gname.casefold() if gname else '')
   if not key:keys=None;break
   keys.add(key)
   if gname:names[gname]=names.get(gname,0)+1
  if keys and len(keys)==1:
   key=next(iter(keys))
   name=max(names,key=lambda k:(names[k],k)) if names else 'GU '+key.split(':',1)[1]
   group={'key':key,'name':name,'lines':len(lines),'customers':len(counts)}
 return {'counts':counts,'group':group}

def import_scope(lines,chosen='',group=''):
 """#272: de linjer, der må komme med i tilbuddet ved importen. Uændret fra v1.11.7: én valgt slutkunde (End Customer Name),
 og flere slutkunder kræver et valg. Nyt: group = den fælles koncern fra _customer_info – så kommer alle linjer med, og hver
 linje beholder sin egen slutkunde. Serveren kontrollerer, at filen faktisk har netop den fælles koncern.
 Returnerer (linjer, svar-felter)."""
 found=sorted({x['end_customer'] for x in lines if x['end_customer']})
 if group:
  if chosen:raise ValueError('Vælg enten én slutkunde eller alle slutkunder i koncernen – ikke begge.')
  g=(getattr(lines,'customer_info',None) or {}).get('group')
  if not g or g['key']!=group:raise ValueError('Filen har ikke én fælles koncern (GU) for alle linjer. Vælg én slutkunde, eller vælg filen igen.')
  return list(lines),{'end_customer':g['name'],'end_customer_scope':'group','end_customer_count':g['customers']}
 if chosen:
  if chosen not in found:raise ValueError('Den valgte slutkunde findes ikke i filen. Vælg filen igen.')
  return [x for x in lines if x['end_customer']==chosen],{'end_customer':chosen}
 if len(found)>1:raise ValueError('Filen indeholder flere slutkunder. Vælg slutkunde, før tilbuddet oprettes.')
 return list(lines),{'end_customer':found[0] if found else ''}

def _is_ea_file(rows):
 """AFL-136-2 (P1): en Cisco CX EA-fil (IB Assessment) kendes på sine egne oplysninger øverst i filen – de samme felter,
 som preview_ea læser (B/C eller E/F). Kolonnen "End Customer GU Name" alene gør ikke en fil til en EA-fil: almindelige
 CCW-R-tilbudseksporter har den også."""
 for r,v in rows[:40]:
  for k in (v.get('B',''),v.get('E','')):
   t=str(k).strip().casefold()
   if t.startswith('ib assessment') or t.startswith('cx ea proposal'):return True
 return False

def _is_ccwr_quote(rows):
 """CCW-R-tilbudseksportens faste overskriftsrække: række 27 med Product Number i A og Extended Net Price i Z."""
 h=next((v for r,v in rows if r==27),{})
 return h.get('A')=='Product Number' and h.get('Z')=='Extended Net Price'

def parse_xlsx(data):
 # AFL-136-2 (P1): formatvalg. EA-fil = EA-oplysninger øverst; ellers CCW-R-tilbudsfil, hvis række 27 passer (også med
 # GU-kolonnen – før blev den læst som EA og mistede bl.a. Prorated List Price); ellers EA-overskrifterne som hidtil.
 rows=_sheet_rows(data)
 if _is_ea_file(rows) or not _is_ccwr_quote(rows):
  ea_lines=parse_ea(rows)
  if ea_lines is not None:return ea_lines
 with zipfile.ZipFile(io.BytesIO(data)) as z:
  strings=[]
  if 'xl/sharedStrings.xml' in z.namelist():
   strings=[''.join(t.itertext()) for t in ET.fromstring(z.read('xl/sharedStrings.xml'))]
  rows=[]
  sheet='xl/worksheets/sheet1.xml'
  for row in ET.fromstring(z.read(sheet)).findall('.//x:sheetData/x:row',NS):
   vals={}
   for cell in row.findall('x:c',NS):
    ref=cell.attrib.get('r',''); col=''.join(k for k in ref if k.isalpha())
    v=cell.find('x:v',NS); inline=cell.find('x:is',NS)
    val=v.text if v is not None and v.text else ''.join(inline.itertext()) if inline is not None else ''
    if cell.attrib.get('t')=='s' and val:val=strings[int(val)]
    vals[col]=val
   rows.append((int(row.attrib['r']),vals))
  header=next((v for r,v in rows if r==27),{})
  if header.get('A')!='Product Number' or header.get('Z')!='Extended Net Price':raise ValueError('Ukendt filformat: forventede enten en CCW-R-tilbudsfil (overskrifter på række 27) eller en Cisco CX EA-fil (IB Assessment)')
  # v1.11.7: optional Price Protection column (found by its header text, not guessed by position)
  pp_col=next((k for k,t in header.items() if 'price protection' in str(t).lower()),None)
  # v1.35.1 (#80): Ciscos "Line Type" (RENEW = fornyelse, NEW = ny dækning) – findes på overskriften, ikke på placering
  lt_col=next((k for k,t in header.items() if str(t).strip().lower()=='line type'),None)
  # #89 (ejerens korrektion 26-10-2026): Ciscos "Prorated List Price" pr. linje (USD) – findes på overskriften, ikke på placering.
  # Mangler kolonnen eller værdien, får linjen ingen listepris (og dermed ingen listepris/rabat i kundetilbuddet).
  # ENHED (bekræftet 26-10-2026 på en rigtig fil med antal > 1, PR #135): linjens samlede listepris for perioden inkl. antal,
  # ligesom Extended Net Price (kolonne Z). Salgsprisen er derfor list_usd × (1 − rabat) for hele linjen – aldrig × antal.
  lp_col,lp_head=list_price_column(header)
  result=[]
  for row,v in rows:
   if row<=27 or not v.get('A') or not v.get('Z'):continue
   try: qty=D(v.get('S') or '0');net=D(v['Z'])
   except decimal.InvalidOperation:continue
   if qty<=0:continue
   result.append({'row':row,'product':v.get('A',''),'description':v.get('B',''),'last_support':excel_date(v.get('C','')),'address':' '.join(part.strip() for part in (v.get('AF',''),v.get('AG','')) if part.strip()),'city':v.get('AH',''),'serial':v.get('D',''),'instance':v.get('E',''),'major_minor':v.get('F',''),'parent_instance':v.get('G',''),'service':v.get('J',''),'start':v.get('Q',''),'end':v.get('R',''),'qty':str(qty),'net_usd':str(net),'end_customer':str(v.get('AE','')).strip(),'price_protection':ccwr_date(v.get(pp_col,'')) if pp_col else '','line_type':str(v.get(lt_col,'') if lt_col else '').strip().upper(),'list_usd':list_price(v.get(lp_col,'') if lp_col else '')})
  if not result:raise ValueError('Ingen servicelinjer fundet')
  result=QuoteLines(result)
  # AFL-I89-7: hvad importen fandt om listeprisen – vises i tilbudsskærmen, så en manglende eller ulæselig kolonne ikke er stille
  result.list_info={'column':lp_col or '','header':lp_head[:80],'lines':len(result),'with_price':sum(1 for x in result if x['list_usd']),
                    'unreadable':sum(1 for row,v in rows if row>27 and lp_col and str(v.get(lp_col,'')).strip() and v.get('A') and v.get('Z')
                                     and not list_price(v.get(lp_col,'')))}
  result.customer_info=_customer_info(result,header,rows)   # #272: antal pr. slutkunde og fælles koncern (GU)
  return result

def compare_file(raw):
 """v1.37.0 (#74, PR 2): CCWR-tilbudseksporten til "Sammenhold med CCWR-eksport" – samme læsning som Renewal-tilbud
 (parse_xlsx), datoer som ISO (ccwr_date; tvetydige datoer gættes ikke). EA-filer afvises."""
 lines=parse_xlsx(raw)
 if lines and lines[0].get('fmt')=='ea':raise ValueError('Filen er en Cisco CX EA-fil. Sammenhold kræver en CCWR-tilbudseksport.')
 try:qn=preview_xlsx(raw).get('quote_number','')
 except Exception:qn=''
 for x in lines:x['start_iso'],x['end_iso']=ccwr_date(x.get('start')),ccwr_date(x.get('end'))
 return lines,qn

def preview_xlsx(data):
 """Read quote metadata from the same uploaded CCW-R workbook, without saving it."""
 lines=parse_xlsx(data)
 if lines and lines[0].get('fmt')=='ea':return preview_ea(_sheet_rows(data),lines)
 with zipfile.ZipFile(io.BytesIO(data)) as z:
  strings=[]
  if 'xl/sharedStrings.xml' in z.namelist():
   strings=[''.join(t.itertext()) for t in ET.fromstring(z.read('xl/sharedStrings.xml'))]
  root=ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
  fields={}
  for row in root.findall('.//x:sheetData/x:row',NS):
   if int(row.attrib.get('r','999'))>26:break
   vals={}
   for cell in row.findall('x:c',NS):
    ref=cell.attrib.get('r','');col=''.join(c for c in ref if c.isalpha())
    v=cell.find('x:v',NS);inline=cell.find('x:is',NS)
    value=v.text if v is not None and v.text else ''.join(inline.itertext()) if inline is not None else ''
    if cell.attrib.get('t')=='s' and value:value=strings[int(value)]
    vals[col]=value.strip()
   if vals.get('B'):
    key=vals['B'].strip().lower()
    if key in ('quote number','quote name','quote created by','quote currency','quote status'):
     fields[key]=vals.get('C','')
    elif 'price protection' in key and 'price protection' not in fields:
     fields['price protection']=vals.get('C','')
  creator=fields.get('quote created by','')
  match=re.search(r'\(([^()@\s]+)@[^()]+\)',creator)
  initials=match.group(1).upper() if match else ''
  with zipfile.ZipFile(io.BytesIO(data)) as z:
   root=ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
   # AFL-273-2 (P2): slutkunderne læses fra de linjer, der kan importeres (samme linjer som /api/import og import_scope) –
   # et navn, der kun står på rækker med antal 0, kan derfor hverken vælges eller udløse et unødvendigt valg.
   customers_found={x['end_customer'] for x in lines if x.get('end_customer')}
   ids_found=set()
   for row in root.findall('.//x:sheetData/x:row',NS):
    if int(row.attrib.get('r','0'))<=27:continue
    for cell in row.findall('x:c',NS):
     ref=cell.attrib.get('r','');col=''.join(k for k in ref if k.isalpha())
     if col!='AD':continue
     v=cell.find('x:v',NS);inline=cell.find('x:is',NS)
     value=v.text if v is not None and v.text else ''.join(inline.itertext()) if inline is not None else ''
     if cell.attrib.get('t')=='s' and value:value=strings[int(value)]
     if value.strip():ids_found.add(value.strip())
  raw_customer=next(iter(customers_found)) if len(customers_found)==1 else ''
  resolved=customers.resolve(DB,raw_customer) if raw_customer else {'customer':'','status':'missing','candidates':[]}
  if len(customers_found)>1:resolved={'customer':'','status':'multiple','candidates':sorted(customers_found)}
  ci=getattr(lines,'customer_info',None) or {}   # #272: antal linjer pr. slutkunde og fælles koncern (GU)
  top_pp=ccwr_date(fields.get('price protection',''))
  line_pp=[x['price_protection'] for x in lines if x.get('price_protection')]
  return {'customer_raw':raw_customer,'customer_status':resolved['status'],'customer_candidates':resolved['candidates'],'customer_ids':sorted(ids_found),
          'customer_counts':{c:(ci.get('counts') or {}).get(c,0) for c in customers_found},'customer_group':ci.get('group'),
          'lines_count':len(lines),'quote_number':fields.get('quote number',''),
          'quote_name':fields.get('quote name',''),'created_by':creator,
          'creator_initials':initials,'currency':fields.get('quote currency',''),
          'customer':resolved['customer'],'navision_draft':'',
          'price_protection':top_pp or min(line_pp or ['']),
          # AFL-273-2 (P1): koncernvalget tager alle linjer med – derfor den tidligste dato af topfeltet og alle linjerne,
          # så tilbuddets gyldighed aldrig bliver længere end beskyttelsen på en af linjerne. Enkeltkunde er uændret.
          'price_protection_group':min([d for d in [top_pp]+line_pp if d] or ['']),
          'price_protection_by_customer':{c:min([x['price_protection'] for x in lines if x.get('end_customer')==c and x.get('price_protection')] or ['']) for c in customers_found},
          'notes':['Kundenavn aflæses fra End Customer Name (kolonne AE). Kontrollér kunden og udfyld Navision-kladdenummer manuelt.']}

def calculate(lines,dg,fx,currency='DKK',currency_rate=None):
 dg=D(str(dg));fx=D(str(fx));currency=str(currency or 'DKK').upper()
 if currency not in ('USD','DKK','NOK','SEK','EUR'):raise ValueError('Ukendt tilbudsvaluta')
 rate=D('1') if currency=='USD' else fx if currency=='DKK' else D(str(currency_rate or '0'))
 if not rate.is_finite() or rate<=0:raise ValueError('Indtast en positiv kurs for 1 USD i '+currency)
 if not (D('0')<=dg<D('100')) or not fx.is_finite() or fx<=0:raise ValueError('DG skal være 0-99,99 % og kurs positiv')
 factor=D('1')-dg/D('100')
 result=[]
 for item in lines:
  x=dict(item);level=x.get('tier','Basic');line_dg=D(str(x.get('line_dg', '40' if level=='Premium' else dg)));
  if not line_dg.is_finite() or not D('0')<=line_dg<D('100'):raise ValueError('Linje-DG skal være mellem 0 og 100')
  x['tier']=level;x['line_dg']=str(line_dg)
  net=D(item['net_usd']);qty=D(item['qty']);
  if not net.is_finite() or not qty.is_finite() or net<0 or qty<=0:raise ValueError('Ugyldig kostpris eller antal på servicelinje')
  # #89 (ejerens korrektion 26-10-2026): kunderabat pr. linje. Har linjen en rabat, er salgsprisen
  # Prorated List Price × (1 − rabat %), og den interne DG regnes ud fra kostpris (net_usd) og salgspris. Uden rabat
  # beregnes linjen som hidtil ud fra DG. Kostpris, DG og DB er kun interne og kommer aldrig i kundetilbuddet.
  lst=D(list_price(item.get('list_usd','')) or '0');has_list=lst>0
  disc=str(item.get('discount') if item.get('discount') is not None else '').strip().replace(',','.')
  if disc:
   try:d=D(disc)
   except decimal.InvalidOperation:raise ValueError('Rabat skal være et tal mellem 0 og 99,99 %')
   # Fast regel (review AFL-135-2): højst to decimaler, og intervallet kontrolleres på den værdi, der gemmes – så fx 99,995
   # aldrig bliver til 100,00 % og en salgspris på 0.
   if not d.is_finite() or d!=d.quantize(CENT):raise ValueError('Rabat skal være et tal med højst to decimaler (0–99,99 %)')
   d=d.quantize(CENT)
   if not D('0')<=d<=D('99.99'):raise ValueError('Rabat skal være mellem 0 og 99,99 %')
   if not has_list:raise ValueError('Rabat kræver en listepris (Prorated List Price) på linjen: '+str(item.get('product') or '')+' '+str(item.get('serial') or ''))
   x['discount']=str(d)
   usd=lst*(D('1')-d/D('100'))
  else:
   x.pop('discount',None)
   usd=net/(D('1')-line_dg/D('100'))
  x['list_usd']=str(lst) if has_list else ''
  x['list_currency']=str(money(lst*rate)) if has_list else ''
  x['discount_pct']=(x['discount'] if disc else str(((D('1')-usd/lst)*D('100')).quantize(CENT))) if has_list else ''   # vises til kunden
  x['dg_calc']=str(((D('1')-net/usd)*D('100')).quantize(CENT)) if usd>0 else ''   # kun internt
  x['sales_usd']=str(money(usd))
  x['sales_dkk']=str(money(usd*fx))
  x['sales_currency']=str(money(usd*rate))
  result.append(x)
 return result

QUOTE_LOG_FIELDS=(('name','kunde'),('debtor_number','debitornummer'),('price_protection','prisbeskyttelse'),('dg','DG'),('fx','kurs'),
                  ('fx_date','kursdato'),('currency','valuta'),('currency_rate','valutakurs'),('language','sprog'),('source','kilde'),
                  ('owner','ansvarlig'),('status','status'),('show_list','vis listepris og rabat'))   # #89 (rettet 26-10-2026)
def quote_summary(q):
 """v1.30.0: sammendrag af et tilbud til aktivitetsloggen – alle gemte felter, der kan ændres, plus linjernes antal og total
 (ikke hele linjelisten). q: dict med kolonnenavne fra quotes."""
 lines=q.get('lines')
 try:lines=json.loads(lines) if isinstance(lines,str) else (lines or [])
 except ValueError:lines=[]
 act=[x for x in lines if isinstance(x,dict) and x.get('excluded') is not True]
 tot=sum((D(str(x.get('sales_currency') or '0')) for x in act),D('0'))
 out={label:(('ja' if q.get(k) else 'nej') if k=='show_list' else str(q.get(k) if q.get(k) is not None else '')) for k,label in QUOTE_LOG_FIELDS}
 out|={'total':str(money(tot)),'tilvalgte linjer':len(act),'fravalgte linjer':len(lines)-len(act)}
 return out

def quote_diff(a,b,lines_a,lines_b):
 """Kun de felter, der er ændret (før, efter). Ændrede linjer uden ændret sammendrag noteres som 'linjer ændret'."""
 ka={k:v for k,v in a.items() if b.get(k)!=v};kb={k:b[k] for k in ka}
 if (lines_a or '')!=(lines_b or '') and not any(k in ka for k in ('total','tilvalgte linjer','fravalgte linjer')):
  ka['linjer'],kb['linjer']='før','ændret'
 return ka,kb

def log_quote(c,action,qid,old=None,new=None,reason=''):
 r=c.execute("SELECT draft,version,name,COALESCE(kind,'renewal'),owner FROM quotes WHERE id=?",(qid,)).fetchone()
 if not r:return
 activity.log(c,action,'quote',f'{r[3]}:{r[0]}',old='' if old is None else (json.dumps(old,ensure_ascii=False) if isinstance(old,dict) else str(old)),
              new='' if new is None else (json.dumps(new,ensure_ascii=False) if isinstance(new,dict) else str(new)),customer=r[2] or '',
              ref=f'{r[0]} v{r[1]}',reason=reason,details={'quote_id':qid,'type':'EA' if r[3]=='ea' else 'Renewal','ansvarlig':r[4] or ''})

def clean_name(value):
 return re.sub(r'[^a-zA-Z0-9_-]+','_',str(value))[:55]

def excel_date(value):
 """Convert Excel serial dates; preserve existing text dates and empty values."""
 if value is None or str(value).strip() == '': return ''
 raw=str(value).strip()
 try:
  number=float(raw)
  if not 1 <= number <= 2958465: return raw
  return (datetime.datetime(1899,12,30)+datetime.timedelta(days=number)).strftime('%d-%m-%Y')
 except (ValueError,TypeError,OverflowError): return raw

from service_levels import service_info

def service_label(x):
 return service_info(x)['label']

def journal_service_code(x):
 info=service_info(x)
 if info['navision'] is None:
  raise ValueError('Navision-varenummer ikke verificeret for Cisco-service '+repr(info['code'])+'. Eksport stoppet.')
 return info['navision']

def customer_visible_lines(quote):
 """Customer-facing lines: omit zero-value rows without a serial or instance."""
 lines=json.loads(quote['lines'])
 return [x for x in lines if not x.get('excluded') and (money(x.get('sales_currency',x.get('sales_dkk',0)))!=0 or str(x.get('serial') or '').strip() or str(x.get('instance') or '').strip())]

def make_link_report_xlsx(data):
 """v1.35.1 (#80): koblingsresultatet for et tilbud som Excel – de linjer, resultatvinduet viser (årsag, forklaring,
 Line Type, numre, produkt, beskrivelse). Kun oplysninger fra tilbuddet; ingen andre kundedata."""
 import atea_style as A
 rows=data.get('rows') if isinstance(data.get('rows'),list) else []
 if not rows:raise ValueError('Der er ingen linjer at eksportere')
 if len(rows)>5000:raise ValueError('For mange linjer')
 cut=lambda v,n=300:str(v if v is not None else '')[:n]
 out=io.BytesIO();wb=A.workbook(out);ws=wb.add_worksheet('Koblingsresultat')
 head=wb.add_format({'font_name':'Arial','bold':True,'bg_color':A.GREY_50,'font_color':A.GREY_800,'bottom':1,'bottom_color':A.GREY_200})
 body=wb.add_format({'font_name':'Arial','font_color':A.GREY_600,'valign':'top','text_wrap':True})
 title=wb.add_format({'font_name':'Arial','bold':True,'font_size':14,'font_color':A.GREY_800})
 ws.write(0,0,cut(data.get('title') or 'Koblingsresultat',200),title)
 ws.write(1,0,cut(f"Tilbud: {data.get('ref') or ''} · Kunde: {data.get('customer') or ''} · Udtrukket: {datetime.datetime.now():%d-%m-%Y %H:%M}",300),body)
 cols=[('section','Årsag',28),('explain','Hvad betyder det',48),('todo','Hvad kan du gøre',44),('line_type','Line Type',11),('instance','Instansnummer',16),
       ('serial','Serienummer',18),('product','Produkt',22),('description','Beskrivelse',44),('detail','Detaljer',44)]
 for i,(k,lbl,w) in enumerate(cols):ws.write(3,i,lbl,head);ws.set_column(i,i,w)
 for n,r in enumerate(rows):
  r=r if isinstance(r,dict) else {}
  for i,(k,lbl,w) in enumerate(cols):ws.write_string(4+n,i,cut(r.get(k),500),body)
 ws.freeze_panes(4,0);ws.autofilter(3,0,3+len(rows),len(cols)-1)
 wb.close();return out.getvalue()

def quote_show_list(quote):
 """#89 (ejerens korrektion 26-10-2026): listepris og rabat kommer KUN med, når "Vis listepris og rabat" (show_list) er slået
 til på et Renewal-tilbud. Det gamle felt include_cost (v1.36.1) læses aldrig – det er kun historik, så et tilbud, der stod
 med "Medtag kostpriser", aldrig viser kostpriser eller andet ekstra efter opdateringen."""
 keys=quote.keys()
 return ('show_list' in keys and bool(quote['show_list'])) and (('kind' in keys and quote['kind']) or 'renewal')=='renewal'

def list_columns(quote,lines,en=False):
 """#89: kundetilbuddets ekstra kolonner – (overskrifter, [(listepris i tilbudsvaluta, rabat %)] pr. linje). Tomme, når valget
 ikke gælder. Kun Prorated List Price og Rabat % – aldrig kostpris, Ciscos rabat, DB, DG eller rabatbeløb. Bruges af både
 Excel og PDF, så indholdet kan kontrolleres uden reportlab. En linje uden listepris får tomme felter."""
 if not quote_show_list(quote):return [],[[] for _ in lines]
 cur=quote['currency'] or 'DKK'
 def val(x,k):
  v=str(x.get(k) or '').strip()
  try:return D(v) if v else None
  except decimal.InvalidOperation:return None
 vals=[]
 for x in lines:
  lp,dc=val(x,'list_currency'),val(x,'discount_pct')
  vals.append([money(lp),dc.quantize(CENT)] if lp is not None and lp>0 and dc is not None else [None,None])
 return [f'Prorated List Price ({cur})','Discount %' if en else 'Rabat %'],vals

def make_customer_xlsx(quote):
 """Excel-compatible customer workbook generated with bundled XlsxWriter."""
 import xlsxwriter
 import atea_style as A
 out=io.BytesIO();wb=A.workbook(out)
 ws=wb.add_worksheet('Quotation' if str(quote['language'] or 'da').lower()=='en' else 'Tilbud');ws.hide_gridlines(2);ws.set_landscape();ws.fit_to_pages(1,0)
 # v1.14.1: Atea-farver – overskrifter grey-800, tekst grey-600, flader grey-50/25, grøn kun til slogan og total.
 green=A.GREEN;navy=A.GREY_600;head_ink=A.GREY_800;pale=A.GREY_50;cur=quote['currency'] or 'DKK';en=str(quote['language'] or 'da').lower()=='en'
 def tr(da,en_text):return en_text if en else da
 title=wb.add_format({'font_name':'Arial','font_size':22,'bold':True,'font_color':head_ink})
 slogan=wb.add_format({'font_name':'Arial','bold':True,'font_color':'white','bg_color':green,'font_size':12,'valign':'vcenter'})
 heading=wb.add_format({'font_name':'Arial','bold':True,'bg_color':pale,'font_color':head_ink,'valign':'vcenter','bottom':1,'bottom_color':A.GREY_200})
 body=wb.add_format({'font_name':'Arial','font_color':navy,'valign':'top','text_wrap':True})
 alternate=wb.add_format({'font_name':'Arial','font_color':navy,'bg_color':A.GREY_25,'valign':'top','text_wrap':True})
 amount=wb.add_format({'font_name':'Arial','num_format':'#,##0.00','font_color':navy})
 totalfmt=wb.add_format({'font_name':'Arial','bold':True,'font_color':'white','bg_color':green,'num_format':'#,##0.00 "'+cur+'"','font_size':13})
 totaltext=wb.add_format({'font_name':'Arial','bold':True,'font_color':'white','bg_color':green,'font_size':13})
 widths=[26,45,25,25,24,36,18,18,12,20,20]
 for i,width in enumerate(widths):ws.set_column(i,i,width)
 ws.set_row(0,67)
 ws.insert_image('A1',str(ROOT/'atea-logo.png'),{'x_offset':12,'y_offset':16,'x_scale':0.135,'y_scale':0.135,'object_position':1,'description':'Atea logo'})
 ws.merge_range('A2:D2',tr('Vi bygger Danmark med it','We build the future with IT'),slogan)
 ws.merge_range('I1:K1',tr('TILBUD','QUOTATION'),heading);ws.merge_range('I2:K2',str(quote['draft']),body)
 ws.merge_range('A4:D4',tr('KUNDE','CUSTOMER'),heading);ws.merge_range('E4:K4',tr('TILBUDSOPLYSNINGER','QUOTATION DETAILS'),heading)
 ws.merge_range('A5:D5',quote['name'],body);ws.write('E5',tr('Tilbudsnummer','Quotation number'),body);ws.write('G5',quote['draft'],body)
 ws.write('A6',tr('Debitor nr.','Customer account no.'),body);ws.write('C6',quote['debtor_number'] if 'debtor_number' in quote.keys() else '',body)
 ws.write('E6',tr('Dato','Date'),body);ws.write('G6',str(quote['created'])[:10],body)
 ws.write('A7',tr('Valuta','Currency'),body);ws.write('C7',cur,body)
 ws.write('E7',tr('Gyldigt til','Valid until'),body);ws.write('G7',quote_valid_until(quote).strftime('%d.%m.%Y'),body)
 ws.merge_range('A10:K10',tr('PRODUKTER OG SERVICE','PRODUCTS AND SERVICES'),heading)
 headers=([ 'Product','Description','Serial number','Instance number','Subscription ID','Service','From','To','Quantity',f'Unit price ({cur})',f'Line total ({cur})'] if en else ['Produkt','Beskrivelse','Serienummer','Instansnummer','Subscription ID','Service','Fra','Til','Antal',f'Enhedspris ({cur})',f'Linjetotal ({cur})'])
 lines=customer_visible_lines(quote)
 # #89: "Vis listepris og rabat" – Prorated List Price og Rabat % før salgspriserne; ellers findes kolonnerne slet ikke i filen
 lh,lv=list_columns(quote,lines,en)
 if lh:
  headers=headers[:9]+lh+headers[9:]
  for i in (9,10,11,12):ws.set_column(i,i,20)
 last=len(headers)-1
 pct=wb.add_format({'font_name':'Arial','num_format':'0.00" %"','font_color':navy})
 for i,h in enumerate(headers):ws.write(10,i,h,heading)
 for i,x in enumerate(lines,11):
  ws.set_row(i,33)
  qty=D(str(x.get('qty') or 1));value=money(x.get('sales_currency',x.get('sales_dkk',0)))
  values=[x.get('product',''),x.get('description',''),str(x.get('serial') or ''),str(x.get('instance') or ''),str(x.get('subscription_id') or x.get('sub_id') or ''),service_label(x),excel_date(x.get('start','')),excel_date(x.get('end','')),float(qty)]
  if lh:values+=[float(v) if v is not None else '' for v in lv[i-11]]
  values+=[float(value/qty) if qty else 0,float(value)]
  for j,v in enumerate(values):ws.write(i,j,v,(pct if lh and j==10 else amount) if j>=9 and v!='' else (alternate if i%2==0 else body))
 r=11+len(lines)+1
 ws.merge_range(r,0,r,last-1,tr('TOTAL EKSKL. MOMS','TOTAL EXCL. VAT'),totaltext);ws.write_number(r,last,float(line_total(lines,'sales_currency')),totalfmt)
 ws.merge_range(r+1,0,r+1,last-1,tr('Tilbudsvaluta','Quotation currency'),body);ws.write(r+1,last,cur,body)
 ws.merge_range(r+3,0,r+3,last,tr('LEVERING OG BETINGELSER','DELIVERY AND TERMS'),heading)
 ws.merge_range(r+4,0,r+4,last,tr('Alle priser er ekskl. moms. Der tages forbehold for fejl og prisændringer.','All prices exclude VAT. Subject to errors and price changes.'),body)
 ws.merge_range(r+6,0,r+6,last,'Atea A/S · Lautrupvang 6 · 2750 Ballerup · +45 70 25 25 50 · atea.dk',body)
 ws.freeze_panes(11,0)
 if lines:ws.autofilter(10,0,10+len(lines),last)
 wb.close();return out.getvalue()

def make_xlsx(quote,kind):
 """Portable Excel export; Navision journal layout is preserved."""
 if kind=='customer':return make_customer_xlsx(quote)
 from xml.sax.saxutils import escape as xml_escape
 all_lines=json.loads(quote['lines'])
 lines=[x for x in all_lines if x.get('excluded') is not True]; customer=kind=='customer'
 # v1.24.1 (issue #20, ejerens beslutning): fravalgte linjer fra Renewal-tilbuddet kommer med i Navision-udtrækket med
 # præcis "Fravalgt" i kolonne Q (Service Tilstand). Linjens øvrige oplysninger eksporteres som normalt. Rækkefølgen er
 # tilbuddets egen, så minor-linjer stadig står under deres hovedlinje. Kundeudgaver (Excel/PDF) er uændrede.
 if kind=='journal':
  lines=all_lines
  # v1.24.2 (ejerens beslutning 21-10-2026): eksporten stoppes fortsat ved en Cisco-service uden verificeret Navision-
  # varenummer – også på fravalgte linjer. Beskeden nævner ALLE berørte linjer, så det er tydeligt, hvad der kræver mapping.
  missing=[]
  for i,x in enumerate(lines,1):
   info=service_info(x)
   if info['navision'] is None:
    missing.append(f"Linje {i}: {x.get('product') or '(uden varenr.)'}, serienr. {x.get('serial') or '–'}, instans {x.get('instance') or '–'}"
                   f"{' (fravalgt)' if x.get('excluded') is True else ''} – Cisco-servicekode '{info['code'] or 'tom kode'}'")
  if missing:
   raise ValueError(f"Navision-varenummer mangler for {len(missing)} linje{'r' if len(missing)>1 else ''}. Servicekoden skal have en verificeret "
                    "mapping til Navision, før der kan eksporteres (gælder også fravalgte linjer):\n"+'\n'.join(missing[:50])+
                    (f"\n… og {len(missing)-50} linjer mere" if len(missing)>50 else ''))
  # #137: Fra- og Tildato skal kunne læses af Navision. En tom eller tvetydig dato gættes ikke – eksporten stoppes, og
  # alle berørte linjer nævnes (samme mønster som manglende varenummer).
  bad=[]
  for i,x in enumerate(lines,1):
   wrong=[(f"{lbl} '{str(x.get(k)).strip()}'" if str(x.get(k) or '').strip() else f"{lbl} tom")
          for k,lbl in (('start','Fradato'),('end','Tildato')) if journal_date(x.get(k)) is None]
   if wrong:
    bad.append(f"Linje {i}: {x.get('product') or '(uden varenr.)'}, serienr. {x.get('serial') or '–'}, instans {x.get('instance') or '–'}"
               f"{' (fravalgt)' if x.get('excluded') is True else ''} – {', '.join(wrong)}")
  if bad:
   raise ValueError(f"Fra-/Tildato kan ikke læses entydigt for {len(bad)} linje{'r' if len(bad)>1 else ''}. Navision kræver begge datoer. "
                    "Kontrollér datoerne i CCW-R-filen (fx 23-Nov-2026 eller ÅÅÅÅ-MM-DD), før der eksporteres:\n"+'\n'.join(bad[:50])+
                    (f"\n… og {len(bad)-50} linjer mere" if len(bad)>50 else ''))
 currency=quote['currency'] or 'DKK'
 lang=quote['language'] if 'language' in quote.keys() and quote['language']=='en' else 'da'
 if customer:lines=[x for x in lines if str(x.get('major_minor','')).lower()!='minor']
 if customer:
  data=([['ATEA · SERVICE QUOTATION'],[],['Customer',quote['name']],['Quote reference',quote['draft']],['Version',quote['version']],['Exchange rate USD/DKK',float(quote['fx'])],['Exchange rate date',quote['fx_date']],['Date',quote['created'][:10]],[],['Product number','Serial number','Instance number','Description','Last date of support','Address','City','Quantity','Major/Minor','Service level','Start date','End date','Atea service','Service price '+currency]] if lang=='en' else [['ATEA · SERVICE TILBUD'],[],['Kunde',quote['name']],['Tilbudsnummer',quote['draft']],['Version',quote['version']],['Valutakurs USD/DKK',float(quote['fx'])],['Kursdato',quote['fx_date']],['Dato',quote['created'][:10]],[],['Produktnummer','Serienummer','Instansnummer','Varebeskrivelse','Last Date of Support','Adresse','By','Antal','Major/Minor','Service - Level','Start dato','Slut dato','Atea-service','Servicepris '+currency]])
  data += [[x['product'],x['serial'],x.get('instance',''),x.get('description',''),excel_date(x.get('last_support','')),x.get('address',''),x.get('city',''),float(x['qty']),x.get('major_minor',''),x.get('service',''),excel_date(x.get('start','')),excel_date(x.get('end','')),service_label(x),float(x.get('sales_currency',x['sales_dkk']))] for x in lines]
  data += [[],['Total excl. VAT' if lang=='en' else 'Total ekskl. moms',float(line_total(lines,'sales_currency'))]]
  widths=[22,22,23,48,23,25,20,12,15,30,19,19,22,23];sheetname='Tilbud'
 else:
  data=[['Serviceartikelnr.','Varenummer ','Serienr. ','Instance No.','Antal ','Service Level Type ','Servicevariant','Fradato ','Tildato ','Kostpris i Leverandør Valuta ','Salgspris i Leverandør Valuta','Salgspris i kundens valuta ','Besøgsadressekode','Chassisnr.','Chassis serienr.','Chassis Instance No.','Service Tilstand','Købt Fradato','Købt Tildato']]
  parent=''
  for x in lines:
   if str(x.get('major_minor','')).lower()=='major':parent=x.get('instance','')
   # #137 (fejl meldt 26-10-2026): Navision bruger "Salgspris i kundens valuta" (kolonne L) som linjens beløb for perioden
   # og ganger IKKE med Antal (observeret import: antal 2 gav totalbeløb = én enheds pris). Kolonne L er derfor linjens
   # samlede salgspris i DKK – samme beløb som kundetilbuddets linjetotal (sales_dkk, afrundet til øre). Antal 1 er uændret.
   # Kostprisen (kolonne J) er bevidst UÆNDRET (pris pr. enhed = Extended Net Price / antal): Navisions betydning af feltet
   # er ikke bekræftet og må ikke ændres ud fra et gæt (#137). Skal kontrolleres ved en testimport med antal 2.
   qty=D(x['qty']);cost=D(x['net_usd'])/qty;sell=money(x['sales_dkk'])
   data.append(['',x['product'],str(x['serial']),str(x['instance']),float(qty),journal_service_code(x),'',journal_date(x.get('start')),journal_date(x.get('end')),float(cost.quantize(D('.01'),rounding=decimal.ROUND_HALF_EVEN)),'',float(sell),'','','',parent if str(x.get('major_minor','')).lower()=='minor' else '','Fravalgt' if x.get('excluded') is True else '','',''])
  widths=[22]*19;sheetname='Journal'
 def col_name(n):
  s=''
  while n:n,k=divmod(n-1,26);s=chr(65+k)+s
  return s
 rows=[]
 for r,row in enumerate(data,1):
  cells=[]
  for c,val in enumerate(row,1):
   if val is None or val=='':continue
   ref=f'{col_name(c)}{r}'
   if isinstance(val,(float,int)) and not isinstance(val,bool):
    style=' s="2"' if not customer and c in (8,9) and r>1 else ' s="3"' if (customer and c==9 and r>=12) or (not customer and c in (10,12) and r>1) else ''
    cells.append(f'<c r="{ref}"{style}><v>{val}</v></c>')
   else:
    style=' s="1"' if (r==1 and not customer) or (r==11 and customer) else ''
    cells.append(f'<c r="{ref}" t="inlineStr"{style}><is><t>{xml_escape(str(val))}</t></is></c>')
  rows.append(f'<row r="{r}">'+''.join(cells)+'</row>')
 cols=''.join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>' for i,w in enumerate(widths,1))
 sheet=f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols>{cols}</cols><sheetData>{"".join(rows)}</sheetData></worksheet>'
 content='''<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>''' 
 relationships='''<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>''' 
 book=f'<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="{sheetname}" sheetId="1" r:id="rId1"/></sheets></workbook>'
 bookrels='''<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>''' 
 styles='''<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Aptos"/></font><font><b/><color rgb="FFFFFFFF"/><sz val="11"/><name val="Aptos"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF173E70"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>''' 
 out=io.BytesIO()
 with zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as z:
  for name,payload in {'[Content_Types].xml':content,'_rels/.rels':relationships,'xl/workbook.xml':book,'xl/_rels/workbook.xml.rels':bookrels,'xl/worksheets/sheet1.xml':sheet,'xl/styles.xml':styles}.items():z.writestr(name,payload)
 return out.getvalue()

def make_pdf(quote):
 """Atea customer quotation."""
 try:
  from reportlab.platypus import SimpleDocTemplate,Paragraph,Table,TableStyle,Spacer,Image,KeepTogether
  from reportlab.lib import colors
  from reportlab.lib.styles import getSampleStyleSheet,ParagraphStyle
  from reportlab.lib.enums import TA_RIGHT,TA_CENTER
  from reportlab.lib.pagesizes import A4
 except ImportError:raise ValueError(f'PDF kræver reportlab. Kør {PDF_INSTALLER} én gang.')
 from xml.sax.saxutils import escape
 import atea_style as A
 # v1.14.1: Atea-farver – overskrifter grey-800, brødtekst grey-600, flader grey-50/25, grøn som accent (slogan, linje, total).
 green=colors.HexColor(A.GREEN);navy=colors.HexColor(A.GREY_800);pale=colors.HexColor(A.GREY_50);ink=colors.HexColor(A.GREY_600);muted=colors.HexColor(A.GREY_500)
 out=io.BytesIO();w,h=A4;left=36;cw=w-72
 doc=SimpleDocTemplate(out,pagesize=A4,leftMargin=left,rightMargin=left,topMargin=32,bottomMargin=78,title='Atea – Cisco tilbud',author='Atea A/S')
 st=getSampleStyleSheet()
 # v1.14.1: Inter (Ateas skrift) indlejres fra assets/fonts; Helvetica hvis filerne mangler.
 pdf_regular,pdf_semibold,pdf_bold=A.pdf_fonts()
 st.add(ParagraphStyle(name='ABody',fontName=pdf_regular,fontSize=8,leading=11.5,textColor=ink))
 st.add(ParagraphStyle(name='ASmall',fontName=pdf_regular,fontSize=7,leading=10,textColor=ink))
 st.add(ParagraphStyle(name='AHead',fontName=pdf_semibold,fontSize=9,leading=13,textColor=navy))
 st.add(ParagraphStyle(name='ACustomer',fontName=pdf_bold,fontSize=16,leading=20,textColor=navy))
 st.add(ParagraphStyle(name='AWhite',fontName=pdf_bold,fontSize=8,leading=12,textColor=colors.white))
 st.add(ParagraphStyle(name='ASlogan',fontName=pdf_bold,fontSize=7.3,leading=11,textColor=colors.white,alignment=TA_CENTER))
 st.add(ParagraphStyle(name='ARight',fontName=pdf_regular,fontSize=8,leading=11,textColor=ink,alignment=TA_RIGHT))
 st.add(ParagraphStyle(name='ATotal',fontName=pdf_bold,fontSize=13,leading=18,textColor=colors.white,alignment=TA_RIGHT))
 def P(v,style='ABody'):return Paragraph(escape(str(v or '')),st[style])
 def fmt(v):return f'{D(str(v or "0")):,.2f}'.replace(',','X').replace('.',',').replace('X','.')
 en=quote['language']=='en';cur=quote['currency'] or 'DKK'
 lines=customer_visible_lines(quote)
 total=line_total(lines,'sales_currency');issue=datetime.date.fromisoformat(str(quote['created'])[:10]);expiry=quote_valid_until(quote)
 def footer(canvas,doc):
  canvas.saveState();canvas.setStrokeColor(green);canvas.setLineWidth(.9);canvas.line(left,69,w-left,69)
  canvas.setFont(pdf_bold,8);canvas.setFillColor(navy);canvas.drawString(left,54,'Atea A/S')
  canvas.setFont(pdf_regular,7);canvas.drawString(left,43,'Lautrupvang 6 · 2750 Ballerup · +45 70 25 25 50')
  canvas.drawString(left,32,'atea.dk · CVR DK-25511484')
  canvas.drawImage(str(ROOT/'cisco-logo.png'),w-left-65,30,width=65,height=29,mask='auto',preserveAspectRatio=True,anchor='c')
  canvas.setFillColor(colors.HexColor('#049FD9'));canvas.setFont(pdf_regular,7);canvas.drawCentredString(w-left-32.5,19,'Preferred Partner')

  canvas.restoreState()
 story=[]
 logo=Image(str(ROOT/'atea-logo.png'),width=145,height=36.5)
 # Separate paragraphs give predictable vertical space in the offer metadata block.
 offer_details=[
  Paragraph('<b>'+('Quotation' if en else 'Tilbud')+'</b>',st['AHead']),
  Spacer(1,5),
  P(quote['draft']),
  Spacer(1,12),
  Paragraph('<b>'+('Date:' if en else 'Dato:')+'</b>',st['ABody']),
  Spacer(1,3),
  P(issue.strftime('%d.%m.%Y')),
  Spacer(1,12),
  P(('Valid until ' if en else 'Gyldigt til ')+expiry.strftime('%d.%m.%Y')),
 ]
 # Keep the original grey Atea logo unchanged; center the independent mission text beneath it.
 slogan=Table([[P('We build the future with IT' if en else 'Vi bygger Danmark med it','ASlogan')]],colWidths=[145],hAlign='LEFT')
 slogan.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),green),('LEFTPADDING',(0,0),(-1,-1),4),('RIGHTPADDING',(0,0),(-1,-1),4),('TOPPADDING',(0,0),(-1,-1),4),('BOTTOMPADDING',(0,0),(-1,-1),4)]))
 brand=Table([[logo],[Spacer(1,9)],[slogan]],colWidths=[145],hAlign='LEFT')
 brand.setStyle(TableStyle([('LEFTPADDING',(0,0),(-1,-1),0),('RIGHTPADDING',(0,0),(-1,-1),0),('TOPPADDING',(0,0),(-1,-1),0),('BOTTOMPADDING',(0,0),(-1,-1),0)]))
 mast=Table([[brand,offer_details]],colWidths=[cw*.66,cw*.34])
 mast.setStyle(TableStyle([('VALIGN',(0,0),(-1,-1),'TOP'),('LEFTPADDING',(0,0),(-1,-1),0),('RIGHTPADDING',(0,0),(-1,-1),5)]))
 story.extend([mast,Spacer(1,22)])
 story.extend([P(quote['name'],'ACustomer'),Spacer(1,19)])
 headers=['Product / serial','Description / service','Qty','Unit price','Total'] if en else ['Produkt / serienr.','Beskrivelse / service','Antal','Enhedspris','Total']
 lh,lv=list_columns(quote,lines,en)   # #89: Prorated List Price og Rabat % – kun når valget er slået til på et Renewal-tilbud
 if lh:headers=headers[:3]+lh+headers[3:]
 data=[[P(x,'AHead') for x in headers]]
 for li,x in enumerate(lines):
  details=[str(x.get('product') or '—')]
  if x.get('serial'):details.append('S/N: '+str(x['serial']))
  if x.get('instance'):details.append('Instance: '+str(x['instance']))
  sub=x.get('subscription_id') or x.get('sub_id')
  if sub:details.append('Subscription ID: '+str(sub))
  desc=[str(x.get('description') or ''),service_label(x),(excel_date(x.get('start')) or '—')+' – '+(excel_date(x.get('end')) or '—')]
  qty=D(str(x.get('qty') or 1));amount=money(x.get('sales_currency',x.get('sales_dkk',0)))
  row=[Paragraph('<br/>'.join(escape(z) for z in details),st['ASmall']),Paragraph('<br/>'.join(escape(z) for z in desc),st['ASmall']),P(x.get('qty') or 1)]
  if lh:
   lp,dc=lv[li]
   row+=[P(fmt(lp) if lp is not None else '—','ARight'),P((fmt(dc)+' %') if dc is not None else '—','ARight')]
  row+=[P(fmt(amount/qty) if qty>0 else '—','ARight'),P(fmt(amount),'ARight')]
  data.append(row)
 widths=[cw*.22,cw*.25,cw*.06,cw*.13,cw*.08,cw*.13,cw*.13] if lh else [cw*.29,cw*.35,cw*.08,cw*.14,cw*.14]
 tbl=Table(data,colWidths=widths,repeatRows=1,hAlign='LEFT')
 tbl.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),pale),('ROWBACKGROUNDS',(0,1),(-1,-1),[colors.white,colors.HexColor(A.GREY_25)]),('VALIGN',(0,0),(-1,-1),'TOP'),('TOPPADDING',(0,0),(-1,-1),9),('BOTTOMPADDING',(0,0),(-1,-1),9),('LINEBELOW',(0,0),(-1,0),.8,colors.HexColor(A.GREY_200)),('LINEBELOW',(0,1),(-1,-1),.4,colors.HexColor(A.GREY_100))]));story.extend([tbl,Spacer(1,8)])
 bar=Table([[P('TOTAL EKSKL. MOMS' if not en else 'TOTAL EXCL. VAT','AWhite'),P(cur+' '+fmt(total),'ATotal')]],colWidths=[cw*.6,cw*.4]);bar.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),green),('TOPPADDING',(0,0),(-1,-1),10),('BOTTOMPADDING',(0,0),(-1,-1),10)]));story.extend([bar,Spacer(1,16)])
 story.extend([P('Levering og betingelser' if not en else 'Delivery and terms','AHead'),Spacer(1,7),P('• Alle priser er ekskl. moms.' if not en else '• All prices exclude VAT.'),P('• Tilbuddet er gyldigt til '+expiry.strftime('%d.%m.%Y') if not en else '• Offer valid until '+expiry.strftime('%d.%m.%Y')),P('• Der tages forbehold for fejl og prisændringer.' if not en else '• Subject to errors and price changes.')])
 doc.build(story,onFirstPage=footer,onLaterPages=footer)
 return out.getvalue()

def scoped_args(args,owner=None):
 """v1.15.0: Kundekartotek → Service/Licenser/Subscriptions for én koncern (group) eller ét selskab (entity).
 Interne nøgler (_scope/_subs) kan aldrig sættes fra URL'en.
 #295 (A2, review AFL-300-3): kundekortet på Navision-debitorer afgrænses KUN med nøglen 'kk' fra /api/kundekort/card – bundet
 til login-sessionen (owner) og kortets koncern. En koncern i URL'en (group=DEB:…) bruges aldrig; entity skal være kortets egen."""
 import koncern
 args={k:v for k,v in args.items() if not str(k).startswith('_')}
 if args.get('kk'):
  import kundekort
  ent=str(args.get('entity',''))
  sc=kundekort.scope_from_key(DB,owner,args['kk'],ent[4:] if ent.startswith('DEB:') else '')
  args['_scope']=sc;args['_subs']=sc['subs']
 elif str(args.get('group','')).startswith('DEB:'):
  raise ValueError('Kundekortet kan ikke afgrænses fra adressen. Åbn kundekortet igen.')
 elif args.get('group'):
  sc=koncern.scope(DB,args['group'],args.get('entity',''))
  args['_scope']=sc;args['_subs']=sc['subs']
 return args

class Handler(BaseHTTPRequestHandler):
 _rev0=None
 _hold=False
 # Fejlretning (flaky qs_214_ui_test, PR #352): en POST-rute svarer ofte inde i `with sqlite3.connect(DB) as c:` – altså FØR
 # ændringen er gemt (commit sker, når blokken forlades). Kom browserens/testens næste forespørgsel ind imellem, fik den de
 # gamle data. Under en POST holdes svaret derfor tilbage og sendes først, når ruten er helt færdig (do_POST). Et senere svar
 # (fx fejlbeskeden ved en undtagelse, der ruller ændringen tilbage) erstatter det tilbageholdte.
 def respond(self,code,obj):
  if self._hold:self._held=(code,obj);return
  self._send(code,obj)
 def _send(self,code,obj):
  b=json.dumps(obj,ensure_ascii=False).encode();self.send_response(code);self.send_header('Content-Type','application/json; charset=utf-8');self.send_header('Content-Length',str(len(b)))
  # #222 del 2 (review AFL-224-2): ændringsnummeret, hvis intet blev gemt i databasen, mens svaret blev beregnet; ellers 'x'
  # (passer aldrig). "Alle" sammenligner det for hver bid og henter listen forfra, hvis databasen er ændret imellem.
  if self._rev0 is not None:r=data_rev();self.send_header('X-CRM-Rev',str(self._rev0) if r==self._rev0 else 'x')
  self.end_headers();self.wfile.write(b)
 def client_alive(self):
  """#292: venter browseren stadig på svaret? Når hele forespørgslen er læst, sender browseren intet, før svaret kommer –
  kan forbindelsen læses, og giver den ingen data, er den lukket (annulleret, ny fil, fanen lukket)."""
  import select,socket
  try:
   r,_,_=select.select([self.connection],[],[],0)
   if not r:return True
   return bool(self.connection.recv(1,socket.MSG_PEEK))
  except (OSError,ValueError):return False
 def guard(self,need_token):
  """Reject requests that do not come from the program's own page (v1.11.6)."""
  host=(self.headers.get('Host') or '').strip().lower()
  origin=(self.headers.get('Origin') or '').strip().lower()
  reason=''
  if host not in ALLOWED_HOSTS:reason='ukendt Host'
  elif origin and origin not in ALLOWED_ORIGINS:reason='fremmed Origin'
  elif need_token and not hmac.compare_digest(self.headers.get('X-CRM-Token') or '',API_TOKEN):reason='manglende/forkert sikkerhedsnøgle'
  if not reason:return True
  logging.warning('Security: blocked %s %s (%s)',self.command,urlparse(self.path).path[:80],reason)
  self.respond(403,{'error':'Forespørgslen blev afvist af sikkerhedskontrollen. Genindlæs siden (F5) – programmet kan være genstartet.'})
  return False
 def do_OPTIONS(self):
  # No cross-origin access is ever allowed.
  if not self.guard(False):return
  self.send_response(405);self.send_header('Content-Length','0');self.end_headers()
 def do_GET(self):
  try:self._get()
  except Exception as exc:
   log_failure(urlparse(self.path).path,exc)
   try:self.respond(503,{'error':DB_BUSY_TEXT,'busy':True}) if db_busy(exc) else self.respond(500,{'error':'Der opstod en fejl. Detaljer er skrevet i Systemloggen.'})
   except Exception:pass
 def _get(self):
  p=urlparse(self.path).path
  self._rev0=data_rev() if p.startswith('/api/') else None   # #222 del 2: ændringsnummer FØR data læses (se respond)
  self._sess=None;users.bind(None)   # #183: intet arves fra en tidligere forespørgsel på samme forbindelse
  if not self.guard(False):return
  # #183: kun login-siden og dens filer (Atea-styling, skrifttyper, logoer) må hentes uden login. Alt andet – også '/'
  # med programmets kode – kræver en gyldig session. Uden session viser '/' login-siden.
  if p in ('/atea-logo.png','/cisco-logo.png') or p in ASSETS:pass
  elif p=='/':
   if not self.session(allow_temp=True) or self._sess['temp']:self.login_page();return
  elif not self.need_session():return
  self.actor_context()
  if p=='/api/settings/proxy':self.respond(200,{'proxy':fx_net.get_proxy(DB)});return
  if p=='/api/backups':self.respond(200,backup_list());return
  if p in ('/atea-logo.png','/cisco-logo.png'):
   b=(ROOT/p.lstrip('/')).read_bytes();self.send_response(200);self.send_header('Content-Type','image/png');self.send_header('Content-Length',str(len(b)));self.end_headers();self.wfile.write(b);return
  if p in ASSETS:
   f=ROOT/p.lstrip('/')
   if not f.is_file():self.respond(404,{'error':'Designfil mangler: '+p});return
   b=f.read_bytes();self.send_response(200);self.send_header('Content-Type',ASSETS[p]);self.send_header('Content-Length',str(len(b)))
   self.send_header('X-Content-Type-Options','nosniff');self.send_header('Cache-Control','no-cache');self.end_headers();self.wfile.write(b);return
  if p=='/':
   b=(ROOT/'index.html').read_bytes().replace(b'__CRM_TOKEN__',API_TOKEN.encode('ascii')).replace(b'__CRM_VERSION__',VERSION.encode('ascii'))
   b=b.replace(b'__CRM_SESSION__',auth.html_json(self.session_info()).encode('ascii'))   # HTML-sikker (navne kan indeholde "</script>")   # #183: hvem der er logget ind (fra serveren)
   # v1.24.0: de fælles statuskategorier (statuses.py) sendes med til siden, så brugerfladen bruger samme liste som serveren
   b=b.replace(b'__CRM_STATUS_CATEGORIES__',json.dumps({'booked':statuses.BOOKED_STATUSES,'declined':statuses.DECLINED_STATUSES,
      'in_progress':statuses.IN_PROGRESS_STATUSES,'labels':statuses.LABELS},ensure_ascii=True).encode('ascii'))
   self.send_response(200);self.send_header('Content-Type','text/html; charset=utf-8');self.send_header('Cache-Control','no-store')
   # Do not allow other websites to show the program inside a frame.
   self.send_header('X-Frame-Options','DENY');self.send_header('Content-Security-Policy',"frame-ancestors 'none'")
   self.send_header('Content-Length',str(len(b)));self.end_headers();self.wfile.write(b)
  elif p=='/api/fx/markup':
   self.respond(200,{'markup':fx_net.get_markup(DB)});return
  elif p=='/api/fx/latest':
   try:self.respond(200,with_markup(latest_ecb_rates(),fx_net.get_markup(DB)))
   except Exception as exc:
    logging.warning('ECB reference rate lookup failed: %s: %s',type(exc).__name__,str(exc)[:180])
    self.respond(503,{'error':'Kursen kunne ikke hentes automatisk. Brug Indstillinger → Valutakurser → Test forbindelse for at se årsagen, eller angiv en kontrolleret manuel kurs.'})
  elif p=='/api/diagnostics':
   import platform
   # Intentionally excludes customer and quote content.
   lines=LOG.read_text(encoding='utf-8',errors='replace').splitlines()[-200:] if LOG.exists() else []
   payload={'version':VERSION,'platform':platform.system(),'python':platform.python_version(),'events':lines}
   blob=json.dumps(payload,ensure_ascii=False,indent=2).encode('utf-8')
   self.send_response(200);self.send_header('Content-Type','application/json; charset=utf-8');self.send_header('Content-Disposition','attachment; filename="Cisco_Renewals_Diagnostics_v'+VERSION+'.json"');self.send_header('Content-Length',str(len(blob)));self.end_headers();self.wfile.write(blob)
  elif p=='/api/ea':
   from urllib.parse import parse_qs
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   self.respond(200,ea_finder.opportunities(DB,args.get('owner',''),args.get('q','')));return
  elif p=='/api/pmc/customer-summary':
   from urllib.parse import parse_qs
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   self.respond(200,ea_finder.customer_summary(DB,args.get('customer','')));return
  elif p=='/api/pmc/ask':
   from urllib.parse import parse_qs
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   try:self.respond(200,pmc_assistant.ask(DB,args.get('question',''),args.get('owner','')) )
   except ValueError as e:self.respond(400,{'error':str(e)})
   return
  elif p in ('/api/renewal','/api/renewal/values','/api/renewal/export','/api/renewal/numbers','/api/renewal/facets'):
   from urllib.parse import parse_qs,quote
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   args['me']=self.profile_name() or ''   # v1.39.3 (#146): "Min arbejdsliste" – profilen sættes af serveren, ikke browseren
   args['_gpl']=self.gpl_ok()   # #347 (K7): listeprisen kun med Se på Fornyelsesoverblik – sættes af serveren, aldrig fra adressen
   try:
    if p=='/api/renewal':self.respond(200,renewal.search(DB,args));return
    if p=='/api/renewal/facets':self.respond(200,renewal.facets(DB,args));return   # v1.39.3 (#146): antal i filterpanelet
    if p=='/api/renewal/values':self.respond(200,renewal.column_values(DB,args));return
    if p=='/api/renewal/numbers':self.respond(200,renewal.numbers_for(DB,args,args.get('kind','instance')));return   # v1.27.0 (#42)
    payload=renewal.export_xlsx(DB,args)
   except ValueError as e:self.respond(400,{'error':str(e)});return
   self.alog('export','export','fornyelsesoverblik',ref='Fornyelsesoverblik (Excel)',details={'filtre':{k:str(v)[:80] for k,v in args.items() if not str(k).startswith('_') and k!='me' and v}})   # v1.30.0
   name='Fornyelsesoverblik_'+datetime.date.today().isoformat()+'.xlsx'
   self.send_response(200);self.send_header('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');self.send_header('Content-Disposition',f'attachment; filename="{name}"');self.send_header('Content-Length',str(len(payload)));self.end_headers();self.wfile.write(payload);return
  elif p=='/api/notifications':   # #64: klokken på Min side (egne + "Uden ansvarlig"; kun det profilen må se)
   try:self.respond(200,deadlines.listing(DB,self.profile_name()))
   except ValueError as e:self.respond(400,{'error':str(e)})
   return
  elif p=='/api/baskets/quote-source':   # #75 PR B: linjer til "Opret tilbud fra gentegningskladde" (skriver intet)
   from urllib.parse import parse_qs
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   try:
    self.need('renewal','view');self.need('quotes_renewal')
    self.respond(200,basket_compare.quote_source(DB,int(args.get('id','0') or 0)));return
   except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True});return
   except baskets.Conflict as e:self.respond(409,{'error':str(e),**getattr(e,'data',{})});return
   except ValueError as e:self.respond(400,{'error':str(e)});return
  elif p in ('/api/baskets','/api/baskets/detail','/api/baskets/open'):   # v1.31.0 (#59): fornyelseskurve – se-ret til Fornyelsesoverblikket
   from urllib.parse import parse_qs
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   try:
    self.need('renewal','view')
    if p=='/api/baskets':self.respond(200,baskets.listing(DB,args));return
    if p=='/api/baskets/open':self.respond(200,{'baskets':baskets.open_for_dialog(DB)});return
    self.respond(200,baskets.detail(DB,int(args.get('id','0') or 0)));return
   except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True});return
   except ValueError as e:self.respond(400,{'error':str(e)});return
  elif p=='/api/qs/parts':   # #253 (designspec 8): delrækkerne bag en samlet QS-linje – se-ret til Fornyelsesoverblikket; kun læsning
   from urllib.parse import parse_qs
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   try:
    self.need('renewal','view')
    self.respond(200,qs.line_parts(DB,args.get('id','')));return
   except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True});return
   except ValueError as e:self.respond(400,{'error':str(e)});return
  elif p in ('/api/qs/lines','/api/qs/values'):   # #214: QS-listen – se-ret til Fornyelsesoverblikket (liste, filterværdier og antal)
   from urllib.parse import parse_qs
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   try:
    self.need('renewal','view')
    self.respond(200,qs.list_lines(DB,args) if p=='/api/qs/lines' else qs.list_values(DB,args));return
   except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True});return
   except ValueError as e:self.respond(400,{'error':str(e)});return
  elif p=='/api/qs/groups':   # #253/#254: "Vis 25 grupper mere" i QS-forhåndsvisningen – kun administrator (som forhåndsvisningen); kun læsning
   from urllib.parse import parse_qs
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   try:
    self.need_admin()
    self.respond(200,qs.stage_groups(DB,args.get('token',''),args.get('kind',''),int(args.get('offset','0') or 0)));return
   except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True});return
   except qs.Gone as e:self.respond(410,{'error':str(e),'stale':True});return
   except ValueError as e:self.respond(400,{'error':str(e)});return
  elif p in ('/api/qs/overview','/api/qs/line'):   # #66: QS-data – se-ret til Fornyelsesoverblikket
   from urllib.parse import parse_qs
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   try:
    self.need('renewal','view')
    if p=='/api/qs/line':self.respond(200,qs.line_info(DB,args.get('ident','')));return
    self.respond(200,qs.overview(DB,args.get('state',''),args.get('q',''),int(args.get('offset','0') or 0)));return
   except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True});return
   except ValueError as e:self.respond(400,{'error':str(e)});return
  elif p=='/api/renewal/cisco-link':   # #257 del 2: "Fornyelse hos Cisco" i linjens historik – se-ret til Fornyelsesoverblikket
   from urllib.parse import parse_qs
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   try:
    self.need('renewal','view')
    self.respond(200,renewal.cisco_link_info(DB,args.get('ident','')));return
   except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True});return
  elif p=='/api/renewal/threshold':
   with sqlite3.connect(DB) as c:
    renewal.setup(DB);self.respond(200,{'threshold':renewal.threshold(c),'currency':renewal.currency(c),'switch_date':renewal.switch_date(c),'active':renewal.active(c)});return
  elif p=='/api/recon':
   with sqlite3.connect(DB) as c:mapping,_=home._employees(c)
   r=recon.report(DB,lambda v:mapping.get(str(v or '').strip().casefold(),str(v or '').strip()))
   self.respond(200,r|{'text':recon.as_text(r)});return
  elif p=='/api/find':
   from urllib.parse import parse_qs
   try:self.respond(200,finder.find(DB,parse_qs(urlparse(self.path).query).get('q',[''])[0][:120]))
   except ValueError as e:self.respond(400,{'error':str(e)})
   return
  elif p=='/api/find/serviceforslag':   # #348 (K5): serviceforslag til en udækket enhed – kun visning; priser kun med Se på Fornyelsesoverblik (K7)
   from urllib.parse import parse_qs
   a={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   self.respond(200,stp.suggestions(DB,str(a.get('product',''))[:80],str(a.get('antal',''))[:20],prices=self.gpl_ok()));return
  elif p in ('/api/koncern','/api/koncern/detail','/api/koncern/unlinked'):
   from urllib.parse import parse_qs
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   try:
    if p=='/api/koncern':self.respond(200,koncern.list_groups(DB,args.get('q','')))
    elif p=='/api/koncern/unlinked':self.respond(200,koncern.unlinked(DB))
    else:
     res=koncern.detail(DB,args.get('key',''))
     res['kundematch']['pending']=debitors.pending_for_group(DB,res['key'])   # #230: "n debitorer i Kundematch ligner måske denne kunde"
     self.respond(200,res)
   except ValueError as e:self.respond(400,{'error':str(e)})
   return
  elif p in ('/api/kundekort','/api/kundekort/uden','/api/kundekort/struktur','/api/kundekort/subs','/api/kundekort/list','/api/kundekort/card',
             '/api/kundekort/lines','/api/kundekort/options'):   # #295: Se på Kundekartotek; kun aflæsning (A2: liste, kort, linjer, søgefelter)
   from urllib.parse import parse_qs
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   with sqlite3.connect(DB) as c:
    nm=self.profile_name()
    if not users.can(c,nm,'customers','view'):self.respond(403,{'error':'Kundekortet kræver Se-adgang til Kundekartotek.','forbidden':True});return
    can_edit=users.can(c,nm,'koncern','edit') and not (self._sess and self._sess.get('view'))
   try:
    if p=='/api/kundekort/list':
     try:offset=max(0,int(args.get('offset') or 0))
     except ValueError:offset=0
     res=kundekort.list_cards(DB,args.get('q','')[:200],args.get('sug')=='1',offset,colfilter.page_limit(args,100))
    elif p=='/api/kundekort/card':
     res=kundekort.card_detail(DB,args.get('key','')[:40])
     res['scope_key']=kundekort.open_scope(auth.cookie_sid(self.headers),res['key'])   # review AFL-300-3: fanernes afgrænsning kun via denne nøgle
    elif p=='/api/kundekort/lines':res=kundekort.row_lines(DB,args.get('no','')[:40],10 if args.get('all')!='1' else 100000)
    elif p=='/api/kundekort/options':res=kundekort.debitor_options(DB,args.get('q','')[:200])
    else:res=None
   except ValueError as e:self.respond(400,{'error':str(e)});return
   if res is not None:
    with sqlite3.connect(DB) as c:
     res['can_contacts']=users.can(c,nm,'customers','edit') and not (self._sess and self._sess.get('view'))
     res['can_subs']=users.can(c,nm,'subs','view');res['can_renewal']=users.can(c,nm,'renewal','view')
    res['can_edit']=bool(can_edit);self.respond(200,res);return
   if p=='/api/kundekort':res=kundekort.cards(DB,args.get('q','')[:200])
   elif p=='/api/kundekort/uden':res=kundekort.uden_debitor(DB)
   elif p=='/api/kundekort/struktur':res=kundekort.struktur(DB)
   else:
    with sqlite3.connect(DB) as c:res={'subs':list(kundekort.subs(c).values())}
   res['can_edit']=bool(can_edit);self.respond(200,res);return
  elif p in ('/api/kundematch','/api/kundematch/count'):   # #230: se = Se på Kundekartotek; afgøre kræver Koncernstruktur (rette)
   from urllib.parse import parse_qs
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   with sqlite3.connect(DB) as c:
    nm=self.profile_name()
    if not users.can(c,nm,'customers','view'):self.respond(403,{'error':'Kundematch kræver Se-adgang til Kundekartotek.','forbidden':True});return
    can_decide=users.can(c,nm,'koncern','edit') and not (self._sess and self._sess.get('view'))
   if p=='/api/kundematch/count':self.respond(200,{'pending':debitors.pending_total(DB)});return
   tab=args.get('tab','pending');tab=tab if tab in ('pending','done','rejected') else 'pending'
   try:offset=max(0,int(args.get('offset') or 0))
   except ValueError:offset=0
   res=debitors.report(DB,tab,args.get('q','')[:200],offset,colfilter.page_limit(args,100),args.get('group','')[:200])
   res['can_decide']=bool(can_decide);self.respond(200,res);return
  elif p=='/api/flere-ansvarlige':   # #235: kun aflæsning; Se på Fornyelsesoverblik. Rettelse kun med #229's funktion (Se og rette, FUNC_POST)
   from urllib.parse import parse_qs
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   with sqlite3.connect(DB) as c:
    nm=self.profile_name()
    if not users.can(c,nm,'renewal','view'):self.respond(403,{'error':'Kontrollen kræver Se-adgang til Fornyelsesoverblik.','forbidden':True});return
    can_edit=users.can(c,nm,'renewal','edit') and not (self._sess and self._sess.get('view'))
   try:offset=max(0,int(args.get('offset') or 0))
   except ValueError:offset=0
   res=flere_ansvarlige.report(DB,args.get('q','')[:200],offset,colfilter.page_limit(args,100))
   res['can_edit']=bool(can_edit);self.respond(200,res);return
  elif p=='/api/customers':
   from urllib.parse import parse_qs
   args=parse_qs(urlparse(self.path).query)
   self.respond(200,customers.list_customers(DB,args.get('q',[''])[0]));return
  elif p=='/api/customers/360':
   from urllib.parse import parse_qs
   args=parse_qs(urlparse(self.path).query)
   try:self.respond(200,customer360.overview(DB,args.get('name',[''])[0],args.get('unquoted',['0'])[0]=='1'))
   except ValueError as e:self.respond(400,{'error':str(e)})
   return
  elif p=='/api/customers/360/export':
   from urllib.parse import parse_qs
   args=parse_qs(urlparse(self.path).query)
   tab=args.get('tab',['pmc'])[0]
   if tab not in ('pmc','subscriptions'):self.respond(400,{'error':'Ukendt fane'});return
   try:
    data=customer360.overview(DB,args.get('name',[''])[0],args.get('unquoted',['0'])[0]=='1')
    payload=customer360.excel_export(data,tab)
   except ValueError as e:self.respond(400,{'error':str(e)});return
   self.alog('export','export','kundeoverblik',ref='Kundeoverblik – '+tab,customer=args.get('name',[''])[0][:160])   # v1.30.0
   filename='Kundeoverblik_'+tab+'.xlsx'
   self.send_response(200);self.send_header('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');self.send_header('Content-Disposition',f'attachment; filename="{filename}"');self.send_header('Content-Length',str(len(payload)));self.end_headers();self.wfile.write(payload);return
  elif p=='/api/customers/detail':
   from urllib.parse import parse_qs
   args=parse_qs(urlparse(self.path).query)
   self.respond(200,customers.detail(DB,args.get('name',[''])[0]));return
  elif p=='/api/me':   # v1.25.0: profil, team og flueben · #183: profilen kommer fra login-sessionen
   with sqlite3.connect(DB) as c:self.respond(200,users.me(c,self.profile_name())|{'session':self.session_info(),'simulation':False})
   return
  elif p=='/api/me/layout':   # #186: profilens layout på Min side (serveren afgør profilen og hvilke kort, den har adgang til)
   from urllib.parse import parse_qs
   page=parse_qs(urlparse(self.path).query).get('page',[''])[0]
   try:
    with sqlite3.connect(DB) as c:
     users.require(c,self.profile_name(),'home');self.respond(200,users.get_layout(c,self.profile_name(),page))
   except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True})
   except ValueError as e:self.respond(400,{'error':str(e)})
   return
  elif p=='/api/me/pagesize':   # #222 del 2: profilens Linjer pr. side pr. liste (serveren afgør profilen)
   with sqlite3.connect(DB) as c:self.respond(200,users.get_pagesizes(c,self.profile_name()))
   return
  elif p=='/api/me/cols':   # #158: profilens kolonnevalg (serveren afgør profilen)
   from urllib.parse import parse_qs
   view=parse_qs(urlparse(self.path).query).get('view',[''])[0]
   with sqlite3.connect(DB) as c:self.respond(200,users.get_cols(c,self.profile_name(),view))
   return
  elif p=='/api/update/status':   # fejlrettelse 22-10-2026: resultatet af den seneste ZIP-opdatering (ingen kundedata)
   try:st=json.loads((ROOT/'update_status.json').read_text(encoding='utf-8'))
   except (OSError,ValueError):st={}
   keep=('time','from','to','state','message','backup','failed_files')
   self.respond(200,{'status':{k:st.get(k) for k in keep if k in st},'version':VERSION,'help_file':(ROOT/'OPDATERING_FEJLEDE_LÆS_MIG.txt').exists(),
                     'mac_update_untested':IS_MAC});return
  elif p=='/api/joke':   # v1.25.1: dagens joke (lokal samling, dansk dato)
   self.respond(200,{'joke':jokes.today()});return
  elif p.startswith('/api/eaa/'):   # v1.26.0 (#32): EA-test – kræver "se" på EA-kunder og muligheder
   from urllib.parse import parse_qs
   q={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   try:
    self.need('ea_accounts','view')
    scope=q.get('scope','real')
    if p=='/api/eaa/cards':self.respond(200,ea_accounts.cards(DB,scope,q.get('me','')));return
    if p=='/api/eaa/items':self.respond(200,ea_accounts.items(DB,q.get('kind',''),[x for x in q.get('ids','').split(',') if x.strip().isdigit()],scope));return
    if p=='/api/eaa/customers':self.respond(200,ea_accounts.list_customers(DB,scope,q.get('q',''),q.get('owner',''),q.get('focus',''),q.get('status',''),q.get('me','')));return
    if p=='/api/eaa/customer':
     with sqlite3.connect(DB) as c0:
      nm=self.profile_name();cv=lambda f:users.can(c0,nm,f,'view')
      flags=dict(can_subs=cv('subs'),can_renewal=cv('renewal'),can_contacts=cv('customers'),   # review af PR #43: tilbud pr. type, kontakter kræver kundekartotek
                 quote_kinds=[k for k,fn in (('renewal','quotes_renewal'),('ea','quotes_ea')) if cv(fn)])
      edit=users.can(c0,nm,'ea_accounts','edit')
     self.respond(200,ea_accounts.detail(DB,int(q.get('id','0') or 0),scope,**flags)|{'can_edit':edit});return
    if p=='/api/eaa/duplicates':self.respond(200,ea_accounts.duplicates(DB,q.get('name',''),scope));return
    if p=='/api/eaa/scopes':self.respond(200,ea_accounts.scopes(DB));return
    self.respond(404,{'error':'Ukendt'});return
   except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True});return
   except ValueError as e:self.respond(400,{'error':str(e)});return
  elif p=='/api/temaer' or p=='/api/temaer/aktivt':   # #275: alle, der er logget ind, kan se temaerne og det aktive tema (T8)
   from urllib.parse import parse_qs
   q={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   with sqlite3.connect(DB) as c:
    admin=bool((users.profile(c,self.profile_name()) or {}).get('is_admin'))
    try:
     if p=='/api/temaer':self.respond(200,temaer.overview(c,temaer.today(),admin and not self._sess['view']))
     else:self.respond(200,temaer.active_view(c,users,self.profile_name(),temaer.today(),q.get('preview') or None,admin and not self._sess['view']))
    except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True})
    except ValueError as e:self.respond(404,{'error':str(e)})
   return
  elif re.fullmatch(r'/api/temaer/billede/(\d+|m-[a-z0-9-]+)/[a-z_]+',p):   # #275 (T3): kun som billede – streng sikkerhedsoverskrift
   _,_,_,_,ref,img=p.split('/')
   with sqlite3.connect(DB) as c:r=temaer.image_blob(c,ref,img)
   if not r:self.respond(404,{'error':'Intet billede'});return
   self.send_response(200);self.send_header('Content-Type',r[0]);self.send_header('Content-Security-Policy',"default-src 'none'; sandbox")
   self.send_header('X-Content-Type-Options','nosniff');self.send_header('Content-Disposition','inline');self.send_header('Cache-Control','no-cache')
   self.send_header('Content-Length',str(len(r[1])));self.end_headers();self.wfile.write(r[1]);return
  elif p=='/api/postman':   # v1.25.1: ugens postmand – synlig for alle profiler og teams
   self.respond(200,postman.current(DB));return
  elif re.fullmatch(r'/api/photo/\d+',p):   # v1.36.1 (#102): profilbillede (samme billede i toplinje, profil og postmandkort)
   with sqlite3.connect(DB) as c:
    try:r=c.execute('SELECT mime,data FROM employee_photos WHERE employee_id=?',(int(p.rsplit('/',1)[-1]),)).fetchone()
    except sqlite3.OperationalError:r=None
   if not r:self.respond(404,{'error':'Intet billede'});return
   self.send_response(200);self.send_header('Content-Type',r[0]);self.send_header('Cache-Control','no-store');self.send_header('Content-Length',str(len(r[1])));self.end_headers();self.wfile.write(r[1]);return
  elif p=='/api/postman/config':
   try:self.need_admin()
   except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True});return
   self.respond(200,postman.config(DB));return
  elif p=='/api/users':   # v1.25.0: Brugeradministration – kun administrator (eller før der findes en administrator)
   try:self.need_admin()
   except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True});return
   with sqlite3.connect(DB) as c:self.respond(200,users.access_list(c))
   return
  elif p=='/api/access':   # v1.36.0 (#55): brugere, teams, roller og undtagelser med effektiv adgang – kun administrator
   try:
    with sqlite3.connect(DB) as c:self.respond(200,users.overview(c,self.profile_name()))
   except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True})
   return
  elif p=='/api/employees':
   self.respond(200,{'employees':employee_list(),'discovered':employee_discovery()});return
  elif p=='/api/employees/responsibilities':   # v1.36.1 (#99): åbne ansvar før deaktivering – kun administrator
   from urllib.parse import parse_qs
   try:
    self.need_admin()
    self.respond(200,employee_responsibilities(int(parse_qs(urlparse(self.path).query).get('id',['0'])[0] or 0)))
   except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True})
   except ValueError as e:self.respond(400,{'error':str(e)})
   return
  elif p=='/api/subscriptions/lines':
   from urllib.parse import parse_qs
   sid=parse_qs(urlparse(self.path).query).get('id',[''])[0]
   self.respond(200,{'lines':subscriptions.details(DB,sid)});return
  elif p=='/api/subscriptions/sheet':
   from urllib.parse import parse_qs
   self.respond(200,subscriptions.sheet(DB,{k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}));return
  elif p=='/api/subscriptions':
   from urllib.parse import parse_qs
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   args['me']=self.profile_name() or ''   # v1.39.4 (#146 Del B): "Mine aftaler" – profilen sættes af serveren, ikke browseren
   try:self.respond(200,subscriptions.search(DB,scoped_args(args,auth.cookie_sid(self.headers))))
   except ValueError as e:self.respond(400,{'error':str(e)})
   return
  elif p in ('/api/ccwr/values','/api/subscriptions/values'):
   from urllib.parse import parse_qs
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   if p=='/api/subscriptions/values':args['me']=self.profile_name() or ''   # v1.39.4: samme afgrænsning som listen
   try:args=scoped_args(args,auth.cookie_sid(self.headers));self.respond(200,ccwr_lines.column_values(DB,self.dk_args(args)) if p=='/api/ccwr/values' else subscriptions.column_values(DB,args))
   except ValueError as e:self.respond(400,{'error':str(e)})
   return
  elif p=='/api/datakontrol':   # #208: kun aflæsning; kun kontroller og tal fra moduler, profilen må se
   from urllib.parse import parse_qs
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   allow=self.dk_allow()
   if not any(allow.values()):self.respond(403,{'error':'Datakontrollen kræver Se-adgang til Fornyelsesoverblik eller Subscriptions.','forbidden':True});return
   self.respond(200,datakontrol.report(DB,allow,refresh=args.get('refresh')=='1'));return
  elif p=='/api/ccwr':
   from urllib.parse import parse_qs
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   try:
    args=scoped_args(args,auth.cookie_sid(self.headers))
    args['_gpl']=self.gpl_ok()   # #347 (K7): listeprisen kun med Se på Fornyelsesoverblik (fx ikke via Kundekartoteket alene) – efter scoped_args, som fjerner interne nøgler fra adressen
    self.respond(200,ccwr_lines.search(DB,self.dk_args(args)))
   except ValueError as e:self.respond(400,{'error':str(e)})
   return
  elif p in ('/api/ea2/kam','/api/ea2/kam-mail'):
   from urllib.parse import parse_qs, quote
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   author=str(args.get('from',''))[:120]
   try:
    if p=='/api/ea2/kam-mail':
     m=kam.mail(DB,args.get('key',''),author);fun.log_activity(DB,author,'kam_mail',args.get('key',''));self.respond(200,m);return
    name,payload=kam.package(DB,args.get('key',''),author)
    fun.log_activity(DB,author,'kam_xlsx',args.get('key',''))
   except ValueError as e:self.respond(400,{'error':str(e)});return
   self.alog('export','export','kam-pakke',ref='KAM-pakke',customer=str(args.get('key',''))[:160])   # v1.30.0
   ascii_name=re.sub(r'[^A-Za-z0-9._-]+','_',name)
   self.send_response(200);self.send_header('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');self.send_header('Content-Disposition',f"attachment; filename=\"{ascii_name}\"; filename*=UTF-8''{quote(name)}");self.send_header('Content-Length',str(len(payload)));self.end_headers();self.wfile.write(payload);return
  elif p in ('/api/ea2','/api/ea2/customer','/api/ea2/export'):
   from urllib.parse import parse_qs
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   try:
    if p=='/api/ea2':self.respond(200,ea_engine.opportunities(DB,args));return
    if p=='/api/ea2/customer':self.respond(200,ea_engine.customer_detail(DB,args.get('key','')));return
    payload=ea_engine.export_xlsx(DB,args)
   except ValueError as e:self.respond(400,{'error':str(e)});return
   self.alog('export','export','ea-kandidater',ref='EA-kandidater (Excel)',details={'filtre':{k:str(v)[:80] for k,v in args.items() if not str(k).startswith('_') and v}})   # v1.30.0
   name='EA-kandidater_'+datetime.date.today().isoformat()+'.xlsx'
   self.send_response(200);self.send_header('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');self.send_header('Content-Disposition',f'attachment; filename="{name}"');self.send_header('Content-Length',str(len(payload)));self.end_headers();self.wfile.write(payload);return
  elif p=='/api/home':
   from urllib.parse import parse_qs
   try:
    with sqlite3.connect(DB) as c0:allow=users.home_allow(c0,self.profile_name())   # v1.25.0: kun kort, profilen må se · #183: profilen fra login
   except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True});return
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   if args.get('me'):args['me']=self.profile_name()   # #183: "Mine tal" er altid den indloggede (eller viste) medarbejder – aldrig et navn fra browseren
   self.respond(200,home.overview(DB,args,allow=allow));return
  elif p=='/api/home/fun-basis':   # #222 del 3: grundlaget bag én deltagers resultat i konkurrencen – kun aflæsning
   from urllib.parse import parse_qs
   try:
    with sqlite3.connect(DB) as c0:allow=users.home_allow(c0,self.profile_name())
    args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
    self.respond(200,home.fun_basis(DB,args,allow=allow))
   except (users.Forbidden,PermissionError) as e:self.respond(403,{'error':str(e),'forbidden':True})
   except ValueError as e:self.respond(400,{'error':str(e)})
   return
  elif p=='/api/home/prisstigning':   # #329: "Grundlaget for <kunde>" bag kortet Cisco-prisstigning – kun aflæsning, ingen priser
   from urllib.parse import parse_qs
   try:
    with sqlite3.connect(DB) as c0:allow=users.home_allow(c0,self.profile_name())
    if allow is not None and 'renewal' not in allow:raise PermissionError('Kortet kræver Se-adgang til Fornyelsesoverblik.')
    args={k:v[0] for k,v in parse_qs(urlparse(self.path).query,keep_blank_values=True).items()}
    self.respond(200,prisstigning.basis(DB,args.get('key',''),self.profile_name() if args.get('me') else '',frm=args.get('from'),to=args.get('to')))   # #336: kortets periode
   except (users.Forbidden,PermissionError) as e:self.respond(403,{'error':str(e),'forbidden':True})
   except LookupError as e:self.respond(404,{'error':str(e)})
   except prisstigning.PeriodError as e:self.respond(400,{'error':str(e),'field':e.field})
   except ValueError as e:self.respond(400,{'error':str(e)})
   return
  elif p=='/api/home/prisstigning-kort':   # #336: kortet Cisco-prisstigning for en valgt periode (kun på siden) – kun aflæsning, ingen priser
   from urllib.parse import parse_qs
   try:
    with sqlite3.connect(DB) as c0:allow=users.home_allow(c0,self.profile_name());new=renewal.active(c0)
    if allow is not None and 'renewal' not in allow:raise PermissionError('Kortet kræver Se-adgang til Fornyelsesoverblik.')
    if not new:raise PermissionError('Kortet bruger Fornyelsesoverblikket som kilde.')
    args={k:v[0] for k,v in parse_qs(urlparse(self.path).query,keep_blank_values=True).items()}
    self.respond(200,prisstigning.card(DB,self.profile_name() if args.get('me') else '',frm=args.get('from',''),to=args.get('to','')))
   except (users.Forbidden,PermissionError) as e:self.respond(403,{'error':str(e),'forbidden':True})
   except prisstigning.PeriodError as e:self.respond(400,{'error':str(e),'field':e.field})
   return
  elif p=='/api/prisliste':   # #329: den aktive prislistes oplysninger (ingen priser)
   self.respond(200,prisstigning.status(DB));return
  elif p=='/api/gpl/info':   # #347: Ciscos listeprisers dato og alder ("Sådan regnes tallene") – Se på Fornyelsesoverblik, ingen priser
   try:self.need('renewal','view')
   except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True});return
   self.respond(200,gpl.info(DB));return
  elif p in ('/api/stp','/api/stp/fremdrift'):   # #348: kassen Service til produkt – kun administrator (også under "Se som …"), ingen priser
   try:self.need_admin()
   except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True});return
   if p=='/api/stp/fremdrift':
    pr=gpl.progress();self.respond(200,pr if pr.get('box')=='stp' else {});return
   self.respond(200,stp.status(DB));return
  elif p in ('/api/gpl','/api/gpl/fremdrift','/api/gpl/mangler'):   # #347 (K7): fanen Prisliste – kun administrator (også under "Se som …")
   try:self.need_admin()
   except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True});return
   if p=='/api/gpl/fremdrift':self.respond(200,gpl.progress());return
   if p=='/api/gpl/mangler':self.respond(200,gpl.missing(DB));return
   self.respond(200,gpl.status(DB));return
  elif p=='/api/datasources':
   self.respond(200,ccwr_lines.sources(DB));return
  elif p=='/api/pmc/values':
   from urllib.parse import parse_qs
   try:self.respond(200,pmc.column_values(DB,self.dk_args({k:v[0] for k,v in parse_qs(urlparse(self.path).query).items() if not str(k).startswith('_')},'pmc')))
   except ValueError as e:self.respond(400,{'error':str(e)})
   return
  elif p=='/api/pmc':
   from urllib.parse import parse_qs
   filters={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items() if not str(k).startswith('_')}
   try:self.respond(200,pmc.search(DB,self.dk_args(filters,'pmc')))
   except ValueError as e:self.respond(400,{'error':str(e)})
   return
  elif re.fullmatch(r'/api/quotes/\d+',p):
   qid=int(p.rsplit('/',1)[-1])
   with sqlite3.connect(DB) as c:
    c.row_factory=sqlite3.Row; row=c.execute('SELECT * FROM quotes WHERE id=?',(qid,)).fetchone()
   if not row:self.respond(404,{'error':'Tilbud ikke fundet'});return
   with sqlite3.connect(DB) as c:
    events=[{'previous_owner':e[0], 'new_owner':e[1], 'changed_at':e[2]} for e in c.execute('SELECT previous_owner,new_owner,changed_at FROM owner_events WHERE quote_id=? ORDER BY id DESC',(qid,))]
    try:fx_hist=[dict(zip(('version','at','mode','fx','fx_date','source_rate','markup','source','reason','declared_by'),e)) for e in c.execute(
     "SELECT q.version,e.at,e.mode,e.fx,e.fx_date,e.source_rate,e.markup,e.source,e.reason,e.declared_by FROM quote_fx_events e JOIN quotes q ON q.id=e.quote_id "
     "WHERE q.draft=? AND COALESCE(q.kind,'renewal')=COALESCE(?,'renewal') ORDER BY e.id",(row['draft'],row['kind'] if 'kind' in row.keys() else 'renewal'))]
    except sqlite3.OperationalError:fx_hist=[]
    info=quote_sync.overview_info(c).get(qid,{})   # v1.28.0 (#50): booking, overlap med andre tilbud og historik
    qhist=quote_sync.history(c,qid)
    import locks
    qlocks=locks.quote_locks(c,dict(row)|{'kind':(row['kind'] if 'kind' in row.keys() else '') or 'renewal'})   # #63: låste linjer (gråtones)
    latest_id=c.execute("SELECT id FROM quotes WHERE draft=? AND COALESCE(kind,'renewal')=COALESCE(?,'renewal') AND COALESCE(deleted,0)=0 ORDER BY version DESC LIMIT 1",(row['draft'],row['kind'] if 'kind' in row.keys() else 'renewal')).fetchone()
    qk=(row['kind'] if 'kind' in row.keys() else '') or 'renewal'
    qdl=deadlines.quote_info(c,qk,row['draft'])   # #64: intern behandlingsfrist og hvilken dato den regnes fra
    bnum=c.execute('SELECT number FROM baskets WHERE id=?',(row['basket_id'],)).fetchone() if 'basket_id' in row.keys() and row['basket_id'] else None   # #75 PR B
   self.respond(200,dict(row)|{'basket_number':bnum[0] if bnum else '','lines':json.loads(row['lines']),'owner_events':events,'fx_history':fx_hist,'overlaps':info.get('overlaps',[]),
                'latest':bool(latest_id and latest_id[0]==qid),'quote_history':qhist,'locks':qlocks,
                'cancellable':quote_sync.cancellable(c,dict(row)|{'kind':qk}) if qk=='renewal' else 0,   # #77
                'deadline':qdl});return
  elif re.fullmatch(r'/api/export/(customer|journal|pdf)/\d+',p):
   kind,qid=p.split('/')[3:5]
   with sqlite3.connect(DB) as c:
    c.row_factory=sqlite3.Row;row=c.execute('SELECT * FROM quotes WHERE id=?',(int(qid),)).fetchone()
   if not row:self.respond(404,{'error':'Tilbud ikke fundet'});return
   if kind=='journal' and (row['kind'] if 'kind' in row.keys() else '')=='ea':self.respond(400,{'error':'Cisco EA Team-tilbud har ingen Navision-journal'});return
   try:
    payload=make_pdf(row) if kind=='pdf' else make_xlsx(row,kind)
   except Exception as exc:
    log_failure(p,exc)
    # v1.24.2: tippet om PDF-installation vises kun ved PDF-eksport
    self.respond(500 if not isinstance(exc,ValueError) else 400,{'error':'Eksport fejlede: '+(DB_BUSY_TEXT if db_busy(exc) else str(exc)),'hint':f'Kør {PDF_INSTALLER} ved manglende reportlab, og genstart programmet.' if kind=='pdf' else ''})
    return
   self.alog('export','quote',f"{(row['kind'] if 'kind' in row.keys() else '') or 'renewal'}:{row['draft']}",ref=f"{row['draft']} v{row['version']}",customer=row['name'] or '',
             details={'eksport':{'pdf':'Kundetilbud (PDF)','customer':'Kundetilbud (Excel)','journal':'Navision-journal'}[kind],'quote_id':int(qid),
                      'med listepris og rabat':'ja' if kind in ('pdf','customer') and quote_show_list(row) else 'nej'})   # v1.30.0 · #89 (rettet 26-10-2026)
   filename=clean_name(row['draft'])+('_'+clean_name(row['name']) if kind in ('pdf','customer') and row['name'] else '')+('_Kundetilbud.pdf' if kind=='pdf' else '_Kundetilbud.xlsx' if kind=='customer' else '_Journal.xlsx')
   self.send_response(200);self.send_header('Content-Type','application/pdf' if kind=='pdf' else 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');self.send_header('Content-Disposition',f'attachment; filename="{filename}"');self.send_header('Content-Length',str(len(payload)));self.end_headers();self.wfile.write(payload);return
  elif p in ('/api/activity','/api/activity/log','/api/activity/verify'):
   # v1.30.0: aktivitetsloggen. Historik på én enhed følger enhedens se-rettighed; hele loggen og kontrollen kun administrator
   # (ejerens beslutning 22-10-2026, #28).
   from urllib.parse import parse_qs
   args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
   try:
    with sqlite3.connect(DB) as c:
     if p!='/api/activity':
      users.require_admin(c,self.profile_name())
      self.respond(200,activity.verify(c) if p=='/api/activity/verify' else activity.search(c,args,int(args.get('limit','500') or 500)));return
     et=str(args.get('type',''));key=str(args.get('key',''))[:300]
     if et not in activity.ENTITY_FUNC:raise ValueError('Ukendt type')
     func=activity.ENTITY_FUNC[et] or ('quotes_ea' if key.startswith('ea:') else 'quotes_renewal')
     users.require(c,self.profile_name(),func,'view')
     items=[(et,key)]
     if et=='line' and str(args.get('pmc_id','')).isdigit():   # samme linje i PMC-arket
      r=c.execute('SELECT customer,product,serial,instance FROM pmc_rows WHERE id=?',(int(args['pmc_id']),)).fetchone()
      if r:items.append(('pmc_line','|'.join(str(v or '') for v in r)))
     self.respond(200,{'rows':activity.entity(c,items),'since':activity.SINCE})
   except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True})
   except ValueError as e:self.respond(400,{'error':str(e)})
   return
  elif p=='/api/autosave':
   with sqlite3.connect(DB) as c:
    row=c.execute('SELECT payload,updated FROM quote_autosave WHERE slot=?',('current',)).fetchone()
   self.respond(200,{'payload':json.loads(row[0]),'updated':row[1]} if row else {'payload':None});return
  elif p=='/api/quotes':
   with sqlite3.connect(DB) as c:
    c.row_factory=sqlite3.Row; q=[dict(x) for x in c.execute('SELECT id,name,draft,dg,fx,fx_date,currency,currency_rate,language,version,created,source,owner,status,archived,deleted,COALESCE(kind,"renewal") AS kind,COALESCE(booked_at,"") AS booked_at,COALESCE(booked_by,"") AS booked_by,COALESCE(reopened_at,"") AS reopened_at,COALESCE(reopened_by,"") AS reopened_by FROM quotes ORDER BY id DESC LIMIT 500')]
    info=quote_sync.overview_info(c)   # v1.28.0 (#50): ⚠ ved samme linjer i andre tilbud; kun nyeste version kan bookes
    latest={}
    for x in c.execute("SELECT COALESCE(kind,'renewal'),draft,MAX(version) FROM quotes WHERE COALESCE(deleted,0)=0 GROUP BY 1,2"):latest[(x[0],x[1])]=x[2]
    dmap=deadlines.quote_map(c);dday=deadlines.today()   # #64
   for x in q:
    x['latest']=not x['deleted'] and latest.get((x['kind'],x['draft']))==x['version']
    drow=dmap.get((x['kind'],x['draft']))   # #64: intern frist (samme for alle versioner af tilbuddet)
    if drow:
     eff=deadlines.effective(drow)
     x['deadline']={'deadline':drow['deadline'],'effective':eff,'start':drow['start'],'start_source':drow['start_source'],
                    'transition_until':drow['transition_until'],'expired':deadlines.expired(eff,dday),'in_transition':deadlines.in_transition(drow),
                    'handling':bool(x['latest']) and deadlines.quote_handling(x)}
    x['overlaps']=info.get(x['id'],{}).get('overlaps',[]) if x['latest'] else []
   self.respond(200,q)
  else:self.respond(404,{'error':'Ikke fundet'})
 # v1.25.0 (issue #6): rettigheder pr. funktion (flueben i Brugeradministration). TESTSIMULERING: profilen kommer fra
 # profilskifteren i browseren og giver ikke reel adgangsbeskyttelse. Før der findes en administrator, er alt åbent som hidtil.
 ADMIN_POST={'/api/update','/api/employees/save','/api/employees/transfer','/api/users/access','/api/access/preview','/api/access/save','/api/subscriptions/import',
             '/api/ccwr/preview','/api/ccwr/confirm','/api/ccwr/cancel','/api/pmc/import','/api/qs/confirm','/api/qs/cancel','/api/renewal/threshold','/api/fx/markup',
             '/api/settings/proxy','/api/backups/now','/api/postman/preview','/api/postman/save','/api/postman/photo',
             '/api/prisliste/kontrol','/api/prisliste/gem','/api/prisliste/eksport',   # #329: Ciscos prisliste · #331: internt Excel-udtræk (kun administrator)
             '/api/gpl/kontrol','/api/gpl/gem','/api/gpl/annuller','/api/gpl/eksport',   # #347 (K7): Ciscos listepriser – import og internt udtræk
             '/api/stp/kontrol','/api/stp/gem','/api/stp/annuller',   # #348: Service til produkt – import (kun administrator)
             '/api/temaer/kontrol','/api/temaer/gem','/api/temaer/indstillinger','/api/temaer/stop','/api/temaer/fjern',   # #275 (T8)
             '/api/eaa/import/preview','/api/eaa/import/confirm','/api/eaa/import/cancel','/api/eaa/demo/load','/api/eaa/demo/clear'}
 GPL_POST=frozenset({'/api/gpl/kontrol','/api/gpl/gem','/api/gpl/annuller','/api/gpl/eksport',   # #347/#348: de eneste adresser til gpl_post
                      '/api/stp/kontrol','/api/stp/gem','/api/stp/annuller'})   # (review AFL-359-2); alle står også i ADMIN_POST
 FUNC_POST={'/api/renewal/edit':'renewal','/api/renewal/owner/preview':'renewal','/api/renewal/owner/save':'renewal','/api/renewal/release-booked':'renewal','/api/renewal/coverage-seen':'renewal','/api/baskets/move':'renewal','/api/baskets/remove':'renewal','/api/baskets/update':'renewal','/api/baskets/close':'renewal','/api/baskets/reopen':'renewal','/api/baskets/extend':'renewal','/api/baskets/compare/preview':'renewal','/api/baskets/compare/confirm':'renewal','/api/pmc/edit':'renewal','/api/pmc/follow':'renewal','/api/subscriptions/edit':'subs',
            '/api/ea/edit':'ea_finder','/api/ea2/edit':'ea_finder','/api/customers/save':'customers','/api/customers/contact':'customers',
            '/api/koncern/save':'customers','/api/koncern/contact':'customers','/api/customers/alias':'koncern','/api/koncern/link':'koncern',
            '/api/koncern/move':'koncern','/api/kundematch/decide':'koncern','/api/kundematch/card':'koncern',   # #230: spec-svar 2
            '/api/kundekort/preview':'koncern','/api/kundekort/act':'koncern',   # #295 (krav 9, 25): Koncernstruktur – rette
            '/api/kundekort/info':'customers','/api/kundekort/contact':'customers','/api/kundekort/alias':'koncern',   # #295 A2 (E2): som /api/koncern/save og /contact
            '/api/eaa/customer/create':'ea_accounts','/api/eaa/customer/update':'ea_accounts','/api/eaa/activity':'ea_accounts',
            '/api/eaa/task':'ea_accounts','/api/eaa/opp':'ea_accounts'}
 # ------------------------------------------------------------------------------------------------ #183 lokal login
 _sess=None
 # Ruter, der må bruges uden login (eller med en startkode-session). Alle er POST med sikkerhedsnøglen.
 AUTH_PUBLIC={'/api/auth/state','/api/auth/login','/api/auth/setup','/api/auth/password','/api/auth/logout'}
 # Under administratorens brugerskift ("Se som …") er alt skrivebeskyttet. Kun disse POST-kald ændrer intet og er tilladt
 # (beregning, Excel af det viste koblingsresultat, kundeportalens visning). Eksport er visning (ejerens beslutning 30-10-2026).
 VIEW_POST_OK={'/api/calculate','/api/link-report/xlsx','/api/hwcalc/xlsx','/api/portal/view','/api/portal/device','/api/portal/users','/api/portal/accounts',
               '/api/portal/login-preview','/api/auth/touch','/api/auth/view-as/stop',
               '/api/kundekort/quote-debitors'}   # #295 A3: kun læsning (advarslen om flere debitorer i tilbuddet)
 def session(self,allow_temp=False):
  """Slå forespørgslens login-session op (cookie). Serveren afgør medarbejder, rolle og rettigheder ved HVERT kald;
  profilnavnet fra browseren bruges ikke."""
  sid=auth.cookie_sid(self.headers)
  try:
   with sqlite3.connect(DB) as c:s=auth.lookup(c,sid)
  except sqlite3.Error:s=None
  if s and s['temp'] and not allow_temp:s=None
  self._sess=s
  v=s and (s['view'] or {'id':s['eid'],'name':s['name']})
  users.bind(v['id'],v['name']) if v else users.bind(None)
  return s
 def need_session(self):
  """Uden gyldig session: 401 uden data. En startkode-session må kun skifte kode."""
  if self.session(allow_temp=True) and not self._sess['temp']:return True
  if self._sess and self._sess['temp']:
   self.respond(403,{'error':'Vælg din egen adgangskode først.','must_change':True,'login':True});return False
  sid=auth.cookie_sid(self.headers)
  self.respond(401,{'error':'Log ind for at fortsætte.','login':True,'expired':auth.expired_reason(sid) if sid else ''})
  return False
 def session_info(self):
  s=self._sess
  if not s:return None
  return {'name':s['name'],'initials':s['initials'],'is_admin':s['is_admin'],
          'view_as':{'id':s['view']['id'],'name':s['view']['name'],'initials':s['view']['initials']} if s['view'] else None}|auth.times(s)
 def profile_name(self):
  """#183: navnet på den medarbejder, sessionen gælder for (under "Se som …" den viste medarbejder). users.bind sikrer,
  at navnet slås op på medarbejderens id."""
  s=self._sess
  if not s:return ''
  return (s['view'] or {'name':s['name']})['name']
 def actor_context(self):
  """v1.30.0: aktøren til aktivitetsloggen sættes af serveren · #183: ud fra login-sessionen (altid den, der er logget
  ind – også under "Se som …")."""
  s=self._sess
  if not s:activity.set_context('','ingen login');return
  activity.set_context(s['name'],('login · ser som '+s['view']['name']) if s['view'] else 'login')
 def login_page(self):
  b=(ROOT/'login.html').read_bytes().replace(b'__CRM_TOKEN__',API_TOKEN.encode('ascii')).replace(b'__CRM_VERSION__',VERSION.encode('ascii'))
  self.send_response(200);self.send_header('Content-Type','text/html; charset=utf-8');self.send_header('Cache-Control','no-store')
  self.send_header('X-Frame-Options','DENY');self.send_header('Content-Security-Policy',"frame-ancestors 'none'")
  self.send_header('Content-Length',str(len(b)));self.end_headers();self.wfile.write(b)
 def respond_cookie(self,code,obj,cookie):
  b=json.dumps(obj,ensure_ascii=False).encode();self.send_response(code);self.send_header('Content-Type','application/json; charset=utf-8')
  self.send_header('Set-Cookie',cookie);self.send_header('Cache-Control','no-store');self.send_header('Content-Length',str(len(b)));self.end_headers();self.wfile.write(b)
 def auth_post(self,p):
  """#183: login, førstegangsopsætning, kodeskift, log ud, aktivitet, konti og "Se som …". Adgangskoder logges aldrig."""
  length=int(self.headers.get('Content-Length','0') or 0)
  if length<0 or length>5000:raise ValueError('Ugyldig forespørgsel')
  d=json.loads(self.rfile.read(length) or b'{}') if length else {}
  if not isinstance(d,dict):raise ValueError('Ugyldig forespørgsel')
  sid=auth.cookie_sid(self.headers)
  c=sqlite3.connect(DB,timeout=30,isolation_level=None)
  try:
   if p=='/api/auth/state':self.respond(200,auth.public_state(c,sid));return
   if p=='/api/auth/logout':
    s=self.session(allow_temp=True)
    if s:
     activity.set_context(s['name'],'login');activity.log(c,'logout','user',str(s['eid']),ref=s['initials'])
    auth.drop(sid);self.respond_cookie(200,{'ok':True},auth.cookie_header('',clear=True));return
   if p=='/api/auth/login':
    # Kodekontrollen (bevidst langsom) sker uden for skrivelåsen; kun loghændelsen skrives i en transaktion.
    try:
     e,r=auth.login(c,d.get('initials'),d.get('password'))
    except auth.Denied as x:
     if x.extra.get('eid'):
      c.execute('BEGIN IMMEDIATE');activity.set_context('','ingen login')
      activity.log(c,'login_failed','user',str(x.extra['eid']),reason={401:'forkert adgangskode',429:'ventetid efter for mange forsøg',403:'startkoden er udløbet'}.get(x.status,''))
      c.execute('COMMIT')
     self.respond(x.status,{'error':str(x)}|{k:v for k,v in x.extra.items() if k in ('wait','code_expired')});return
    c.execute('BEGIN IMMEDIATE')
    activity.set_context(e['name'],'login');activity.log(c,'login','user',str(e['id']),ref=e['initials'],details={'startkode':'ja' if r['temporary'] else 'nej'})
    c.execute('COMMIT')
    auth.drop(sid)
    new=auth.create_session(e['id'],r['gen'],temp=bool(r['temporary']))
    self.respond_cookie(200,{'ok':True,'temporary':bool(r['temporary']),'name':e['name']},auth.cookie_header(new));return
   if p=='/api/auth/setup':
    c.execute('BEGIN IMMEDIATE')
    try:
     if str(d.get('password',''))!=str(d.get('password2',d.get('password',''))):raise auth.Denied('De to adgangskoder er ikke ens.',400)
     eid=d.get('employee_id')
     if not eid and isinstance(d.get('new'),dict):   # "Står du ikke på listen? Opret dig som medarbejder" – kun før første konto
      if auth.has_accounts(c):raise auth.Denied('Programmet er allerede sat op. Log ind.',409)
      # medarbejder og login gemmes i SAMME transaktion: afvises koden, rulles medarbejderen tilbage (review AFL-191-2, fund 2)
      eid=_save_employee(c,{'display_name':d['new'].get('name',''),'initials':d['new'].get('initials',''),'aliases':[]})
     e=auth.setup_first_admin(c,int(eid or 0),d.get('password'))
     users._bump(c) if users._has_table(c,'access_users') else None
     activity.set_context(e['name'],'login')
     activity.log(c,'login_setup','user',str(e['id']),ref=e['initials'],details={'administrator':'ja'})
     gen=c.execute('SELECT gen FROM login_accounts WHERE employee_id=?',(e['id'],)).fetchone()[0]
     c.execute('COMMIT')
    except Exception:
     if c.in_transaction:c.execute('ROLLBACK')
     raise
    new=auth.create_session(e['id'],gen)
    self.respond_cookie(200,{'ok':True,'name':e['name']},auth.cookie_header(new));return
   if p=='/api/auth/password':
    s=self.session(allow_temp=True)
    if not s or s['view']:raise auth.Denied('Log ind igen.' if not s else auth.READ_ONLY.format(name=s['view']['name']),401 if not s else 403)
    c.execute('BEGIN IMMEDIATE')
    try:
     gen=auth.change_password(c,s['eid'],d.get('current'),d.get('new'),s['temp'])
     if str(d.get('new',''))!=str(d.get('new2',d.get('new',''))):raise auth.Denied('De to felter er ikke ens.',400)
     activity.set_context(s['name'],'login');activity.log(c,'password_changed','user',str(s['eid']),ref=s['initials'],details={'startkode':'ja' if s['temp'] else 'nej'})
     c.execute('COMMIT')
    except Exception:
     if c.in_transaction:c.execute('ROLLBACK')
     raise
    new=auth.rotate(sid,gen)
    auth.drop_employee(s['eid'],keep=new)   # logget ud alle andre steder – her forbliver man logget ind
    self.respond_cookie(200,{'ok':True},auth.cookie_header(new));return
   # Resten kræver en almindelig session (ikke startkode)
   if not self.need_session():return
   s=self._sess
   if p=='/api/auth/touch':
    auth.touch(sid);self.respond(200,auth.times(auth.lookup(c,sid) or s));return
   if p=='/api/auth/view-as/stop':
    if s['view']:
     activity.set_context(s['name'],'login');activity.log(c,'view_as_stopped','user',str(s['view']['id']),ref=s['view']['initials'])
    auth.set_view(sid,None);self.respond(200,{'ok':True});return
   if s['view']:raise auth.Denied(auth.READ_ONLY.format(name=s['view']['name']),403,read_only=True)
   if not s['is_admin']:raise users.Forbidden('Kun en administrator må gøre dette.')
   if p=='/api/auth/view-as/options':self.respond(200,{'employees':auth.view_options(c,s['eid'])});return
   if p=='/api/auth/accounts':self.respond(200,{'accounts':auth.account_status(c)});return
   if p=='/api/auth/view-as':
    v=auth.employee(c,int(d.get('employee_id') or 0))
    if not v or not v['active'] or v['id']==s['eid']:raise auth.Denied('Vælg en aktiv medarbejder.',400)
    activity.set_context(s['name'],'login');activity.log(c,'view_as_started','user',str(v['id']),ref=v['initials'])
    auth.set_view(sid,v['id']);self.respond(200,{'ok':True,'name':v['name'],'initials':v['initials']});return
   if p in ('/api/auth/accounts/create','/api/auth/accounts/reset'):
    eid=int(d.get('employee_id') or 0)
    if p.endswith('reset') and not auth.verify_own(c,s['eid'],d.get('password')):   # bekræft med egen adgangskode
     raise auth.Denied('Din egen adgangskode passer ikke.',400,field='password')
    c.execute('BEGIN IMMEDIATE')
    try:
     activity.set_context(s['name'],'login')
     if p.endswith('create'):
      e,code=auth.create_login(c,eid,s['name']);activity.log(c,'login_created','user',str(e['id']),ref=e['initials'])
     else:
      e,code,_=auth.reset_login(c,eid,s['name']);activity.log(c,'login_reset','user',str(e['id']),ref=e['initials'])
     c.execute('COMMIT')
    except Exception:
     if c.in_transaction:c.execute('ROLLBACK')
     raise
    if p.endswith('reset'):auth.drop_employee(e['id'],keep=sid if e['id']==s['eid'] else None)
    self.respond(200,{'name':e['name'],'initials':e['initials'],'code':code,'days':auth.START_DAYS});return
   self.respond(404,{'error':'Findes ikke'})
  finally:
   c.close()
 def alog(self,action,entity_type,key='',**kw):
  """Hændelse lige efter en gennemført ændring (egne korte transaktioner). Fejl i loggen stopper ikke brugerens arbejde,
  men skrives i Systemloggen."""
  try:activity.log_db(DB,action,entity_type,key,**kw)
  except Exception as exc:log_failure('aktivitetslog',exc)
 def quote_sync(self,qid):
  """v1.28.0 (#50): tilbuddet ER gemt; fejler opdateringen af Fornyelsesoverblikket, siges det tydeligt (ingen falsk besked)."""
  try:return quote_sync.sync_saved(DB,qid,self.profile_name())
  except Exception as exc:
   log_failure('quote_sync',exc)
   return {'error':'Tilbuddet er gemt, men Fornyelsesoverblikket kunne ikke opdateres. Gem tilbuddet igen om lidt. Se Systemloggen.'}

 PORTAL_READ={'/api/portal/view','/api/portal/device','/api/portal/users','/api/portal/accounts','/api/portal/login-preview'}
 PORTAL_WRITE={'/api/portal/user/create','/api/portal/user/revoke','/api/portal/grants/preview','/api/portal/grants/save','/api/portal/contact'}
 def portal_post(self,p):
  """#95: kundeportalens ruter. Alle er POST (sikkerhedsnøgle og aktør i loggen). Kræver at rettighederne er slået til og
  retten "Kundeportal – administrér adgang": se (vis som kunde, oversigt) eller rette (brugere, tildelinger, kontakt).
  Kundesvaret bygges KUN af portal.view – samme funktion som et senere kunde-API."""
  if p not in self.PORTAL_READ and p not in self.PORTAL_WRITE:
   self.respond(404,{'error':'Findes ikke'});return
  length=int(self.headers.get('Content-Length','0') or 0)
  if length<0 or length>20000:raise ValueError('Ugyldig forespørgsel')
  data=json.loads(self.rfile.read(length) or b'{}') if length else {}
  if not isinstance(data,dict):raise ValueError('Ugyldig forespørgsel')
  nm=self.profile_name();actor=activity.current()[0]
  c=sqlite3.connect(DB,timeout=30,isolation_level=None)
  try:
   if not users.active(c):
    self.respond(403,{'error':'Kundeportalen kræver, at rettighederne er slået til (mindst én administrator).','forbidden':True});return
   try:users.require(c,nm,'portal','edit' if p in self.PORTAL_WRITE else 'view')
   except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True});return
   c.execute('BEGIN IMMEDIATE')
   try:
    if p=='/api/portal/view':
     args={k:data.get(k,'') for k in ('q','account','window','coverage')}
     res=portal.preview_as_customer(c,actor,data.get('user'),args)
    elif p=='/api/portal/login-preview':   # #219: intern forhåndsvisning – kontolisten afgøres KUN af GU'en på serveren
     args={k:data.get(k,'') for k in ('q','status','expiry','tab','sort','limit')}
     args['accounts']=data.get('accounts') if isinstance(data.get('accounts'),list) else []
     owner=auth.cookie_sid(self.headers)   # review AFL-221-2: nøglen gælder kun denne login-session
     if data.get('start') is True:   # "Log ind" fra kundekartoteket: kræver også se-ret til kundekartoteket
      try:users.require(c,nm,'customers','view')
      except users.Forbidden as e:
       c.execute('ROLLBACK');self.respond(403,{'error':str(e),'forbidden':True});return
      res=portal.start_preview(c,actor,owner,data.get('gu'),args)
     else:res=portal.preview_view(c,owner,data.get('preview'),args)   # GU'en kommer kun fra nøglen – en indsendt GU bruges ikke
    elif p=='/api/portal/device':res=portal.device(c,data.get('user'),data.get('id'))
    elif p=='/api/portal/users':res=portal.list_users(c,data.get('gu',''))
    elif p=='/api/portal/accounts':res={'accounts':portal.gu_accounts(c,data.get('gu',''))}
    elif p=='/api/portal/user/create':res={'id':portal.create_user(c,actor,data.get('name'),data.get('email'),data.get('gu'))}
    elif p=='/api/portal/user/revoke':portal.revoke_user(c,actor,data.get('user'),data.get('reason'));res={'ok':True}
    elif p=='/api/portal/grants/preview':res=portal.preview_grants(c,data.get('user'),data.get('accounts') or [])
    elif p=='/api/portal/grants/save':res=portal.save_grants(c,actor,data.get('user'),data.get('accounts') or [],data.get('reason'),data.get('key'))
    else:res={'contact':portal.set_contact(c,actor,data.get('label'),data.get('email'),data.get('reason'))}
    c.execute('COMMIT')
   except portal.NotFound as e:
    c.execute('ROLLBACK');self.respond(404,{'error':str(e)});return
   except portal.Conflict as e:
    c.execute('ROLLBACK');self.respond(409,{'error':str(e),'stale':True});return
   except Exception:
    if c.in_transaction:c.execute('ROLLBACK')
    raise
   self.respond(200,res)
  finally:
   c.close()
 def dk_allow(self):
  """#208: Se-adgang pr. modul for Datakontrollen (profilen fra sessionen – under "Se som …" den viste profil)."""
  with sqlite3.connect(DB) as c:
   nm=self.profile_name();return {f:users.can(c,nm,f,'view') for f in ('renewal','subs')}
 def dk_args(self,args,category=None):
  """#208: dk=<kontrol> i en Cisco-visning eller PMC-arket afgrænser listen til Datakontrollens linjer. Linjerne findes af
  serveren (datakontrol.restriction) – browseren sender kun kontrollens nummer."""
  if not args.get('dk'):return args
  kind,r,order=datakontrol.restriction(DB,args['dk'],category or args.get('category','service'),self.dk_allow())
  args['_dk']=r
  if order:args['_dk_order']=order
  return args
 def prisliste_post(self,p):
  """#329: Ciscos prisliste. Kontrol = forhåndsvisning (gemmer intet); Gem kontrollerer filen igen (409 ved forældet
  forhåndsvisning) og gemmer den som den aktive prisliste med hændelse i samme transaktion. Filen læses kun i hukommelsen."""
  from urllib.parse import unquote
  length=int(self.headers.get('Content-Length','0') or 0)
  if length<=0:raise ValueError('Vælg prisfilen (.xlsx).')
  if length>prisstigning.MAX_FILE:
   left=min(length,64*1024*1024)
   while left>0:
    chunk=self.rfile.read(min(65536,left))
    if not chunk:break
    left-=len(chunk)
   self.close_connection=True
   self.respond(400,{'error':'Filen er for stor (højst 30 MB). Intet er gemt.'});return
  body=self.rfile.read(length)
  eff=unquote(self.headers.get('X-Price-Effective','') or '')
  fname=unquote(self.headers.get('X-Filename','') or '')[:200]
  c=sqlite3.connect(DB,timeout=30,isolation_level=None)
  try:
   prisstigning.setup(c)
   if p=='/api/prisliste/kontrol':
    self.respond(200,prisstigning.preview(c,body,eff));return
   c.execute('BEGIN IMMEDIATE')
   try:
    r=prisstigning.save(c,activity,body,eff,self.headers.get('X-Price-Check',''),fname,self.profile_name())
    c.execute('COMMIT')
   except BaseException:
    if c.in_transaction:c.execute('ROLLBACK')
    raise
  except prisstigning.Conflict as e:
   self.respond(409,{'error':str(e),'stale':True,'preview':prisstigning.preview(c,body,eff)});return
  finally:c.close()
  self.respond(200,r)
 def gpl_post(self,p,mod=None):
  """#348: med mod=stp er det samme upload-mønster for Service til produkt (kontrol/gem/annuller under /api/stp/; pladsen deles).
  #347 (K2, K6): Ciscos listepriser. kontrol = upload + forhåndsvisning (filen gemmes i et midlertidigt mellemlager, programmets
  database ændres ikke); gem = forhåndsvisningen bliver den aktive liste (409 ved en forældet forhåndsvisning); annuller fjerner
  mellemlageret; eksport = administratorens interne Excel-udtræk (ingen kundenavne, hændelsen uden priser)."""
  from urllib.parse import unquote
  # Review AFL-359-2: kun de præcise adresser i GPL_POST, og administratorkontrollen gentages her på netop den adresse, der udføres
  # (aldrig en forkortet sti). Ukendte adresser afvises, før noget læses eller udføres.
  if p not in self.GPL_POST or p not in self.ADMIN_POST:self.respond(404,{'error':'Ikke fundet'});return
  self.need_admin()
  box='stp' if p.startswith('/api/stp/') else 'gpl'
  mod=stp if box=='stp' else gpl
  p='/api/gpl/'+p[len('/api/'+box+'/'):]   # samme handling under /api/gpl/ – kun for adresserne i GPL_POST
  if p=='/api/gpl/kontrol':
   length=int(self.headers.get('Content-Length','0') or 0)
   filename=unquote(self.headers.get('X-Filename','') or '')[:200]
   if not filename.lower().endswith('.xlsx'):raise ValueError(mod.TEXT_XLSX+' Intet er gemt.')
   if length<=0:raise ValueError(mod.TEXT_EMPTY+' Intet er gemt.')
   if length>gpl.MAX_BYTES:
    left=min(length,64*1024*1024)
    while left>0:
     chunk=self.rfile.read(min(65536,left))
     if not chunk:break
     left-=len(chunk)
    self.close_connection=True
    self.respond(400,{'error':mod.TEXT_BIG.format(mb=round(length/1_000_000))+' Intet er gemt.','too_big':True});return
   import tempfile
   tmp=None
   try:
    with gpl.slot('preview',filename,self.client_alive,box=box) as slot:
     # Codex-review af PR #352: den midlertidige fil oprettes først, når pladsen er overtaget, og åbnes straks i with-blokken –
     # så en afvist (Busy) eller fejlende upload aldrig efterlader en åben fil
     fd,tmp=tempfile.mkstemp(suffix='.xlsx',prefix='crm_gplup_')
     with os.fdopen(fd,'wb') as out:
      self.connection.settimeout(120)   # en upload, der står stille i 2 minutter, stoppes; den midlertidige fil fjernes
      left=length
      while left>0:
       chunk=self.rfile.read(min(left,1<<20))
       if not chunk:raise ValueError('Filen blev ikke modtaget helt – prøv igen. Intet er gemt.')
       out.write(chunk);left-=len(chunk)
     self.connection.settimeout(None)
     result=mod.preview(DB,tmp,filename,slot)
     if ccwr_lines.abandoned(slot):
      mod.cancel(result['token']);raise gpl.Stopped()
   except gpl.Busy as e:self.respond(409,{'error':str(e),'busy':True});return
   except gpl.Stopped:   # browseren venter ikke længere – intet svar; mellemlageret er fjernet
    logging.warning('Forhåndsvisning stoppet (%s): browseren venter ikke længere (#347/#348)',box);self.close_connection=True;return
   except OSError:raise ValueError('Upload af filen blev afbrudt – prøv igen. Intet er gemt.')
   finally:
    if tmp:
     try:os.remove(tmp)
     except OSError:pass
   self.respond(200,result);return
  length=int(self.headers.get('Content-Length','0') or 0)
  if not 0<=length<=2000:raise ValueError('Ugyldig forespørgsel')
  data=json.loads(self.rfile.read(length) or b'{}') if length else {}
  if p=='/api/gpl/annuller':self.respond(200,mod.cancel(data.get('token','')));return
  if p=='/api/gpl/gem':
   try:r=mod.save(DB,data.get('token',''),self.profile_name(),activity)
   except gpl.Busy as e:self.respond(409,{'error':str(e),'busy':True});return
   except gpl.Conflict as e:self.respond(409,{'error':str(e),'stale':True});return
   except gpl.Gone as e:self.respond(410,{'error':str(e),'gone':True});return
   self.respond(200,r);return
  if p=='/api/gpl/eksport':
   try:payload,fname,counts=gpl.export_xlsx(DB)
   except LookupError as e:self.respond(400,{'error':str(e),'nolist':True});return
   self.alog('export','export','gpl',ref=fname,details=counts)   # K6/K7: kun antal og dato – ingen priser eller kundedata
   self.send_response(200);self.send_header('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');self.send_header('Content-Disposition',f'attachment; filename="{fname}"');self.send_header('Content-Length',str(len(payload)));self.end_headers();self.wfile.write(payload);return
  self.respond(404,{'error':'Ikke fundet'})
 def temaer_post(self,p):
  """#275: kontrol (gemmer intet), Gem tema/Erstat (kontrollerer pakken igen, 409 ved forældet kontrol), indstillinger
  (periode, Automatisk, pladser – alt eller intet), Stop nu og Fjern. Pakken sendes som rå bytes og læses kun i hukommelsen."""
  length=int(self.headers.get('Content-Length','0') or 0)
  raw_route=p in ('/api/temaer/kontrol','/api/temaer/gem')
  if raw_route and length>temaer.MAX_ZIP:
   left=min(length,64*1024*1024)   # læses og kasseres i bidder (gemmes aldrig), så browseren får svaret i stedet for en afbrudt forbindelse
   while left>0:
    chunk=self.rfile.read(min(65536,left))
    if not chunk:break
    left-=len(chunk)
   self.close_connection=True
   self.respond(400,{'error':f'Temapakken kan ikke bruges. Den fylder {length/1048576:.1f} MB – højst 5 MB. Intet er gemt.','too_big':True});return
  if not raw_route and not 0<length<=50000:raise ValueError('Ugyldig forespørgsel')
  body=self.rfile.read(length) if length>0 else b''
  day=temaer.today()
  prof=self.profile_name()
  c=sqlite3.connect(DB,timeout=30,isolation_level=None)
  try:
   if p=='/api/temaer/kontrol':
    self.respond(200,temaer.report(c,body,day,temaer.first_name(prof)));return
   c.execute('BEGIN IMMEDIATE')
   try:
    if p=='/api/temaer/gem':r=temaer.save_package(c,activity,body,self.headers.get('X-Theme-Check',''),prof,day)
    else:
     d=json.loads(body or b'{}')
     if not isinstance(d,dict):raise ValueError('Ugyldig forespørgsel')
     r={'/api/temaer/indstillinger':temaer.save_settings,'/api/temaer/stop':temaer.stop,'/api/temaer/fjern':temaer.remove}[p](c,activity,d,prof,day)
    c.execute('COMMIT')
   except BaseException:
    if c.in_transaction:c.execute('ROLLBACK')
    raise
  except temaer.Conflict as e:
   if c.in_transaction:c.execute('ROLLBACK')
   extra={'report':temaer.report(c,body,day,temaer.first_name(prof))} if p=='/api/temaer/gem' else {}
   self.respond(409,{'error':str(e),'stale':True}|extra);return
  except temaer.PackageError as e:
   self.respond(400,{'error':'Temapakken kan ikke bruges. '+str(e)+' Intet er gemt.','problems':[{'check':k,'text':t} for k,t in e.problems]});return
  except temaer.PeriodError as e:
   self.respond(400,{'error':str(e),'field':e.key,'other':e.other});return
  finally:c.close()
  self.respond(200,r)
 def need(self,func,level='edit'):
  with sqlite3.connect(DB) as c:users.require(c,self.profile_name(),func,level)
 def gpl_ok(self):
  """#347 (K7, beslutning 3): må profilen se Ciscos listepris på linjerne? (Se på Fornyelsesoverblik)."""
  try:
   with sqlite3.connect(DB) as c:return bool(users.can(c,self.profile_name(),'renewal','view'))
  except Exception:return False
 def need_admin(self):
  with sqlite3.connect(DB) as c:users.require_admin(c,self.profile_name())
 def do_POST(self):
  # Svaret sendes først, når ruten er færdig og dens databaseændringer er gemt (se respond)
  self._hold=True;self._held=None
  try:self._post()
  finally:
   self._hold=False;held,self._held=self._held,None
   if held:self._send(*held)
 def _post(self):
  p=urlparse(self.path).path
  self._rev0=None
  self._sess=None;users.bind(None)   # #183: intet arves fra en tidligere forespørgsel på samme forbindelse
  if not self.guard(True):return
  if p.startswith('/api/auth/'):   # #183: login m.m. – egen kontrol pr. rute
   try:self.auth_post(p)
   except auth.Denied as e:self.respond(e.status,{'error':str(e)}|{k:v for k,v in e.extra.items() if k in auth.PUBLIC_EXTRA})
   except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True})
   except (ValueError,KeyError,TypeError) as e:self.respond(400,{'error':str(e) or 'Ugyldig forespørgsel'})
   except Exception as exc:
    log_failure(p,exc)
    try:self.respond(500,{'error':'Der opstod en fejl. Detaljer er skrevet i Systemloggen.'})
    except Exception:pass
   return
  if not self.need_session():return
  if self._sess['view'] and p not in self.VIEW_POST_OK:   # "Se som …": serveren afviser alle ændringer
   self.respond(403,{'error':auth.READ_ONLY.format(name=self._sess['view']['name']),'read_only':True,'forbidden':True});return
  self.actor_context()
  try:
   if p in self.ADMIN_POST or p.startswith(('/api/gpl/','/api/stp/')):self.need_admin()   # #347/#348 (review AFL-359-2): alle POST under
   elif p in self.FUNC_POST:self.need(self.FUNC_POST[p])                                    # /api/gpl/ og /api/stp/ kræver administrator – også ukendte
  except users.Forbidden as e:
   self.respond(403,{'error':str(e),'forbidden':True});return
  try:
   if p.startswith('/api/portal/'):   # #95 fase B (v1.39.0): kun via "Vis som kunde" i kundekartoteket – ingen anden indgang
    self.portal_post(p);return
   if p=='/api/me/cols':   # #158: gem/gendan profilens kolonnevalg – kun egen profil (ingen ID fra browseren)
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>40000:raise ValueError('Ugyldig forespørgsel')   # #174: plads til alle Cisco-kolonner
    d=json.loads(self.rfile.read(length))
    view=str(d.get('view',''))
    with sqlite3.connect(DB) as c:
     # #161: Subscriptions kræver Se på Subscriptions. #165: de fem kildevisninger kræver Se på den funktion, siden hører under
     # (PMC-ark, Cisco Service og Cisco Licenser: Fornyelsesoverblik; Cisco Subscriptions og Subscriptions-ark: Subscriptions)
     allowed,func={'renewal':(renewal.VIEW_COLS,'renewal'),'subs':(subscriptions.VIEW_COLS,'subs'),'pmc':(pmc.VIEW_COLS,'renewal'),
                   'ccwr_service':((),'renewal'),'ccwr_license':((),'renewal'),'ccwr_subscription':((),'subs'),
                   'subsheet':(subscriptions.SHEET_COLS,'subs'),'qs':(qs.VIEW_COLS,'renewal')}.get(view,((),''))   # #214: QS-listen
     # #187: tilbudslisten (Renewal og EA deler tabellen) kræver Se på Renewal tilbud eller EA-team-tilbud
     if view=='quote':
      allowed,func=users.QUOTE_COLS,''
      if not (users.can(c,self.profile_name(),'quotes_renewal') or users.can(c,self.profile_name(),'quotes_ea')):
       raise users.Forbidden('Du har ikke adgang til tilbud.')
     if func:users.require(c,self.profile_name(),func)
     # #174: Cisco-visningerne kan gemme alle CCW-R-kolonner, også overskrifter der kun findes i originalrækken (raw)
     if view.startswith('ccwr_'):allowed=ccwr_lines.view_cols(DB,view[5:])
     self.respond(200,users.set_cols(c,self.profile_name(),view,d.get('cols'),allowed,reset=bool(d.get('reset'))))
    return
   if p=='/api/me/layout':   # #186: Færdig (rækkefølge + skjulte) eller "beskeden om nye kort er vist" – kun egen profil, kun visning
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>5000:raise ValueError('Ugyldig forespørgsel')
    d=json.loads(self.rfile.read(length));page=str(d.get('page',''))
    with sqlite3.connect(DB) as c:
     users.require(c,self.profile_name(),'home')
     if d.get('notice'):self.respond(200,users.note_new_cards(c,self.profile_name(),page))
     else:self.respond(200,users.set_layout(c,self.profile_name(),page,d.get('order'),d.get('hidden'),reset=bool(d.get('reset'))))
    return
   if p=='/api/me/pagesize':   # #222 del 2: Linjer pr. side på egen profil – kun et visningsvalg (ingen ID fra browseren)
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>500:raise ValueError('Ugyldig forespørgsel')
    d=json.loads(self.rfile.read(length))
    with sqlite3.connect(DB) as c:self.respond(200,users.set_pagesize(c,self.profile_name(),str(d.get('list','')),d.get('size')))
    return
   if p=='/api/me/menu':   # #167: Min menu – skjulte menupunkter på egen profil (ingen ID fra browseren, ingen adgangsændring)
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>5000:raise ValueError('Ugyldig forespørgsel')
    d=json.loads(self.rfile.read(length))
    with sqlite3.connect(DB) as c:self.respond(200,users.set_menu(c,self.profile_name(),d.get('hidden'),reset=bool(d.get('reset'))))
    return
   if p=='/api/me/team':
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>500:raise ValueError('Ugyldig forespørgsel')
    with sqlite3.connect(DB) as c:
     users.set_team(c,self.profile_name(),str(json.loads(self.rfile.read(length)).get('team','')))
     self.respond(200,users.me(c,self.profile_name()))
    return
   if p=='/api/eaa/import/preview':   # v1.26.0 (#32): kun administrator (ADMIN_POST); intet gemmes før bekræftelse
    length=int(self.headers.get('Content-Length','0'))
    if not 0<length<=ea_import.MAX_BYTES:raise ValueError(f'Ugyldig filstørrelse (højst {ea_import.MAX_BYTES//1_000_000} MB)')
    from urllib.parse import unquote
    filename=unquote(self.headers.get('X-Filename','EA.xlsx'))[:200]
    scope=self.headers.get('X-EA-Scope','real')
    self.respond(200,ea_import.preview(DB,self.rfile.read(length),filename,scope));return
   if p in ('/api/eaa/import/confirm','/api/eaa/import/cancel','/api/eaa/demo/load','/api/eaa/demo/clear') or p in self.FUNC_POST and p.startswith('/api/eaa/'):
    length=int(self.headers.get('Content-Length','0'))
    if length<0 or length>200000:raise ValueError('Ugyldig forespørgsel')
    d=json.loads(self.rfile.read(length) or b'{}')
    actor=self.profile_name()
    if p=='/api/eaa/import/cancel':self.respond(200,ea_import.cancel(d.get('token')));return
    if p in ('/api/eaa/import/confirm','/api/eaa/demo/load'):
     if not backup_database(force=True):raise ValueError('Importen er stoppet: der kunne ikke laves en sikkerhedskopi af databasen. Intet er ændret.')
     res=ea_import.confirm(DB,d.get('token'),d.get('choices') or {},actor) if p=='/api/eaa/import/confirm' else ea_demo.load(DB,actor)
     self.alog('import_ea','import','ea-demo' if p=='/api/eaa/demo/load' else str((res or {}).get('filename') or 'ea-import')[:160],source='import',
               details={k:res.get(k) for k in ('import_id','customers','agreements','opps','filename') if isinstance(res,dict) and k in res})   # v1.30.0
     self.respond(200,res);return
    with sqlite3.connect(DB) as c:
     if p=='/api/eaa/demo/clear':r=ea_accounts.demo_clear(c)
     else:r={'/api/eaa/customer/create':ea_accounts.create_customer,'/api/eaa/customer/update':ea_accounts.update_customer,
             '/api/eaa/activity':ea_accounts.add_activity,'/api/eaa/opp':ea_accounts.save_opp}.get(p,lambda c,d,a:ea_accounts.set_task_done(c,d))(c,d,actor)
    self.respond(200,r);return
   if p=='/api/me/saesonpynt':   # #275 (T8): "Vis sæsonpynt" på egen profil (serveren afgør profilen; spærret under "Se som …"); logges ikke
    length=int(self.headers.get('Content-Length','0') or 0)
    if length<=0 or length>200:raise ValueError('Ugyldig forespørgsel')
    d=json.loads(self.rfile.read(length))
    with sqlite3.connect(DB,timeout=30) as c:self.respond(200,temaer.set_show(c,users,self.profile_name(),(d or {}).get('show')))
    return
   if p=='/api/prisliste/eksport':   # #331 (ejerbeslutning 1): kun administrator (ADMIN_POST), spærret under "Se som …"; intet gemmes
    length=int(self.headers.get('Content-Length','0') or 0)
    if not 0<length<=2000:raise ValueError('Ugyldig forespørgsel')
    d=json.loads(self.rfile.read(length) or b'{}')
    scope=str((d or {}).get('scope','team'))
    frm,to=(d or {}).get('from'),(d or {}).get('to')   # #336: eksportens egen periode (begge udeladt = standardperioden); gemmes ikke
    frm,to=(None if frm is None else str(frm)[:20]),(None if to is None else str(to)[:20])
    try:payload,fname,counts=prisstigning.export_xlsx(DB,scope,self.profile_name() if scope=='mine' else '',frm=frm,to=to)
    except prisstigning.PeriodError as e:self.respond(400,{'error':str(e),'field':e.field});return   # krav 6: ingen fil
    except LookupError as e:self.respond(400,{'error':str(e),'nolist':True});return
    self.alog('export','export','prisstigning',ref=fname,details=counts)   # krav 8: valg og antal – ingen kundedata
    self.send_response(200);self.send_header('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');self.send_header('Content-Disposition',f'attachment; filename="{fname}"');self.send_header('Content-Length',str(len(payload)));self.end_headers();self.wfile.write(payload);return
   if p in self.GPL_POST:   # #347/#348: kun de præcise adresser (review AFL-359-2) – kun administrator (ADMIN_POST), spærret under "Se som …"
    self.gpl_post(p,stp if p.startswith('/api/stp/') else None);return
   if p.startswith(('/api/gpl/','/api/stp/')):self.respond(404,{'error':'Ikke fundet'});return   # ukendt adresse: intet udføres
   if p in ('/api/prisliste/kontrol','/api/prisliste/gem'):   # #329: kun administrator (ADMIN_POST), spærret under "Se som …"
    self.prisliste_post(p);return
   if p.startswith('/api/temaer/'):   # #275: kun administrator (ADMIN_POST), spærret under "Se som …"; log i samme transaktion
    self.temaer_post(p);return
   if p in ('/api/postman/photo','/api/me/photo'):   # v1.25.1: administrator (ADMIN_POST) · v1.36.1 (#102): /api/me/photo = kun EGET billede
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>700000:raise ValueError('Ugyldig forespørgsel eller for stort billede')
    d=json.loads(self.rfile.read(length))
    c=sqlite3.connect(DB,timeout=30,isolation_level=None)
    try:
     c.execute('BEGIN IMMEDIATE')
     if p=='/api/me/photo':   # serveren afgør, hvis billede: den valgte profils eget ID – aldrig et ID fra browseren
      prof=users.profile(c,self.profile_name())
      if not prof:raise users.Forbidden('Vælg din testprofil først. Du kan kun skifte dit eget billede.')
      d={k:v for k,v in d.items() if k in ('data','remove')}|{'id':prof['id']}
     r=postman.save_photo(c,d)
     activity.log(c,'employee_photo','user',str(r['id']),new='billede' if r['photo'] else 'intet billede',customer='',
                  details={'selvbetjening':p=='/api/me/photo'})
     c.execute('COMMIT')
    except BaseException:
     if c.in_transaction:c.execute('ROLLBACK')
     raise
    finally:c.close()
    self.respond(200,r);return
   if p in ('/api/postman/preview','/api/postman/save'):   # v1.36.1 (#102): kun administrator (ADMIN_POST); regler 1–7 i postman.py
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>20000:raise ValueError('Ugyldig forespørgsel')
    d=json.loads(self.rfile.read(length))
    c=sqlite3.connect(DB,timeout=30,isolation_level=None)
    try:
     c.execute('BEGIN IMMEDIATE')
     if p=='/api/postman/preview':r=postman.preview(c,d);c.execute('ROLLBACK')
     else:r=postman.save(c,d,self.profile_name());c.execute('COMMIT')
    except postman.Stale as e:
     if c.in_transaction:c.execute('ROLLBACK')
     self.respond(409,{'error':str(e),'stale':True});return
    except BaseException:
     if c.in_transaction:c.execute('ROLLBACK')
     raise
    finally:c.close()
    self.respond(200,r);return
   if p=='/api/users/access':
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>20000:raise ValueError('Ugyldig forespørgsel')
    d=json.loads(self.rfile.read(length))
    c=sqlite3.connect(DB,timeout=30,isolation_level=None)
    try:
     c.execute('BEGIN IMMEDIATE')
     before=c.execute('SELECT display_name,teams,is_admin,perms FROM employees WHERE id=?',(int(d.get('id') or 0),)).fetchone()
     users.set_access(c,self.profile_name(),d.get('id'),d.get('teams') or [],bool(d.get('is_admin')),d.get('perms'),bool(d.get('reset')))
     after=c.execute('SELECT display_name,teams,is_admin,perms FROM employees WHERE id=?',(int(d.get('id') or 0),)).fetchone()
     if before and tuple(before)!=tuple(after):   # v1.30.0
      fmt=lambda r:json.dumps({'teams':json.loads(r[1] or '[]'),'administrator':bool(r[2]),'rettigheder':json.loads(r[3]) if r[3] else 'teamets forvalg'},ensure_ascii=False)
      activity.log(c,'user_access','user',str(d.get('id')),old=fmt(before),new=fmt(after),customer='',ref=before[0])
     c.execute('COMMIT')
    except BaseException:
     if c.in_transaction:c.execute('ROLLBACK')
     raise
    finally:c.close()
    with sqlite3.connect(DB) as c:self.respond(200,users.access_list(c))
    return
   if p in ('/api/access/preview','/api/access/save'):   # v1.36.0 (#55): kladde -> før/efter -> gem (alt eller intet)
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>200000:raise ValueError('Ugyldig forespørgsel')
    d=json.loads(self.rfile.read(length))
    c=sqlite3.connect(DB,timeout=30,isolation_level=None)
    try:
     c.execute('BEGIN IMMEDIATE')
     fn=users.preview if p=='/api/access/preview' else users.save
     res=fn(c,self.profile_name(),d.get('rev'),d.get('changes'))
     c.execute('COMMIT' if p=='/api/access/save' else 'ROLLBACK')
    except BaseException:
     if c.in_transaction:c.execute('ROLLBACK')
     raise
    finally:c.close()
    self.respond(200,res);return
   if p=='/api/update':
    if self.client_address[0] not in ('127.0.0.1','::1'):raise ValueError('Opdatering kun tilladt lokalt')
    if not mac_update_allowed(self.headers):raise ValueError(MAC_UPDATE_UNTESTED_MSG)   # v1.29.0: før noget læses eller ændres
    length=int(self.headers.get('Content-Length','0'))
    if not 0<length<=25_000_000:raise ValueError('Ugyldig ZIP (maks. 25 MB)')
    payload=self.rfile.read(length)
    from updater import validate_package, stage_update
    version=validate_package(payload,VERSION)
    # v1.21.3: databasen skal være sikkert gemt, før programmet stopper. Lykkes det ikke, stoppes opdateringen.
    if not backup_database(force=True):raise ValueError('Opdateringen er stoppet: der kunne ikke laves en sikkerhedskopi af databasen. Intet er ændret. Se Systemloggen.')
    if not db_checkpoint(DB):raise ValueError('Opdateringen er stoppet: databasen er optaget (fx en import eller søgning). Intet er ændret. Vent et øjeblik og prøv igen.')
    staged=stage_update(payload,ROOT,version)
    self.respond(200,{'ok':True,'version':version,'message':'Pakken er kontrolleret. Programmet genstarter og opdaterer.'})
    threading.Thread(target=lambda: (time.sleep(1.0),spawn_detached([sys.executable,str(staged),str(ROOT),str(version),VERSION],ROOT),time.sleep(0.5),self.server.shutdown()),daemon=True).start()
    return
   if p=='/api/customers/save':
    length=int(self.headers.get('Content-Length','0'))
    if not 0<length<30000:raise ValueError('Ugyldige kundedata')
    d=json.loads(self.rfile.read(length));r=customers.save(DB,d)
    self.alog('customer_saved','customer',str(d.get('name') or '')[:160],customer=str(d.get('name') or '')[:160],
              details={'tidligere navn':str(d.get('old_name') or '')[:160],'ansvarlig':str(d.get('owner') or '')[:100]})
    self.respond(200,r);return
   if p=='/api/customers/alias':
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>5000:raise ValueError('Ugyldigt alias')
    d=json.loads(self.rfile.read(length));r=customers.add_alias(DB,d)
    self.alog('alias_saved','customer',str(d.get('customer') or d.get('name') or ''),new=str(d.get('alias') or ''),customer=str(d.get('customer') or d.get('name') or ''))
    self.respond(200,r);return
   if p=='/api/customers/contact':
    length=int(self.headers.get('Content-Length','0'))
    if not 0<length<12000:raise ValueError('Ugyldige kontaktdata')
    d=json.loads(self.rfile.read(length));r=customers.save_contact(DB,d)
    self.alog('contact_saved','customer',str(d.get('customer') or ''),customer=str(d.get('customer') or ''),details={'rolle':str(d.get('role') or '')[:80],'slettet':bool(d.get('delete'))})
    self.respond(200,r);return
   if p=='/api/employees/transfer':
    length=int(self.headers.get('Content-Length','0'))
    if not 0<length<4000:raise ValueError('Ugyldig overdragelse')
    count=transfer_subscriptions(json.loads(self.rfile.read(length)))   # v1.30.0: logges pr. subscription i transaktionen
    self.respond(200,{'ok':True,'count':count});return
   if p=='/api/employees/save':
    length=int(self.headers.get('Content-Length','0'))
    if not 0<length<12000:raise ValueError('Ugyldige medarbejderdata')
    d=json.loads(self.rfile.read(length));eid=save_employee(d)
    self.alog('employee_saved','user',str(eid),new=str(d.get('display_name',''))[:80],details={'aktiv':d.get('active'),'initialer':str(d.get('initials',''))[:30],'ny':not d.get('id')})
    self.respond(200,{'ok':True,'id':eid,'employees':employee_list()});return
   if p=='/api/subscriptions/import':
    length=int(self.headers.get('Content-Length','0'))
    if not 0<length<=30000000:raise ValueError('Ugyldig filstørrelse')
    from urllib.parse import unquote
    filename=unquote(self.headers.get('X-Filename','Subscriptions.xlsx'))[:160]
    if not filename.lower().endswith(('.xlsx','.csv')):raise ValueError('Vælg en .xlsx- eller .csv-fil')
    raw=self.rfile.read(length);parsed=subscriptions.parse_file(raw,filename)
    res=subscriptions.save(DB,filename,parsed)
    # #256 (N1): antal rækker i filen (ikke antal nøgler i svaret fra parse_file, der altid gav 3) + antal subscriptions
    self.alog('import_subs','import',filename,source='import',ref=filename,details={'sha256':hashlib.sha256(raw).hexdigest(),'rækker':parsed.get('rows',len(parsed['items'])),'subscriptions':res['count']})
    self.respond(200,{'ok':True,**res});return
   if p=='/api/subscriptions/edit':
    length=int(self.headers.get('Content-Length','0'))
    if not 0<length<=5000:raise ValueError('Ugyldig ændring')
    data=json.loads(self.rfile.read(length))
    subscriptions.edit(DB,str(data['sub_id']),str(data['field']),str(data.get('value','')))
    self.respond(200,{'ok':True});return
   if p=='/api/ccwr/preview':
    length=int(self.headers.get('Content-Length','0'))
    if not 0<length<=ccwr_lines.MAX_BYTES:raise ValueError(f'Filen er for stor (maks. {ccwr_lines.MAX_MB} MB). Del eksporten i to i CCW-R, fx efter slutdato.')
    from urllib.parse import unquote
    filename=unquote(self.headers.get('X-Filename','LineDetails.xlsx'))[:160]
    if not filename.lower().endswith('.xlsx'):raise ValueError('Vælg CCW-R-eksporten som .xlsx-fil')
    # v1.20.1: large exports (200+ MB) are written to a temporary file in chunks instead of being held in memory.
    import tempfile
    fd,tmp=tempfile.mkstemp(suffix='.xlsx',prefix='ccwr_')
    self.connection.settimeout(120)  # a stalled upload is stopped after 2 minutes without data; the temp file is removed
    try:
     with os.fdopen(fd,'wb') as out:
      left=length
      while left>0:
       chunk=self.rfile.read(min(left,1<<20))
       if not chunk:raise ValueError('Filen blev ikke modtaget helt – prøv igen')
       out.write(chunk);left-=len(chunk)
     self.connection.settimeout(None)
     # #292: kun én forhåndsvisning ad gangen (ellers en dansk besked, 409), korte skrivninger, og opgiver browseren, stopper den her
     with ccwr_lines.preview_slot(filename,self.client_alive) as slot:
      result=ccwr_lines.preview(DB,tmp,filename,slot=slot)
      # #208: advarsler for kontrol 1 og 6 (samme beregning som Datakontrol). Kun aflæsning – en fejl her standser ikke importen.
      try:result['datakontrol']=datakontrol.preview(DB,result['token'],slot=slot)
      except Exception as exc:
       if not slot['stop'].is_set():log_failure('datakontrol-forhåndsvisning',exc)
       result['datakontrol']=None
      if ccwr_lines.abandoned(slot):
       ccwr_lines.cancel(DB,result['token']);raise ccwr_lines.Stopped()
    except ccwr_lines.Busy as e:self.respond(409,{'error':str(e),'busy':True});return
    except ccwr_lines.Stopped:   # browseren venter ikke længere – intet svar; det, der nåede at blive skrevet, er fjernet
     logging.warning('CCW-R-forhåndsvisning stoppet: browseren venter ikke længere (#292)');self.close_connection=True;return
    except OSError:raise ValueError('Upload af filen blev afbrudt – prøv igen')
    finally:
     try:os.remove(tmp)
     except OSError:pass
    self.respond(200,result);return
   if p in ('/api/ccwr/confirm','/api/ccwr/cancel'):
    length=int(self.headers.get('Content-Length','0'))
    if not 0<length<=2000:raise ValueError('Ugyldig forespørgsel')
    data=json.loads(self.rfile.read(length))
    if p=='/api/ccwr/cancel':self.respond(200,ccwr_lines.cancel(DB,data.get('token','')));return
    # #200: sletter bekræftelsen gemte nul-linjer (minor uden Service SKU i Services), tages en sikkerhedskopi først – ellers intet
    if ccwr_lines.purge_pending(DB,data.get('token',''),data.get('force_category','')) and not backup_database(force=True):
     raise ValueError('Importen er stoppet: der kunne ikke laves en sikkerhedskopi af databasen. Intet er ændret.')
    res=ccwr_lines.confirm(DB,data.get('token',''),data.get('filename',''),data.get('report_date',''),data.get('force_category',''))
    for cat in (res.get('counts') or {}) if isinstance(res,dict) else ():   # #175: de ekstra Cisco-kolonner findes nu, ikke ved første visning
     if cat in ('service','license','subscription'):
      try:ccwr_lines.raw_headings(DB,cat)
      except Exception as exc:log_failure('ccwr-kolonner',exc)
    self.alog('import_ccwr','import',str(data.get('filename',''))[:160],source='import',ref=str(data.get('filename',''))[:160],
              details={k:res.get(k) for k in ('category','count','new','changed','report_date','import_id') if isinstance(res,dict) and k in res})
    self.respond(200,res);return
   if p=='/api/pmc/import':
    length=int(self.headers.get('Content-Length','0'))
    if not 0<length<=35_000_000:raise ValueError('Ugyldig PMC-filstørrelse')
    from urllib.parse import unquote
    filename=unquote(self.headers.get('X-Filename','PMC.xlsx'))[:160]
    if not filename.lower().endswith('.xlsx'):raise ValueError('Vælg en .xlsx-fil')
    raw=self.rfile.read(length)
    # #66: samme felt til PMC-ark og QS-fil. Filtypen genkendes på faner og overskrifter (ikke filnavnet). En QS-fil
    # giver kun en forhåndsvisning – intet gemmes, før den bekræftes (/api/qs/confirm). PMC-arket læses som hidtil.
    kind=qs.detect(raw)
    if kind['kind']=='qs':
     self.respond(200,qs.preview(DB,raw,filename,self.profile_name(),kind['sheet']));return
    items,meta=pmc.import_pmc(raw)
    st={}
    iid=pmc.save_import(DB,filename,items,meta,st)
    self.alog('import_pmc','import',filename,source='import',ref=filename,details={'sha256':hashlib.sha256(raw).hexdigest(),'rækker':len(items),'import_id':iid})
    self.respond(200,{'ok':True,'id':iid,'count':len(items),'mapping':meta['mapping'],'edits':st});return
   if p in ('/api/qs/confirm','/api/qs/cancel'):   # #66
    length=int(self.headers.get('Content-Length','0'))
    if not 0<length<=2000:raise ValueError('Ugyldig forespørgsel')
    data=json.loads(self.rfile.read(length))
    if p=='/api/qs/cancel':self.respond(200,qs.cancel(DB,data.get('token','')));return
    if not backup_database(force=True):raise ValueError('Importen er stoppet: der kunne ikke laves en sikkerhedskopi af databasen. Intet er ændret.')
    try:res=qs.confirm(DB,data.get('token',''),self.profile_name())
    except qs.Stale as e:self.respond(409,{'error':str(e),'stale':True});return
    self.respond(200,res);return
   if p in ('/api/kundematch/decide','/api/kundematch/card'):   # #295 (krav 6): Kundematch er afløst af kundekortet – afgørelser bevares (krav 21), nye gemmes ikke
    self.respond(410,{'error':'Kundematch er afløst af kundekortet på Navision-debitorer (#295). Læg debitorer sammen og under hinanden på kundekortet i Kundekartoteket. Intet er gemt.','gone':True});return
   if p in ('/api/kundekort/preview','/api/kundekort/act'):   # #295: rettighed i FUNC_POST (Koncernstruktur – rette), spærret under "Se som …", log i samme transaktion
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>5000:raise ValueError('Ugyldig forespørgsel')
    data=json.loads(self.rfile.read(length))
    if not isinstance(data,dict):raise ValueError('Ugyldig forespørgsel')
    if p.endswith('/preview'):
     renewal.rebuild(DB)
     with sqlite3.connect(DB) as c:_,res=kundekort.plan_action(c,data)
     self.respond(200,res);return
    try:res=kundekort.act(DB,data,self.profile_name())
    except kundekort.Conflict as e:self.respond(409,{'error':str(e),'stale':True});return
    self.respond(200,res);return
   if p in ('/api/kundekort/info','/api/kundekort/contact','/api/kundekort/alias'):   # #295 A2 (E2): ansvarlig, note og kontakter pr. debitor; alias på kortet
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>20000:raise ValueError('Ugyldig forespørgsel')
    data=json.loads(self.rfile.read(length))
    if not isinstance(data,dict):raise ValueError('Ugyldig forespørgsel')
    if p.endswith('/info'):
     res=kundekort.save_info(DB,data)
     self.alog('koncern_saved','koncern','DEB:'+res['debitor'],details={'debitor':res['debitor'],'ansvarlig':str(data.get('owner') or '')[:100]})
    elif p.endswith('/contact'):
     res=kundekort.save_contact(DB,data)
     self.alog('koncern_contact','koncern','DEB:'+res['debitor'],details={'debitor':res['debitor'],'role':str(data.get('role') or '')[:80]})   # navn/e-mail logges ikke
    else:
     res=kundekort.add_alias(DB,data,self.profile_name())
     self.alog('alias_saved','customer','DEB:'+res['debitor'],new=res['alias'])
    if p.endswith('/info'):
     try:renewal.rebuild(DB)   # trin 7 (Kundekartotek) bruger den øverste debitors ansvarlige (cust_groups indgår i kontrolnøglen)
     except Exception:pass
    self.respond(200,res);return
   if p in ('/api/koncern/save','/api/koncern/link','/api/koncern/move','/api/koncern/contact'):
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>20000:raise ValueError('Ugyldig forespørgsel')
    data=json.loads(self.rfile.read(length))
    fn={'/api/koncern/save':koncern.save_group,'/api/koncern/link':koncern.link_name,'/api/koncern/move':koncern.move_entity,'/api/koncern/contact':koncern.save_contact}[p]
    res=fn(DB,data)
    ak={'/api/koncern/save':'koncern_saved','/api/koncern/link':'koncern_link','/api/koncern/move':'koncern_move','/api/koncern/contact':'koncern_contact'}[p]
    keep=('key','group_key','entity_key','owner','role') if ak=='koncern_contact' else ('key','group_key','entity_key','name','owner')
    self.alog(ak,'koncern',str(data.get('key') or data.get('group_key') or '')[:200],
              details={k:str(v)[:160] for k,v in data.items() if k in keep})   # kontaktpersoners navn/e-mail logges ikke
    self.respond(200,res);return
   if p=='/api/home/target':
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>2000:raise ValueError('Ugyldigt mål')
    d=json.loads(self.rfile.read(length));res=home.set_target(DB,d)
    self.alog('target_set','target',f"{d.get('quarter','')}|{d.get('owner','')}",new=str(d.get('amount','')),details={'kvartal':str(d.get('quarter','')),'medarbejder':str(d.get('owner','')) or 'teamet'})
    self.respond(200,res);return
   if p=='/api/ea2/edit':
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>5000:raise ValueError('Ugyldig EA-ændring')
    data=json.loads(self.rfile.read(length))
    res=ea_engine.update(DB,str(data.get('key','')),str(data.get('status','')),str(data.get('note','')))
    self.alog('ea_status','ea',str(data.get('key',''))[:200],new=str(data.get('status','')),reason=str(data.get('note',''))[:500])
    self.respond(200,res);return
   if p=='/api/ea/edit':
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>5000:raise ValueError('Ugyldig EA-ændring')
    data=json.loads(self.rfile.read(length))
    ea_finder.update(DB,str(data.get('customer','')),str(data.get('status','')),str(data.get('note','')))
    self.alog('ea_status','ea',str(data.get('customer',''))[:200],new=str(data.get('status','')),reason=str(data.get('note',''))[:500],customer=str(data.get('customer',''))[:200])
    self.respond(200,{'ok':True});return
   if p=='/api/renewal/threshold':
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>2000:raise ValueError('Ugyldig værdi')
    data=json.loads(self.rfile.read(length))
    out=renewal.set_threshold(DB,data.get('value','')) if 'value' in data else {'ok':True}
    if 'currency' in data:out|=renewal.set_currency(DB,data.get('currency',''))
    if 'switch_date' in data:out|=renewal.set_switch_date(DB,data.get('switch_date',''))
    self.alog('setting_changed','setting','fornyelse',new=json.dumps({k:data[k] for k in ('value','currency','switch_date') if k in data},ensure_ascii=False))
    self.respond(200,out);return
   if p=='/api/fx/markup':
    length=int(self.headers.get('Content-Length','0'))
    if not 0<length<500:raise ValueError('Ugyldigt tillæg')
    mk=fx_net.set_markup(DB,json.loads(self.rfile.read(length)).get('markup'))
    self.alog('setting_changed','setting','valutatillæg',new=str(mk))
    self.respond(200,{'markup':mk});return
   if p=='/api/pmc/follow':
    # v1.22.0: "Følg PMC-arket igen" i PMC-ark-visningen (linjens id i det seneste PMC-ark er stabilt mellem visninger)
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>2000:raise ValueError('Ugyldig ændring')
    data=json.loads(self.rfile.read(length))
    if str(data.get('field','')) in ('','customer_status'):   # #63: "Følg PMC-arket igen" må ikke frigive en bookinglås
     import locks
     with sqlite3.connect(DB) as c0:
      c0.row_factory=sqlite3.Row
      rr=c0.execute('SELECT * FROM renewal_rows WHERE pmc_id=? ORDER BY minor, rid LIMIT 1',(int(data['id']),)).fetchone()
      xl=c0.execute("SELECT COALESCE(xl_status,'') FROM pmc_rows WHERE id=?",(int(data['id']),)).fetchone()
      msg=locks.guard_status_change(c0,dict(rr),xl[0] if xl else '') if rr and xl and xl[0]!=(rr['customer_status'] or '') else ''
     if msg:raise ValueError(msg+' Intet er ændret.')
    done=pmc.follow_pmc(DB,int(data['id']),str(data.get('field','')))
    renewal.sync_pmc_row(DB,int(data['id']))
    self.respond(200,{'ok':True,'followed':done});return
   if p=='/api/notifications/mark':   # #64: læs/ulæst/slet ændrer kun beskeden
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>2000:raise ValueError('Ugyldig forespørgsel')
    self.respond(200,deadlines.mark(DB,json.loads(self.rfile.read(length)),self.profile_name()));return
   if p=='/api/link-report/xlsx':   # v1.35.1 (#80): koblingsresultatet som Excel (det, vinduet viser)
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>3000000:raise ValueError('Ugyldig forespørgsel')
    data=json.loads(self.rfile.read(length))
    try:self.need('quotes_renewal','view')
    except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True});return
    payload=make_link_report_xlsx(data)
    self.alog('export','export','koblingsresultat',ref=str(data.get('ref') or '')[:80],details={'linjer':len(data.get('rows') or [])})
    name='Koblingsresultat_'+clean_name(data.get('ref') or 'tilbud')+'_'+datetime.date.today().isoformat()+'.xlsx'
    self.send_response(200);self.send_header('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');self.send_header('Content-Disposition',f'attachment; filename="{name}"');self.send_header('Content-Length',str(len(payload)));self.end_headers();self.wfile.write(payload);return
   if p=='/api/quotes/cancel-booking':   # #77: "Annullér booking…" – rettighed, årsag, valg pr. linje, log i samme transaktion
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>400000:raise ValueError('Ugyldig forespørgsel')
    data=json.loads(self.rfile.read(length))
    with sqlite3.connect(DB) as c:k0=c.execute("SELECT COALESCE(kind,'renewal') FROM quotes WHERE id=?",(data.get('quote_id'),)).fetchone()
    if not k0:raise ValueError('Tilbuddet findes ikke')
    try:self.need('quotes_'+('ea' if k0[0]=='ea' else 'renewal'))
    except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True});return
    try:res=quote_sync.cancel(DB,int(data['quote_id']),data,self.profile_name())
    except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True});return
    except quote_sync.Conflict as e:self.respond(409,{'error':str(e),**getattr(e,'data',{})});return
    self.respond(200,res);return
   if p=='/api/quotes/extend':   # #64: forlæng tilbuddets interne behandlingsfrist (årsag påkrævet, log i samme transaktion)
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>4000:raise ValueError('Ugyldig forespørgsel')
    data=json.loads(self.rfile.read(length))
    with sqlite3.connect(DB) as c:k0=c.execute("SELECT COALESCE(kind,'renewal') FROM quotes WHERE id=?",(data.get('quote_id'),)).fetchone()
    if not k0:raise ValueError('Tilbuddet findes ikke')
    try:self.need('quotes_'+('ea' if k0[0]=='ea' else 'renewal'))
    except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True});return
    try:res=deadlines.extend_quote(DB,data,activity.current()[0])
    except deadlines.Conflict as e:self.respond(409,{'error':str(e),**getattr(e,'data',{})});return
    renewal._changed(DB)
    self.respond(200,res);return
   if p=='/api/baskets/compare/preview':   # v1.37.0 (#74, PR 2): sammenhold med CCWR-eksport – forhåndsvisning, intet gemmes
    from urllib.parse import parse_qs,unquote
    args={k:v[0] for k,v in parse_qs(urlparse(self.path).query).items()}
    length=int(self.headers.get('Content-Length','0'))
    if not 0<length<=15_000_000:raise ValueError('Ugyldig filstørrelse (maks. 15 MB)')
    raw=self.rfile.read(length)
    lines,qn=compare_file(raw)
    try:res=basket_compare.preview(DB,int(args.get('id','0') or 0),lines,unquote(self.headers.get('X-Filename','')),hashlib.sha256(raw).hexdigest(),qn)
    except baskets.Conflict as e:self.respond(409,{'error':str(e),**getattr(e,'data',{})});return
    self.respond(200,res);return
   if p=='/api/baskets/compare/confirm':   # v1.37.0 (#74, PR 2): gem sammenholdningen – alt eller intet, log i samme transaktion
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>2_000_000:raise ValueError('Ugyldig forespørgsel')
    data=json.loads(self.rfile.read(length))
    try:res=basket_compare.confirm(DB,data,activity.current()[0])
    except baskets.Conflict as e:self.respond(409,{'error':str(e),**getattr(e,'data',{})});return
    renewal._changed(DB)
    self.respond(200,res);return
   if p in ('/api/baskets/move','/api/baskets/remove','/api/baskets/update','/api/baskets/close','/api/baskets/reopen','/api/baskets/extend'):   # v1.31.0 (#59/#62): rettighed i FUNC_POST; log i samme transaktion
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>400000:raise ValueError('Ugyldig forespørgsel')
    data=json.loads(self.rfile.read(length))
    actor=activity.current()[0]
    fn={'/api/baskets/move':baskets.move,'/api/baskets/remove':baskets.remove,'/api/baskets/update':baskets.update,
        '/api/baskets/close':baskets.close,'/api/baskets/reopen':baskets.reopen,'/api/baskets/extend':baskets.extend}[p]
    try:res=fn(DB,data,actor)
    except renewal.Stale as e:self.respond(409,{'error':str(e),'stale':True});return
    except baskets.Conflict as e:self.respond(409,{'error':str(e),**getattr(e,'data',{})});return
    if not res.get('dry_run'):renewal._changed(DB)
    self.respond(200,res);return
   if p=='/api/renewal/edit':
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>200000:raise ValueError('Ugyldig ændring')
    data=json.loads(self.rfile.read(length))
    # v1.21.3: markeringer skal høre til den udgave af overblikket, der blev vist – renewal.update afviser manglende,
    # tomme og forældede udgavenumre (409), så gamle linje-ID'er aldrig kan ramme andre linjer
    try:self.respond(200,renewal.update(DB,data))
    except renewal.Stale as e:self.respond(409,{'error':str(e),'stale':True})
    return
   if p in ('/api/renewal/owner/preview','/api/renewal/owner/save'):   # #229: Se og rette på Fornyelsesoverblik (FUNC_POST), spærret under "Se som …", log i samme transaktion
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>10000:raise ValueError('Ugyldig forespørgsel')
    data=json.loads(self.rfile.read(length))
    import owner_rules
    if p.endswith('/preview'):
     renewal.rebuild(DB)
     with sqlite3.connect(DB) as c:res=owner_rules.plan(c,DB,data);res.pop('_rule_ids',None)
     with sqlite3.connect(DB) as c:res['can_kundematch']=users.can(c,self.profile_name(),'koncern','edit')
     self.respond(200,res);return
    try:self.respond(200,owner_rules.save(DB,data,activity.current()[0]))
    except owner_rules.Conflict as e:self.respond(409,{'error':str(e),'stale':True,'preview':e.data})
    return
   if p=='/api/renewal/coverage-seen':   # #88 del 1: afvigelse mellem bookede dækning og Ciscos nye dato er set – redigeringsret (FUNC_POST), kun log
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>10000:raise ValueError('Ugyldig forespørgsel')
    try:self.respond(200,quote_sync.coverage_seen(DB,json.loads(self.rfile.read(length))))
    except quote_sync.Conflict as e:self.respond(409,{'error':str(e),'stale':True})   # AFL-120-2: forældet visning – intet logget
    return
   if p=='/api/renewal/release-booked':   # #63: "Ophæv manuel Booket" – redigeringsret (FUNC_POST), årsag, log i samme transaktion
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>200000:raise ValueError('Ugyldig forespørgsel')
    import locks
    try:self.respond(200,locks.release_manual(DB,json.loads(self.rfile.read(length))))
    except renewal.Stale as e:self.respond(409,{'error':str(e),'stale':True})
    return
   if p=='/api/pmc/edit':
    length=int(self.headers.get('Content-Length','0'))
    if length<=0 or length>5000:raise ValueError('Ugyldig ændring')
    data=json.loads(self.rfile.read(length))
    pmc.update_line(DB,int(data['id']),str(data['field']),str(data.get('value','')),str(data.get('reason') or ''),enforce=True)   # #63: årsag + bookinglås
    renewal.sync_pmc_row(DB,int(data['id']))
    self.respond(200,{'ok':True});return
   if p=='/api/preview-import':
    length=int(self.headers.get('Content-Length','0'))
    if not 0<length<=15_000_000:raise ValueError('Ugyldig filstørrelse (maks. 15 MB)')
    self.respond(200,preview_xlsx(self.rfile.read(length)));return
   if p=='/api/import':
    length=int(self.headers.get('Content-Length','0'))
    if length>15_000_000:raise ValueError('Filen er for stor (maks. 15 MB)')
    from urllib.parse import unquote
    lines_all=parse_xlsx(self.rfile.read(length))
    # v1.11.7: only the chosen legal end customer's lines may enter the quote.
    # #272 (ejerens beslutning 06-11-2026): or all lines, when every line has the same End Customer GU (X-End-Customer-Group).
    lines,scope=import_scope(lines_all,unquote(self.headers.get('X-End-Customer','')).strip(),
                             unquote(self.headers.get('X-End-Customer-Group','')).strip())
    info=getattr(lines_all,'list_info',None) or {}
    if info:info=dict(info,lines=len(lines),with_price=sum(1 for x in lines if x.get('list_usd')))
    self.respond(200,dict(scope,lines=lines,list_price=info,version=VERSION));return
   if p=='/api/hwcalc/xlsx':   # #291 (v1.57.0): Beregning HW Support – Se på EA-team-tilbud; eksport = visning; intet gemmes, kun log uden kundedata
    try:self.need('quotes_ea','view')
    except users.Forbidden as e:self.respond(403,{'error':str(e),'forbidden':True});return
    length=int(self.headers.get('Content-Length','0') or 0)
    try:
     if length>hwcalc.MAX_BYTES:raise hwcalc.HwError('Filen er for stor.','Filen må højst fylde 15 MB.')
     name,payload,info=hwcalc.build(self.rfile.read(length) if length>0 else b'',dktime.today())
    except hwcalc.HwError as e:self.respond(400,{'error':str(e),'title':e.title,'hint':e.hint});return
    self.alog('export','export','beregning-hw-support',ref='Beregning HW Support (Excel)',details={'linjer':info['lines'],'kan ikke beregnes':info['cannot']})
    from urllib.parse import quote
    self.send_response(200);self.send_header('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    self.send_header('Content-Disposition',f"attachment; filename=\"{name.encode('ascii','replace').decode()}\"; filename*=UTF-8''{quote(name)}")
    self.send_header('X-HW-Lines',str(info['lines']));self.send_header('X-HW-Cannot',str(info['cannot']))
    self.send_header('Content-Length',str(len(payload)));self.end_headers();self.wfile.write(payload);return
   if p=='/api/settings/proxy':
    length=int(self.headers.get('Content-Length','0'))
    if not 0<length<2000:raise ValueError('Ugyldig proxyindstilling')
    self.respond(200,{'ok':True,'proxy':fx_net.set_proxy(DB,json.loads(self.rfile.read(length)).get('proxy',''))});return
   if p=='/api/fx/test':
    self.rfile.read(int(self.headers.get('Content-Length','0') or 0))
    self.respond(200,fx_net.connection_test(DB));return
   if p=='/api/backups/now':
    self.rfile.read(int(self.headers.get('Content-Length','0') or 0))
    t=backup_database(force=True)
    if not t:raise ValueError('Backup kunne ikke laves. Se Systemloggen.')
    self.respond(200,{'ok':True,'name':t.name,**backup_list()});return
   data=json.loads(self.rfile.read(int(self.headers.get('Content-Length','0'))))
   if p=='/api/calculate':self.respond(200,{'lines':calculate(data['lines'],data['dg'],data['fx'],data.get('currency','DKK'),data.get('currency_rate'))});return
   if p=='/api/kundekort/quote-debitors':   # #295 A3 (E6): kun læsning – hvilke debitorer tilbuddets linjer ligger på (Se på et tilbudsmodul)
    with sqlite3.connect(DB) as c:
     nm=self.profile_name()
     if not (users.can(c,nm,'quotes_renewal','view') or users.can(c,nm,'quotes_ea','view')):self.respond(403,{'error':'Kræver Se-adgang til tilbud.','forbidden':True});return
    self.respond(200,kundekort.quote_debitors(DB,data.get('lines') if isinstance(data,dict) else [],str(data.get('debitor') or '')[:40] if isinstance(data,dict) else ''));return   # #295 B2: også forslaget for feltet Debitor nr.
   if p=='/api/autosave':
    payload=data.get('payload')
    with sqlite3.connect(DB) as c:
     if payload is None:c.execute('DELETE FROM quote_autosave WHERE slot=?',('current',))
     else:
      if not isinstance(payload,dict) or len(json.dumps(payload))>3000000:raise ValueError('Ugyldig eller for stor kladde')
      c.execute('INSERT INTO quote_autosave(slot,payload,updated) VALUES(?,?,?) ON CONFLICT(slot) DO UPDATE SET payload=excluded.payload,updated=excluded.updated',('current',json.dumps(payload),datetime.datetime.now().isoformat(timespec='seconds')))
    self.respond(200,{'ok':True});return
   if p=='/api/save':
    self.need('quotes_'+('ea' if str(data.get('kind',''))=='ea' else 'renewal'))   # v1.25.0: rettighed før alt andet
    lines=calculate(data['lines'],data['dg'],data['fx'],data.get('currency','DKK'),data.get('currency_rate'));
    if not any(x.get('excluded') is not True for x in lines):raise ValueError('Tilbuddet skal have mindst én aktiv servicelinje')
    name=str(data.get('name','')).strip();draft=str(data.get('draft','')).strip();debtor=str(data.get('debtor_number','')).strip()
    qkind='ea' if str(data.get('kind',''))=='ea' else 'renewal'
    if data.get('quote_id') is not None:   # et eksisterende tilbud: rettigheden følger tilbuddets egen type
     with sqlite3.connect(DB) as c0:
      k0=c0.execute('SELECT kind FROM quotes WHERE id=?',(int(data['quote_id']),)).fetchone()
     if k0:self.need('quotes_'+('ea' if (k0[0] or '')=='ea' else 'renewal'))
    # #89 (ejerens korrektion 26-10-2026): "Vis listepris og rabat" findes kun på Renewal-tilbud (også når et eksisterende
    # EA-tilbud gemmes). Det gamle felt include_cost fra browseren ignoreres – kostpris kommer aldrig i kundetilbuddet.
    show_list=data.get('show_list') is True
    if show_list and (qkind=='ea' or (data.get('quote_id') is not None and k0 and (k0[0] or '')=='ea')):
     raise ValueError('Listepris og rabat kan kun vises i Renewal-tilbud. Intet er gemt.')
    if qkind=='ea':debtor=''  # v1.17.0: Cisco EA Team – no Navision debtor/journal
    if qkind=='ea' and not draft:raise ValueError('Tilbudsreference mangler. Importér Cisco EA-filen igen.')
    if not name or not draft:raise ValueError('Kunde og Navision-kladdenummer er påkrævet')
    if not str(data.get('owner','')).strip():raise ValueError('Ansvarlig medarbejder skal vælges')
    if not str(data.get('fx_date','')).strip():raise ValueError('Kursdato skal udfyldes')

    if len(debtor)>50:raise ValueError('Debitornummer er for langt')
    if len(name)>160 or len(draft)>80:raise ValueError('Kunde eller Navision-kladdenummer er for langt')
    language=str(data.get('language','da')).lower()
    if language not in ('da','en'):raise ValueError('Ugyldigt tilbudssprog')
    pp=str(data.get('price_protection') or '').strip()
    if pp:
     try:datetime.date.fromisoformat(pp)
     except ValueError:raise ValueError('Ugyldig Price Protection-dato')
    with sqlite3.connect(DB) as c:
     mode=str(data.get('save_mode','update'))
     if mode not in ('update','new_version'):raise ValueError('Ukendt gemmetype')
     existing_id=data.get('quote_id')
     if mode=='update' and existing_id is not None:
      try: existing_id=int(existing_id)
      except (ValueError,TypeError):raise ValueError('Ugyldigt tilbuds-ID')
      old=c.execute('SELECT id,draft,version,archived,deleted FROM quotes WHERE id=?',(existing_id,)).fetchone()
      prev_cur=c.cursor();prev_cur.row_factory=sqlite3.Row
      prev=dict(prev_cur.execute('SELECT * FROM quotes WHERE id=?',(existing_id,)).fetchone())
      if old is None or old[3] or old[4]:raise ValueError('Tilbuddet findes ikke eller er arkiveret/slettet')
      if old[1]!=draft:raise ValueError('Kladdenummeret er ændret. Brug Gem som ny version for at undgå at overskrive forkert tilbud.')
      bk=c.execute("SELECT COALESCE(booked_at,''),COALESCE(booked_by,'') FROM quotes WHERE id=?",(existing_id,)).fetchone()
      if bk[0] and not data.get('confirm_booked'):   # v1.28.0 (#50): et booket tilbud ændres kun efter aktiv bekræftelse
       raise quote_sync.Conflict(f"Tilbuddet er booket ({bk[0][:16].replace('T',' ')}{' af '+bk[1] if bk[1] else ''}). Bekræft, at du vil ændre det. "
                                 'Linjerne i Fornyelsesoverblikket beholder Booket.',booked=True)
      fx_meta=check_fx_meta(data,c.execute('SELECT fx,fx_date,fx_meta FROM quotes WHERE id=?',(existing_id,)).fetchone())
      c.execute('UPDATE quotes SET fx_meta=? WHERE id=?',(fx_meta,existing_id))
      log_fx_event(c,existing_id,data['fx'],fx_meta)
      c.execute('UPDATE quotes SET price_protection=?,debtor_number=?,name=?,dg=?,fx=?,fx_date=?,currency=?,currency_rate=?,language=?,source=?,lines=?,owner=?,status=?,show_list=? WHERE id=?',
       (pp,debtor,name,str(data['dg']),str(data['fx']),str(data.get('fx_date','')),str(data.get('currency','DKK')),str(data.get('currency_rate') or (data['fx'] if data.get('currency','DKK')=='DKK' else '1' if data.get('currency')=='USD' else '')),language,str(data.get('source','')),json.dumps(lines),str(data.get('owner','')),str(data.get('status','Kladde')),int(show_list),existing_id))
      after_cur=c.cursor();after_cur.row_factory=sqlite3.Row
      after=dict(after_cur.execute('SELECT * FROM quotes WHERE id=?',(existing_id,)).fetchone())
      ka,kb=quote_diff(quote_summary(prev),quote_summary(after),prev.get('lines'),after.get('lines'))
      if ka:log_quote(c,'quote_updated',existing_id,ka,kb)   # v1.30.0: alle ændrede felter (fx prisbeskyttelse, debitornummer)
      c.commit()   # v1.28.0: gemt, før linjerne i Fornyelsesoverblikket opdateres (egen transaktion)
      sync=self.quote_sync(existing_id)   # v1.28.0 (#50) – kun Renewal-tilbud
      self.respond(200,{'version':old[2],'id':existing_id,'message':'Tilbud opdateret','sync':sync,'show_list':show_list});return
     # "Gem som ny version" af et eksisterende tilbud: kontrollér mod seneste version; helt nyt tilbud: ingen undtagelser
     bk=quote_sync.draft_booked(c,qkind,draft)
     if bk and not data.get('confirm_booked'):   # v1.28.0 (#50): ny version ophæver ikke bookingen, men kræver bekræftelse
      raise quote_sync.Conflict(f'Version {bk[1]} af tilbuddet er booket. Bekræft, at du vil gemme en ny version. Bookingen og linjernes Booket-status bevares.',booked=True)
     prior=c.execute("SELECT fx,fx_date,fx_meta FROM quotes WHERE draft=? AND COALESCE(kind,'renewal')=? AND COALESCE(deleted,0)=0 ORDER BY version DESC LIMIT 1",(draft,qkind)).fetchone() if mode=='new_version' else None
     fx_meta=check_fx_meta(data,prior)
     previous=c.execute("SELECT MAX(version) FROM quotes WHERE draft=? AND COALESCE(kind,'renewal')=?",(draft,qkind)).fetchone()[0] or 0
     version=previous+1
     # #89: en kopi til et andet tilbud (andet kladdenummer end det åbnede) starter med "Vis listepris og rabat" slået fra –
     # medmindre brugeren har bekræftet valget for netop denne kopi (show_list_ack fra bekræftelsen i browseren)
     if show_list and data.get('quote_id') is not None and not data.get('show_list_ack'):
      src=c.execute('SELECT draft FROM quotes WHERE id=?',(int(data['quote_id']),)).fetchone()
      if src and (src[0] or '')!=draft:show_list=False
     c.execute('INSERT INTO quotes(kind,price_protection,debtor_number,name,draft,dg,fx,fx_date,currency,currency_rate,language,version,created,source,lines,owner,status,show_list) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)',(qkind,pp,debtor,name,draft,str(data['dg']),str(data['fx']),str(data.get('fx_date','')),str(data.get('currency','DKK')),str(data.get('currency_rate') or (data['fx'] if data.get('currency','DKK')=='DKK' else '1' if data.get('currency')=='USD' else '' )),language,version,datetime.datetime.now().isoformat(timespec='seconds'),str(data.get('source','')),json.dumps(lines),str(data.get('owner','')),str(data.get('status','Kladde')),int(show_list)))
     saved_id=c.execute('SELECT last_insert_rowid()').fetchone()[0]
     # #75 PR B: tilbud fra gentegningskladde – henvisning til kladden og sammenholdningen (ny tilbud fra kladden), ellers
     # arver en ny version henvisningen fra kladdenummerets tidligere versioner. Kun Renewal-tilbud.
     if qkind=='renewal':
      inh=c.execute("SELECT basket_id,basket_compare_id FROM quotes WHERE draft=? AND COALESCE(kind,'renewal')='renewal' AND basket_id IS NOT NULL AND id<>? "
                    'ORDER BY version DESC LIMIT 1',(draft,saved_id)).fetchone()
      link=None
      if data.get('basket_compare_id') not in (None,''):
       link=basket_compare.link_for_save(c,data['basket_compare_id'])
       if inh and inh[0]!=link[0]:raise ValueError('Kladdenummeret hører allerede til en anden gentegningskladde. Brug et nyt Navision-kladdenummer. Intet er gemt.')
      elif inh:link=inh
      if link:c.execute('UPDATE quotes SET basket_id=?,basket_compare_id=? WHERE id=?',(link[0],link[1],saved_id))
     c.execute('UPDATE quotes SET fx_meta=? WHERE id=?',(fx_meta,saved_id))
     log_fx_event(c,saved_id,data['fx'],fx_meta)
     new_cur=c.cursor();new_cur.row_factory=sqlite3.Row
     log_quote(c,'quote_created' if version==1 else 'quote_new_version',saved_id,None,quote_summary(dict(new_cur.execute('SELECT * FROM quotes WHERE id=?',(saved_id,)).fetchone())))   # v1.30.0
     deadlines.ensure_quotes(c)   # #64: fristen regnes fra oprettelsesdatoen og gemmes én gang (samme transaktion)
    sync=self.quote_sync(saved_id) if qkind=='renewal' else None   # v1.28.0 (#50)
    self.respond(200,{'version':version,'id':saved_id,'message':'Tilbudsversion gemt lokalt','sync':sync,'show_list':show_list});return
   if p=='/api/quote-action':
    qid=int(data['id']);action=data['action']
    if action not in ('status','owner','archive','restore','trash','untrash','book','reopen'):raise ValueError('Ukendt handling')
    with sqlite3.connect(DB) as c:
     old=c.execute("SELECT owner,kind,COALESCE(booked_at,''),status FROM quotes WHERE id=?",(qid,)).fetchone()
     if old is None:raise ValueError('Tilbud ikke fundet')
     self.need('quotes_'+('ea' if (old[1] or '')=='ea' else 'renewal'))   # v1.25.0
    # v1.28.0 (#50): Booket og Genåbn – samme serverhandling bag knappen i oversigten og knappen i tilbuddet
    if action=='book':
     self.need('renewal')   # booking ændrer status i Fornyelsesoverblikket
     res=quote_sync.book(DB,qid,self.profile_name(),bool(data.get('confirm')),bool(data.get('ack_overlap')))
     if not data.get('confirm') and isinstance(res.get('plan'),dict):   # #295 A3 (E6, review AFL-303-2): advarslen for netop dette tilbud
      try:res['plan']['debitor_warning']=kundekort.quote_warning(DB,qid).get('text','')
      except Exception:res['plan']['debitor_warning']=''
     if data.get('confirm') and not res.get('dry_run'):   # #75 PR B: forslag om at afslutte gentegningskladden (brugeren vælger selv)
      with sqlite3.connect(DB) as c:
       bid=c.execute('SELECT basket_id FROM quotes WHERE id=?',(qid,)).fetchone()
      if bid and bid[0]:
       try:res['suggest_close']=basket_compare.close_suggestion(DB,bid[0])
       except ValueError:pass
     self.respond(200,res);return
    if action=='reopen':
     if not data.get('confirm'):raise ValueError('Genåbning skal bekræftes')
     self.respond(200,quote_sync.reopen(DB,qid,self.profile_name()));return
    if old[2] and action in ('status','trash') and not data.get('confirm_booked') and not (action=='status' and str(data.get('value',''))==old[3]):
     raise quote_sync.Conflict('Tilbuddet er booket. Bekræft ændringen – linjerne i Fornyelsesoverblikket beholder Booket.',booked=True)
    with sqlite3.connect(DB) as c:
     if action in ('status','owner'):
      value=str(data.get('value','')).strip()[:120]
      if action=='status' and value not in ('Kladde','Sendt til kunden','Afventer svar','Godkendt','Afvist','Fravalgt','Udløbet'):raise ValueError('Ukendt status')
      if action=='owner' and value!=str(old[0] or ''):
       c.execute('INSERT INTO owner_events(quote_id,previous_owner,new_owner,changed_at) VALUES(?,?,?,?)',(qid,str(old[0] or ''),value,datetime.datetime.now().isoformat(timespec='seconds')))
      c.execute(f'UPDATE quotes SET {action}=? WHERE id=?',(value,qid))
      before=str((old[0] if action=='owner' else old[3]) or '')   # v1.30.0 + v1.28.0: old=(owner,kind,booked_at,status)
      if before!=value:log_quote(c,'quote_'+action,qid,before,value)   # v1.30.0
     else:
      column='archived' if action in ('archive','restore') else 'deleted'
      cur=c.execute(f'SELECT COALESCE({column},0) FROM quotes WHERE id=?',(qid,)).fetchone()[0]
      c.execute(f'UPDATE quotes SET {column}=? WHERE id=?',(1 if action in ('archive','trash') else 0,qid))
      if int(cur or 0)!=(1 if action in ('archive','trash') else 0):log_quote(c,'quote_'+action,qid)   # v1.30.0
    renewal.quotes_changed(DB)   # v1.28.0: ansvarlig fra tilbud følger med (fx papirkurv/gendan)
    self.respond(200,{'ok':True});return
   self.respond(404,{'error':'Ikke fundet'})
  except users.Forbidden as e:
   self.respond(403,{'error':str(e),'forbidden':True})
  except users.Stale as e:   # v1.36.0 (#55): rettighederne er ændret af en anden – intet er ændret
   self.respond(409,{'error':str(e),'stale':True,**e.data})
  except quote_sync.Conflict as e:   # v1.28.0 (#50): kræver bekræftelse eller allerede udført – intet er ændret
   self.respond(409,{'error':str(e),**e.data})
  except baskets.Conflict as e:   # #75 PR B: fx kladden er ændret efter "Opret tilbud fra gentegningskladde" – intet er gemt
   self.respond(409,{'error':str(e),**getattr(e,'data',{})})
  except Exception as e:
   log_failure(p,e)
   if db_busy(e):self.respond(503,{'error':DB_BUSY_TEXT,'busy':True});return   # #292: aldrig "database is locked" rå
   self.respond(400,{'error':str(e)})

if __name__=='__main__':
 ensure_mac_launchers()
 init()
 try:backup_database()
 except Exception as exc:log_failure('backup',exc)
 threading.Thread(target=_backup_loop,daemon=True).start()
 try:deadlines.sync_db(DB)   # #64: oversete varsler vises ved start (programmet kører ikke, når det er lukket)
 except Exception as exc:log_failure('notifikationer',exc)
 def _warm_ccwr_cols():   # #174: Cisco-visningernes ekstra kolonner (raw) findes i baggrunden, så den første visning ikke venter
  for cat in ('service','license','subscription'):
   try:ccwr_lines.raw_headings(DB,cat)
   except Exception as exc:log_failure('ccwr-kolonner',exc)
 threading.Thread(target=_warm_ccwr_cols,daemon=True).start()
 print('Cisco Renewals Manager: http://127.0.0.1:8765');threading.Timer(1,lambda:webbrowser.open('http://127.0.0.1:8765')).start();ThreadingHTTPServer(('127.0.0.1',8765),Handler).serve_forever()
