"""Robust HTTPS download for exchange rates (v1.11.7).

Tries several ways to reach the internet, because corporate networks differ:
  1. Python with the Windows certificate store (truststore) and proxy from settings/Windows.
  2. Windows' built-in curl.exe (Windows certificate store, proxy login with the Windows account).
  3. Windows PowerShell (Windows proxy incl. automatic configuration/PAC, Windows login).

Certificate verification is NEVER disabled. Every attempt is written to the system log
(host, method, result, time) without any quote or customer data.
"""
import os, re, sys, ssl, time, socket, sqlite3, logging, tempfile, subprocess, urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT / 'truststore_vendor.zip'))

PROXY_RE = re.compile(r'^https?://[A-Za-z0-9.\-]+(:\d{1,5})?/?$')
NO_WINDOW = getattr(subprocess, 'CREATE_NO_WINDOW', 0)
_last_good = {'method': None}  # remember the method that worked, try it first next time


# ---------- settings ----------
def setup(db):
    with sqlite3.connect(db) as c:
        c.execute('CREATE TABLE IF NOT EXISTS app_settings (key TEXT PRIMARY KEY, value TEXT NOT NULL)')


def get_proxy(db):
    try:
        with sqlite3.connect(db) as c:
            row = c.execute("SELECT value FROM app_settings WHERE key='fx_proxy'").fetchone()
        return row[0] if row else ''
    except sqlite3.Error:
        return ''


def set_proxy(db, value):
    value = str(value or '').strip()
    if value and not PROXY_RE.match(value):
        raise ValueError('Proxy skal skrives som http://server:port (uden brugernavn/adgangskode). Lad feltet være tomt for automatisk.')
    setup(db)
    with sqlite3.connect(db) as c:
        c.execute("INSERT INTO app_settings(key,value) VALUES('fx_proxy',?) ON CONFLICT(key) DO UPDATE SET value=excluded.value", (value,))
    logging.warning('FX settings: manual proxy %s', 'set to ' + value if value else 'cleared (automatic)')
    return value


# ---------- environment facts (for diagnosis) ----------
DEFAULT_MARKUP = '2'


def get_markup(db):
    """v1.22.0: tillæg i procent oven på ECB's dagskurs i tilbud (teamets ark: Danske Banks WMR × 1,02)."""
    try:
        with sqlite3.connect(db) as c:
            row = c.execute("SELECT value FROM app_settings WHERE key='fx_markup'").fetchone()
        return row[0] if row else DEFAULT_MARKUP
    except sqlite3.OperationalError:
        return DEFAULT_MARKUP


def set_markup(db, value):
    from decimal import Decimal, InvalidOperation
    raw = str(value if value is not None else '').strip().replace(',', '.')
    try:
        d = Decimal(raw)
    except InvalidOperation:
        raise ValueError('Tillægget skal være et tal, fx 2')
    if not d.is_finite() or d < 0 or d > 20:
        raise ValueError('Tillægget skal være mellem 0 og 20 %')
    text = format(d.normalize(), 'f')
    setup(db)
    with sqlite3.connect(db) as c:
        c.execute("INSERT INTO app_settings(key,value) VALUES('fx_markup',?) ON CONFLICT(key) DO UPDATE SET value=excluded.value", (text,))
    return text


def windows_proxy_info():
    """Read Windows' own proxy settings (no passwords exist here)."""
    info = {}
    if os.name != 'nt':
        return info
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r'Software\Microsoft\Windows\CurrentVersion\Internet Settings') as k:
            for name in ('ProxyEnable', 'ProxyServer', 'AutoConfigURL', 'AutoDetect'):
                try:
                    info[name] = winreg.QueryValueEx(k, name)[0]
                except OSError:
                    pass
    except Exception as exc:
        info['error'] = type(exc).__name__
    return info


def _registry_proxy(info):
    """Return 'http://host:port' from Windows' ProxyServer value, if a fixed proxy is enabled."""
    server = str(info.get('ProxyServer') or '').strip()
    if not info.get('ProxyEnable') or not server:
        return ''
    if '=' in server:  # e.g. "http=proxy:8080;https=proxy:8080"
        parts = dict(p.split('=', 1) for p in server.split(';') if '=' in p)
        server = parts.get('https') or parts.get('http') or ''
    if not server:
        return ''
    if not server.startswith(('http://', 'https://')):
        server = 'http://' + server
    return server if PROXY_RE.match(server) else ''


def _short(text, n=220):
    text = re.sub(r'\s+', ' ', str(text or '')).strip()
    return text[:n]


# ---------- download methods ----------
def _ssl_context():
    try:
        import truststore
        label = 'macOS-certifikater (truststore)' if sys.platform == 'darwin' else 'Windows-certifikater (truststore)'   # v1.28.0 (#52)
        return truststore.SSLContext(ssl.PROTOCOL_TLS_CLIENT), label
    except Exception:
        return ssl.create_default_context(), 'Python-certifikater'


def _python(url, proxy, timeout):
    ctx, _ = _ssl_context()
    handlers = [urllib.request.HTTPSHandler(context=ctx)]
    if proxy:
        handlers.append(urllib.request.ProxyHandler({'http': proxy, 'https': proxy}))
    opener = urllib.request.build_opener(*handlers)
    req = urllib.request.Request(url, headers={'User-Agent': 'CiscoRenewalsManager', 'Accept': 'application/json,application/xml,text/xml'})
    with opener.open(req, timeout=timeout) as resp:
        return resp.read(2_000_000)


def _curl_path():
    exe = Path(os.environ.get('SystemRoot', r'C:\Windows')) / 'System32' / 'curl.exe'
    return str(exe) if exe.is_file() else ''


def _curl(url, proxy, timeout):
    exe = _curl_path()
    if not exe:
        raise RuntimeError('curl.exe findes ikke på denne Windows-version')
    base = [exe, '-sS', '--fail', '-L', '--max-time', str(timeout), '-A', 'CiscoRenewalsManager', url]
    if proxy:
        # "-U :" = log in to the proxy with the current Windows account (Kerberos/NTLM). No password is stored.
        base[1:1] = ['--proxy', proxy, '--proxy-anyauth', '--proxy-user', ':']
    # --ssl-revoke-best-effort: certificates are still fully verified; only an unreachable
    # revocation server (common behind corporate proxies) is tolerated.
    for extra in (['--ssl-revoke-best-effort'], []):
        r = subprocess.run(base[:1] + extra + base[1:], capture_output=True, timeout=timeout + 5, creationflags=NO_WINDOW)
        if r.returncode == 0:
            return r.stdout
        err = r.stderr.decode('utf-8', 'replace')
        if extra and ('unknown' in err.lower() or 'unrecognized' in err.lower() or r.returncode == 2):
            continue  # older curl without that option: retry without it
        raise RuntimeError('curl %d: %s' % (r.returncode, _short(err)))
    raise RuntimeError('curl fejlede')


def _powershell(url, proxy, timeout):
    out = Path(tempfile.mkdtemp(prefix='crm_fx_')) / 'fx.dat'
    q = lambda s: "'" + str(s).replace("'", "''") + "'"
    proxy_args = (' -Proxy ' + q(proxy) + ' -ProxyUseDefaultCredentials') if proxy else ''
    script = ('$ErrorActionPreference="Stop"; $ProgressPreference="SilentlyContinue"; '
              # These two lines may be blocked by IT (Constrained Language Mode); then they are skipped.
              'try{[Net.ServicePointManager]::SecurityProtocol=[Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12}catch{}; '
              'try{[Net.WebRequest]::DefaultWebProxy.Credentials=[Net.CredentialCache]::DefaultNetworkCredentials}catch{}; '
              'Invoke-WebRequest -UseBasicParsing -UseDefaultCredentials -Uri ' + q(url) + proxy_args +
              ' -TimeoutSec ' + str(timeout) + ' -OutFile ' + q(out))
    try:
        r = subprocess.run(['powershell.exe', '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-Command', script],
                           capture_output=True, timeout=timeout + 8, creationflags=NO_WINDOW)
        if r.returncode != 0 or not out.is_file():
            raise RuntimeError('PowerShell: ' + _short(r.stderr.decode('utf-8', 'replace') or r.stdout.decode('utf-8', 'replace')))
        return out.read_bytes()
    finally:
        try:
            out.unlink(missing_ok=True); out.parent.rmdir()
        except OSError:
            pass


METHODS = {'python': _python, 'curl': _curl, 'powershell': _powershell}
TIMEOUTS = {'python': 7, 'curl': 10, 'powershell': 12}


def _plan(db):
    """List of (method, proxy, label) to try, most likely first."""
    manual = get_proxy(db)
    info = windows_proxy_info()
    reg = _registry_proxy(info)
    plan = [('python', manual or None, 'Python' + (' via manuel proxy' if manual else ' (Windows/standard proxy)'))]
    if os.name == 'nt':
        if _curl_path():
            plan.append(('curl', manual or reg, 'Windows curl' + (' via proxy' if (manual or reg) else ' direkte')))
        plan.append(('powershell', manual, 'PowerShell' + (' via manuel proxy' if manual else ' (Windows proxy/PAC)')))
    if _last_good['method']:
        plan.sort(key=lambda p: p[0] != _last_good['method'])
    return plan


def download(url, db):
    """Download url using the first method that works. Raises RuntimeError with all reasons."""
    host = url.split('/')[2]
    errors = []
    for method, proxy, label in _plan(db):
        t0 = time.monotonic()
        try:
            data = METHODS[method](url, proxy, TIMEOUTS[method])
            if not data:
                raise RuntimeError('tomt svar')
            _last_good['method'] = method
            logging.warning('FX download OK: host=%s method=%s (%.1fs)', host, label, time.monotonic() - t0)
            return data
        except Exception as exc:
            reason = _short(getattr(exc, 'reason', None) or exc)
            logging.warning('FX download FAILED: host=%s method=%s %s: %s (%.1fs)', host, label, type(exc).__name__, reason, time.monotonic() - t0)
            errors.append('%s: %s' % (label, reason))
    raise RuntimeError(' | '.join(errors))


def connection_test(db, url='https://www.ecb.europa.eu/stats/eurofxref/eurofxref-daily.xml'):
    """Step-by-step check shown in Indstillinger and written to the log."""
    host = url.split('/')[2]
    steps = []

    def add(name, ok, detail):
        steps.append({'step': name, 'ok': ok, 'detail': detail})
        logging.warning('FX test: %s: %s: %s', name, 'OK' if ok else ('INFO' if ok is None else 'FEJL'), detail)

    info = windows_proxy_info()
    manual = get_proxy(db)
    env = [k for k in ('HTTPS_PROXY', 'https_proxy', 'HTTP_PROXY', 'http_proxy') if os.environ.get(k)]
    if os.name == 'nt':
        add('Windows proxyindstilling', None,
            'Fast proxy: ' + (str(info.get('ProxyServer')) if info.get('ProxyEnable') else 'nej') +
            ' · Automatisk script (PAC): ' + (str(info.get('AutoConfigURL')) if info.get('AutoConfigURL') else 'nej') +
            ' · Registrér automatisk: ' + ('ja' if info.get('AutoDetect') else 'nej/ukendt'))
    add('Manuel proxy i programmet', None, manual or 'ikke angivet (automatisk)')
    if env:
        add('Proxy-miljøvariabler', None, ', '.join(env) + ' er sat')
    _, cert_label = _ssl_context()
    add('Certifikater i Python', None, cert_label)
    try:
        addrs = sorted({a[4][0] for a in socket.getaddrinfo(host, 443, proto=socket.IPPROTO_TCP)})
        add('Navneopslag (DNS) ' + host, True, ', '.join(addrs[:3]))
    except Exception as exc:
        add('Navneopslag (DNS) ' + host, False, '%s: %s (normalt hvis al trafik går via proxy)' % (type(exc).__name__, _short(exc)))
    try:
        t0 = time.monotonic()
        with socket.create_connection((host, 443), timeout=4):
            pass
        add('Direkte forbindelse port 443', True, 'åben (%.1fs)' % (time.monotonic() - t0))
    except Exception as exc:
        add('Direkte forbindelse port 443', False, '%s: %s (normalt hvis firmaet kræver proxy)' % (type(exc).__name__, _short(exc)))
    any_ok = False
    for method, proxy, label in _plan(db):
        t0 = time.monotonic()
        try:
            data = METHODS[method](url, proxy, TIMEOUTS[method])
            ok = b'Cube' in data or b'rates' in data
            add('Hent kurs: ' + label, ok, ('OK, %d bytes' % len(data) if ok else 'uventet svar (fx login-side fra proxy)') + ' (%.1fs)' % (time.monotonic() - t0))
            any_ok = any_ok or ok
            if ok:
                _last_good['method'] = method
        except Exception as exc:
            add('Hent kurs: ' + label, False, '%s: %s (%.1fs)' % (type(exc).__name__, _short(getattr(exc, 'reason', None) or exc), time.monotonic() - t0))
    hint = ('Mindst én metode virker – programmet bruger den automatisk.' if any_ok else
            'Ingen metode virker. Send fejlsøgningsloggen til udvikleren, eller spørg Atea IT om proxyadressen (http://server:port) og indtast den ovenfor.')
    return {'ok': any_ok, 'steps': steps, 'hint': hint}
