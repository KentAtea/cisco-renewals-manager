"""#70: deterministisk test af valutalogikken (ECB/Frankfurter) uden netværk.
Hentningen erstattes af faste, opdigtede svar, så testen ikke afhænger af dagens ECB-svar.
Datoerne lægges i forhold til dagens dato, fordi programmet bevidst afviser kurser, der er mere end 7 dage gamle.
Live kontrol af forbindelsen til ECB testes særskilt (fx_test.py/ui_test.py) og indgår ikke her.
Kør fra repo-roden (eller den isolerede testmappe): python tests/fx_parse_test.py"""
import datetime, os, sys
sys.path.insert(0, os.path.abspath('.'))
import app

fails = []
def check(ok, msg):
    print(('  OK   ' if ok else '  FEJL ') + msg, flush=True)
    if not ok: fails.append(msg)

today = datetime.date.today()
def ecb_xml(day, usd='1.1000', dkk='7.4600', nok='11.5000', sek='11.2000'):
    return (f"<?xml version='1.0' encoding='UTF-8'?><gesmes:Envelope xmlns:gesmes='http://www.gesmes.org/xml/2002-08-01' "
            f"xmlns='http://www.ecb.int/vocabulary/2002-08-01/eurofxref'><Cube><Cube time='{day.isoformat()}'>"
            f"<Cube currency='USD' rate='{usd}'/><Cube currency='DKK' rate='{dkk}'/><Cube currency='NOK' rate='{nok}'/>"
            f"<Cube currency='SEK' rate='{sek}'/></Cube></Cube></gesmes:Envelope>").encode()

calls = []
def fake(responses):
    """responses: værtsnavn -> bytes eller en undtagelse, der skal kastes. Ukendte værter = fejl (intet netværk)."""
    def dl(url):
        host = url.split('/')[2]; calls.append(url)
        r = responses.get(url) if url in responses else responses.get(host)
        if r is None: raise RuntimeError('netværk ikke tilladt i testen: ' + host)
        if isinstance(r, Exception): raise r
        return r
    app._fx_download = dl

DAILY = 'https://www.ecb.europa.eu/stats/eurofxref/eurofxref-daily.xml'
HIST = 'https://www.ecb.europa.eu/stats/eurofxref/eurofxref-hist-90d.xml'

print('1) ECB-dagskurs omregnes til USD-basis:')
fake({DAILY: ecb_xml(today - datetime.timedelta(days=1))})
d = app.latest_ecb_rates()
check(d['usd_dkk'] == '6.781818', f"USD→DKK = 7,46/1,10 = {d['usd_dkk']}")
check(d['rates'] == {'DKK': '6.781818', 'EUR': '0.909091', 'NOK': '10.454545', 'SEK': '10.181818', 'USD': '1.000000'}, f"Alle kurser i forhold til USD ({d['rates']})")
check(d['date'] == (today - datetime.timedelta(days=1)).isoformat() and d['source'].startswith('ECB'), 'Kursdato og kilde følger svaret')
check(len(calls) == 1, 'Kun ét opslag, når ECB svarer')

print('2) Seneste dato vælges, når svaret har flere dage:')
two = ecb_xml(today - datetime.timedelta(days=3)).replace(b'</Cube></Cube></gesmes', b'</Cube>' + ecb_xml(today - datetime.timedelta(days=2), usd='1.0000').split(b'<Cube>', 1)[1].split(b'</Cube></Cube></gesmes')[0] + b'</Cube></Cube></gesmes')
fake({DAILY: two})
d = app.latest_ecb_rates()
check(d['date'] == (today - datetime.timedelta(days=2)).isoformat() and d['usd_dkk'] == '7.460000', f"Nyeste dag bruges ({d['date']}, {d['usd_dkk']})")

print('3) For gammel kurs afvises, og næste kilde prøves:')
calls.clear()
fake({DAILY: ecb_xml(today - datetime.timedelta(days=8)), HIST: ecb_xml(today - datetime.timedelta(days=1), usd='1.2000')})
d = app.latest_ecb_rates()
check(d['usd_dkk'] == '6.216667' and len(calls) == 2, f"8 dage gammel dagskurs afvist; 90-dages-filen bruges ({d['usd_dkk']})")

print('4) Frankfurter bruges, når ECB-værten ikke svarer:')
calls.clear()
fx = ('{"amount":1.0,"base":"USD","date":"%s","rates":{"DKK":6.5,"EUR":0.87,"NOK":10.1,"SEK":9.9}}' % (today - datetime.timedelta(days=1)).isoformat()).encode()
fake({'www.ecb.europa.eu': RuntimeError('ingen forbindelse'), 'api.frankfurter.dev': fx})
d = app.latest_ecb_rates()
check(d['usd_dkk'] == '6.500000' and d['source'].startswith('Frankfurter'), f"Frankfurter-kurs bruges ({d['usd_dkk']}, {d['source'][:30]})")
check(len(calls) == 2, f'Død ECB-vært prøves kun én gang ({len(calls)} opslag)')

print('5) Ingen syntetisk standardkurs, når alle kilder fejler:')
fake({})
try:
    app.latest_ecb_rates(); check(False, 'Fejl forventet')
except RuntimeError as e:
    check('manuel kurs' in str(e), 'Forståelig fejl med henvisning til manuel kurs')

print('6) Ugyldige værdier afvises:')
fake({DAILY: ecb_xml(today, dkk='0'), HIST: ecb_xml(today, usd='0'), 'api.frankfurter.dev': b'{"date":"ikke-en-dato","rates":{}}'})
try:
    app.latest_ecb_rates(); check(False, 'Fejl forventet ved kurs 0')
except RuntimeError:
    check(True, 'Kurs 0, division med 0 og ugyldig dato giver fejl – ikke en kurs')
fake({DAILY: ecb_xml(today + datetime.timedelta(days=1))})
try:
    app.latest_ecb_rates(); check(False, 'Fejl forventet ved fremtidig dato')
except RuntimeError:
    check(True, 'Kursdato i fremtiden afvises')

print('7) Tillæg (deterministisk):')
w = app.with_markup({'date': '2026-10-20', 'source': 'ECB', 'usd_dkk': '6.586100', 'rates': {'DKK': '6.586100', 'EUR': '0.880000', 'USD': '1'}}, '2')
check(w['with_markup']['usd_dkk'] == '6.717822' and w['with_markup']['rates']['USD'] == '1', 'ECB 6,5861 + 2 % = 6,717822; USD uændret')

print()
print('RESULTAT:', 'ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
