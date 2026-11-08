"""#270: Kundematch med Linjer pr. side = Alle og flere end 1.000 debitorer.

Fejlen: efter en senere bid i "Alle" huskede listen bidens start (fx 1.000) som sin egen start. Når listen derefter blev hentet
igen (faneskift til Data og import, efter en afgørelse, efter en QS-import, Prøv igen), begyndte den midt i listen: de første
debitorer manglede, og andre stod to gange. Samme fejl som i Flere serviceansvarlige (review PR #249, Codex P1).

Testen erstatter KUN svaret fra /api/kundematch (og /api/kundematch/decide) i browseren med opdigtede debitorer, så der kan være
flere end 1.000 uden en stor QS-fil. Den efterligner serverens regler (debitors.report): faner, søgning, sortering, offset og
sidestørrelse (colfilter.page_limit), ændringsnummeret X-CRM-Rev og en afgørelse, der flytter debitoren til Afgjort.
Kontrollerer i browseren (identitet og rækkefølge – hver debitor præcis én gang):
 1. "Alle" med 2.345 debitorer: bidderne 0, 1.000 og 2.000, alle debitorer i rækkefølge.
 2. Faneskift (Min profil → Data og import) henter fra første debitor igen.
 3. En afgørelse (Knyt til): listen hentes fra første debitor, uden den afgjorte debitor; Afgjort viser den.
 4. Genindlæsning som efter en QS-import (crmKmLoad(true)) og Prøv igen efter en fejl.
 5. Faner i Kundematch og søgning (også Ryd søgning) i "Alle".
 6. 1.000 og færre debitorer (1.000 og 600): én bid, og faneskift giver den samme liste.
 7. Almindelige sidestørrelser (100 og 500): Næste/Forrige, og en afgørelse på side 2 bliver på side 2.
 8. Rettigheder: uden Koncernstruktur (rette) ingen knapper og info-beskeden – listen er stadig hel. På den rigtige server:
    Bo (Se på Kundekartotek) får listen uden afgørelser, Dorthe (uden Se) får 403.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data:
Anna = administrator, Bo = kun Se på Kundekartotek, Dorthe = ingen adgang til Kundekartotek.
Kør fra repo-roden: python tests/kundematch_alle_270_ui_test.py"""
import crm_login as L
import sys, os, re, json
from urllib.parse import urlparse, parse_qs
from playwright.sync_api import sync_playwright

B = L.B
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
os.makedirs('shots', exist_ok=True)
NUM = lambda n: f'{n:,}'.replace(',', '.')
CARD = {'key': 'GU:9270', 'name': 'TESTKUNDE KORT A/S', 'match': 'close', 'debitors': []}


class Fake:
    """Opdigtet Kundematch-server. Rækkerne følger debitors.report: pending sorteret på (-linjer, navn, nøgle)."""
    def __init__(self):
        self.rev, self.can_decide, self.fail_next, self.seen = 1, True, False, []
        self.reset(2345)

    def reset(self, n):
        self.pending = [self.item(i) for i in range(n)]
        self.done = []
        self.rev += 1

    @staticmethod
    def item(i):
        return {'key': f'D:27{i:05d}', 'debitor_no': f'27{i:05d}', 'account_id': '', 'name': f'TESTKUNDE {i:04d} A/S', 'names': [],
                'lines': 1, 'tab': 'pending', 'kind': 'like1', 'kind_label': 'Navnet ligner', 'tone': 'pending', 'candidates': [dict(CARD)], 'current': None}

    def rows(self, tab, q):
        rows = self.pending if tab == 'pending' else self.done if tab == 'done' else []
        qn = q.strip().casefold()
        if qn:
            rows = [r for r in rows if qn in (r['debitor_no'] + ' ' + r['name']).casefold()]
        if tab == 'pending':
            rows = sorted(rows, key=lambda r: (-r['lines'], r['name'].casefold(), r['key']))
        return rows

    def get(self, route):
        a = {k: v[0] for k, v in parse_qs(urlparse(route.request.url).query).items()}
        tab, q = a.get('tab', 'pending'), a.get('q', '')
        off = max(0, int(a.get('offset') or 0))
        lim = int(a.get('limit') or 100); lim = lim if lim in (100, 500, 1000) else 100   # colfilter.page_limit
        self.seen.append((tab, q, off, lim))
        if self.fail_next:
            self.fail_next = False
            route.fulfill(status=500, headers={'Content-Type': 'application/json'}, body=json.dumps({'error': 'Opdigtet fejl'})); return
        rows = self.rows(tab, q); total = len(rows)
        if off >= total:
            off = max(0, (total - 1) // lim * lim)   # som debitors.report
        body = {'has_qs': True, 'import': {'filename': 'QS.xlsx', 'imported': '2026-11-08T10:00:00', 'known': 0, 'created': 0, 'renamed': 0},
                'counts': {'pending': len(self.pending), 'done': len(self.done), 'rejected': 0}, 'waiting_auto': 0,
                'rows': rows[off:off + lim], 'total': total, 'offset': off, 'kinds': {}, 'stale': False, 'can_decide': self.can_decide}
        route.fulfill(status=200, headers={'Content-Type': 'application/json', 'X-CRM-Rev': str(self.rev)}, body=json.dumps(body))

    def decide(self, route):
        d = json.loads(route.request.post_data or '{}')
        hit = [r for r in self.pending if r['key'] == d.get('key')]
        if not hit or d.get('action') != 'link':
            route.fulfill(status=400, headers={'Content-Type': 'application/json'}, body=json.dumps({'error': 'Ukendt'})); return
        r = hit[0]; self.pending.remove(r)
        self.done.insert(0, dict(r, tab='done', kind='', kind_label='', tone='neutral',
                                 decision={'id': len(self.done) + 1, 'action': 'link', 'at': '2026-11-08T10:05:00', 'actor': 'Anna', 'group': dict(CARD)}))
        self.rev += 1
        route.fulfill(status=200, headers={'Content-Type': 'application/json'}, body=json.dumps({'ok': True}))

    def names(self, tab='pending', q=''):
        return [r['name'] for r in self.rows(tab, q)]


fake = Fake()

print('0) Opdigtede brugere')
L.admin_sid()
st, emps = L.call('GET', '/api/employees')
EMP = {e['display_name']: e['id'] for e in emps['employees']}
for name, perms in (('Bo', {'home': 'view', 'customers': 'view'}), ('Dorthe', {'home': 'view'})):
    st, r = L.call('POST', '/api/users/access', {'id': EMP[name], 'teams': ['ea'], 'is_admin': False, 'perms': perms})
    check(st == 200, f'{name}: {perms} ({st})')

with sync_playwright() as p:
    br = p.chromium.launch()
    errs = []
    pg = L.browser_page(br, '', viewport={'width': 1440, 'height': 1000})
    pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.route(re.compile(r'/api/kundematch(\?|$)'), fake.get)
    pg.route(re.compile(r'/api/kundematch/decide$'), fake.decide)
    pg.goto(B); pg.wait_for_timeout(1200)
    SEL = 'select[data-pagesize="kundematch"][data-where="top"]'
    BAR = '[data-pagebar="kundematch"]'

    def shown():
        return pg.eval_on_selector_all('#kmList .km-item h4', 'h=>h.map(x=>x.textContent)')

    def bar_text():
        return pg.inner_text(BAR + ' .crm-pagebar-n')

    def settle(before, want_text, timeout=25):
        """Vent på mindst én ny hentning efter handlingen, og hent resten af "Alle" (rul eller Hent flere), til tælleren viser want_text."""
        for _ in range(timeout * 4):
            if len(fake.seen) > before and bar_text() == want_text:
                pg.wait_for_timeout(250)
                if bar_text() == want_text:
                    return True
            try:   # listen kan blive tegnet om imens – så prøves igen i næste runde
                more = pg.locator(BAR + ' .crm-pagebar-more')
                if more.count() and more.is_visible() and more.is_enabled():
                    more.click(timeout=1000)
                elif pg.locator('#kmList .km-item').count():
                    pg.locator('#kmList .km-item').last.scroll_into_view_if_needed(timeout=1000)
            except Exception:
                pass
            pg.wait_for_timeout(250)
        return False

    def all_text(n):
        return f'Viser alle {NUM(n)} ' + ('debitor' if n == 1 else 'debitorer')

    def page_text(a, b, n):
        return f'Viser {NUM(a)}–{NUM(b)} af {NUM(n)} debitorer'

    def offsets(since):
        return [s[2] for s in fake.seen[since:]]

    def same(label, want):
        got = shown()
        first_bad = next((i for i, (a, b) in enumerate(zip(got, want)) if a != b), None)
        ok = got == want
        check(ok, f'{label}: {len(got)} vist, {len(set(got))} forskellige, forventet {len(want)} i rækkefølge'
                  + ('' if ok else f' – første afvigelse på plads {first_bad}: {got[first_bad] if first_bad is not None else "-"!r},'
                                   f' første viste {got[:1]}'))

    def data_tab():
        n0 = len(fake.seen)
        L.nav(pg, '#settingsPanel'); pg.click('#settingsTabs [data-tab="data"]')
        return n0

    def tab_switch():
        """Faneskift i Indstillinger: Min profil → Data og import (kalder crmKmLoad(false))."""
        pg.click('#settingsTabs [data-tab="profil"]'); pg.wait_for_timeout(200)
        n0 = len(fake.seen)
        pg.click('#settingsTabs [data-tab="data"]')
        return n0

    print('1) "Alle" med 2.345 debitorer')
    n0 = data_tab()
    pg.wait_for_selector('#kmList .km-item', timeout=20000)
    n0 = len(fake.seen)
    pg.select_option(SEL, 'all')
    check(settle(n0, all_text(2345)), f'Tælleren: {all_text(2345)!r} ({bar_text()!r})')
    check(offsets(n0) == [0, 1000, 2000], f'Bidderne hentes fra 0, 1.000 og 2.000 ({offsets(n0)})')
    same('Alle debitorer', fake.names())

    print('2) Faneskift henter fra første debitor')
    n0 = tab_switch()
    check(settle(n0, all_text(2345)), f'Tælleren efter faneskift ({bar_text()!r})')
    check(offsets(n0)[:1] == [0], f'Første hentning efter faneskift starter ved 0 ({offsets(n0)})')
    same('Efter faneskift', fake.names())

    print('3) Afgørelse (Knyt til)')
    victim = shown()[5]
    n0 = len(fake.seen)
    pg.click('#kmList .km-item:nth-child(6) [data-km-act="link"]')
    check(settle(n0, all_text(2344)), f'Tælleren efter afgørelsen ({bar_text()!r})')
    check(offsets(n0)[:1] == [0], f'Første hentning efter afgørelsen starter ved 0 ({offsets(n0)})')
    want = fake.names()
    check(victim not in want and len(want) == 2344, f'Forudsætning: {victim} er flyttet til Afgjort')
    same('Efter afgørelsen', want)
    n0 = len(fake.seen)
    pg.click('#kmBlock [data-km-tab="done"]')
    check(settle(n0, all_text(1)), f'Afgjort ({bar_text()!r})')
    same('Afgjort', [victim])
    n0 = len(fake.seen)
    pg.click('#kmBlock [data-km-tab="pending"]')
    check(settle(n0, all_text(2344)), f'Tilbage til Kræver afklaring ({bar_text()!r})')
    same('Kræver afklaring igen', want)

    print('4) Genindlæsning som efter QS-import og Prøv igen')
    n0 = len(fake.seen)
    pg.evaluate('window.crmKmLoad(true)')
    check(settle(n0, all_text(2344)), f'crmKmLoad(true) ({bar_text()!r})')
    check(offsets(n0)[:1] == [0], f'Starter ved 0 ({offsets(n0)})')
    same('Efter QS-import', want)
    fake.fail_next = True
    n0 = len(fake.seen)
    pg.evaluate('window.crmKmLoad(false)')
    pg.wait_for_selector('#kmBlock [data-km-retry]', timeout=10000)
    n0 = len(fake.seen)
    pg.click('#kmBlock [data-km-retry]')
    check(settle(n0, all_text(2344)), f'Prøv igen ({bar_text()!r})')
    check(offsets(n0)[:1] == [0], f'Prøv igen starter ved 0 ({offsets(n0)})')
    same('Efter Prøv igen', want)

    print('5) Søgning i "Alle"')
    n0 = len(fake.seen)
    pg.fill('#kmQ', '0012')   # 0012, 1012, 2012, 0120–0129, 1120–1129 …
    want_q = fake.names(q='0012')
    check(settle(n0, all_text(len(want_q))), f'Søgning ({bar_text()!r}, forventet {len(want_q)})')
    check(fake.seen[-1][1] == '0012' and fake.seen[-1][2] == 0, f'Søgningen sendes og starter ved 0 ({fake.seen[-1]})')
    same('Søgning 0012', want_q)
    n0 = len(fake.seen)
    pg.fill('#kmQ', 'gustav')
    pg.wait_for_selector('#kmBlock [data-km-clear]', timeout=10000)
    n0 = len(fake.seen)
    pg.click('#kmBlock [data-km-clear]')
    check(settle(n0, all_text(2344)), f'Ryd søgning ({bar_text()!r})')
    check(offsets(n0)[:1] == [0], f'Ryd søgning starter ved 0 ({offsets(n0)})')
    same('Efter Ryd søgning', want)
    n0 = tab_switch()
    check(settle(n0, all_text(2344)), f'Faneskift efter søgning ({bar_text()!r})')
    same('Faneskift efter søgning', want)

    print('6) 1.000 og færre debitorer')
    for n in (1000, 600):
        fake.reset(n)
        n0 = len(fake.seen)
        pg.evaluate('window.crmKmLoad(true)')
        check(settle(n0, all_text(n)), f'{NUM(n)}: tælleren ({bar_text()!r})')
        check(offsets(n0) == [0], f'{NUM(n)}: én bid fra 0 ({offsets(n0)})')
        same(f'{NUM(n)} debitorer', fake.names())
        n0 = tab_switch()
        check(settle(n0, all_text(n)), f'{NUM(n)}: faneskift ({bar_text()!r})')
        check(offsets(n0) == [0], f'{NUM(n)}: faneskift giver én bid fra 0 ({offsets(n0)})')
        same(f'{NUM(n)} debitorer efter faneskift', fake.names())

    print('7) Almindelige sidestørrelser (100 og 500)')
    fake.reset(2345)
    n0 = len(fake.seen)
    pg.select_option(SEL, '100')
    check(settle(n0, page_text(1, 100, 2345)), f'100: side 1 ({bar_text()!r})')
    same('100: side 1', fake.names()[:100])
    n0 = len(fake.seen)
    pg.click('#kmNext')
    check(settle(n0, page_text(101, 200, 2345)), f'100: Næste ({bar_text()!r})')
    check(offsets(n0) == [100], f'100: Næste henter fra 100 ({offsets(n0)})')
    same('100: side 2', fake.names()[100:200])
    victim = shown()[3]
    n0 = len(fake.seen)
    pg.click('#kmList .km-item:nth-child(4) [data-km-act="link"]')
    check(settle(n0, page_text(101, 200, 2344)), f'100: efter afgørelse på side 2 ({bar_text()!r})')
    check(offsets(n0)[:1] == [100], f'100: afgørelsen bliver på side 2 ({offsets(n0)})')
    check(victim not in fake.names(), 'Forudsætning: debitoren er afgjort')
    same('100: side 2 efter afgørelsen', fake.names()[100:200])
    n0 = len(fake.seen)
    pg.click('#kmPrev')
    check(settle(n0, page_text(1, 100, 2344)), f'100: Forrige ({bar_text()!r})')
    same('100: side 1 igen', fake.names()[:100])
    n0 = len(fake.seen)
    pg.select_option(SEL, '500')
    check(settle(n0, page_text(1, 500, 2344)), f'500: side 1 ({bar_text()!r})')
    same('500: side 1', fake.names()[:500])
    n0 = len(fake.seen)
    pg.click('#kmNext')
    check(settle(n0, page_text(501, 1000, 2344)), f'500: Næste ({bar_text()!r})')
    same('500: side 2', fake.names()[500:1000])
    n0 = tab_switch()
    check(settle(n0, page_text(501, 1000, 2344)), f'500: faneskift bliver på side 2 ({bar_text()!r})')
    same('500: side 2 efter faneskift', fake.names()[500:1000])
    n0 = len(fake.seen)
    pg.select_option(SEL, 'all')
    check(settle(n0, all_text(2344)), f'Alle igen fra side 2 ({bar_text()!r})')
    check(offsets(n0)[:1] == [0], f'Skift til Alle starter ved 0 ({offsets(n0)})')
    same('Alle igen', fake.names())

    print('8) Rettigheder')
    fake.can_decide = False
    n0 = tab_switch()
    check(settle(n0, all_text(2344)), f'Uden afgørelsesret ({bar_text()!r})')
    same('Uden afgørelsesret', fake.names())
    check(pg.locator('#kmList [data-km-act]').count() == 0 and pg.is_visible('#kmRo'), 'Ingen knapper og info-beskeden om Koncernstruktur')
    fake.can_decide = True
    n0 = len(fake.seen)
    pg.select_option(SEL, '100')   # standard igen
    settle(n0, page_text(1, 100, 2344))
    pg.locator('#kmBlock').screenshot(path='shots/kundematch_alle_270.png')
    pg.close()
    st, r = L.call('GET', '/api/kundematch?tab=pending&offset=0&limit=100', profile='Bo')
    check(st == 200 and r.get('can_decide') is False, f'Rigtig server: Bo (Se på Kundekartotek) får listen uden afgørelser ({st})')
    st, r = L.call('GET', '/api/kundematch?tab=pending&offset=0&limit=100', profile='Dorthe')
    check(st == 403, f'Rigtig server: Dorthe (uden Se på Kundekartotek) afvises ({st})')
    check(not errs, f'Ingen JavaScript-fejl ({errs[:3]})')
    br.close()

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
