"""#166: Gentegningskladder står i venstremenuen under Renewal Tilbud, lige efter Gemte tilbud (designspec afsnit B).
Kontrollerer index.html uden server: ét menupunkt, rigtig kategori og rækkefølge, samme niveau som Gemte tilbud (ikke
indrykket og ikke under Fornyelsesoverblik), uden nummer og emoji (#190), med dokumentikonet i grå (#333 menu B), navn og
undertekst (værktøjstip), uændret link og adgangskontrol.
Kør fra repo-roden: python tests/nav_166_test.py"""
import os, re, sys
from html.parser import HTMLParser

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
src = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'index.html'), encoding='utf-8').read()
nav = re.search(r'<nav class="sidebar".*?</nav>', src, re.S).group(0)

class Nav(HTMLParser):
    """Menuens punkter i rækkefølge: (kategori, href, attributter, i undermenu, ikon, navn, undertekst)."""
    def __init__(self):
        super().__init__(); self.items, self.label, self.stack, self.cur, self.field = [], None, [], None, None
    def handle_starttag(self, tag, attrs):
        a = dict(attrs); cls = (a.get('class') or '').split()
        self.stack.append((tag, cls))
        if 'nav-label' in cls: self.field = 'label'; self.label = ''
        elif tag == 'a' and 'nav-item' in cls:
            self.cur = {'label': self.label, 'href': a.get('href'), 'attrs': a, 'icon': '', 'name': '', 'sub': '',
                        'child': any('nav-children' in c for _, c in self.stack[:-1])}
        elif self.cur is not None and tag in ('span', 'b', 'small'): self.field = {'span': 'icon', 'b': 'name', 'small': 'sub'}[tag]
    def handle_endtag(self, tag):
        if self.stack: self.stack.pop()
        if tag == 'a' and self.cur is not None: self.items.append(self.cur); self.cur = None
        self.field = None
    def handle_data(self, d):
        if self.field == 'label': self.label += d.strip()
        elif self.field and self.cur is not None: self.cur[self.field] += d.strip()
p = Nav(); p.feed(nav); items = p.items
hrefs = [i['href'] for i in items]

print('1) Placering:')
bk = [i for i in items if i['href'] == '#basketPanel']
check(len(bk) == 1, f'Gentegningskladder står præcis ét sted i menuen ({len(bk)})')
bk = bk[0]
check(bk['label'] == 'RENEWAL TILBUD', f'Punktet hører til kategorien Renewal Tilbud ({bk["label"]!r})')
i = hrefs.index('#basketPanel')
check(i > 0 and hrefs[i - 1] == '#managePanel', f'Punktet står umiddelbart efter Gemte tilbud (før: {hrefs[i - 1]!r})')
rt = [x['href'] for x in items if x['label'] == 'RENEWAL TILBUD']
check(rt == ['#createPanel', '#servicePanel', '#managePanel', '#basketPanel'],
      f'Renewal Tilbud: Opret tilbud, Servicelinjer, Gemte tilbud, Gentegningskladder ({rt})')
check(not bk['child'], 'Samme niveau som Gemte tilbud – ikke i en undermenu')
check('padding-left' not in (bk['attrs'].get('style') or ''), 'Ingen ekstra indrykning (style uden padding-left)')
fo = [x['href'] for x in items if x['label'] == 'FORNYELSER']
check('#basketPanel' not in fo, f'Ikke længere under Fornyelsesoverblik ({fo})')
check(fo == ['#renewalPanel', '#pmcPanel', '#ciscoServicePanel', '#ciscoLicensePanel', '#qsPanel', '#subPanel', '#subSheetPanel', '#ciscoSubPanel'],
      'Fornyelser har de øvrige punkter uændret (#214: QS-liste efter Cisco Licenser)')

print('2) Udseende og tekst:')
bk_html = re.search(r'<a href="#basketPanel"[^>]*>(.*?)</a>', nav, re.S).group(1)
check(bk['icon'] == '' and '<use href="#crmi-doc"/>' in bk_html and 'data-tone="grey"' in bk_html and 'crm-step' not in bk_html,
      f'Intet nummer og ingen emoji – kun dokumentikonet i grå firkant (#333 menu B) ({bk["icon"]!r})')
check(bk['name'] == 'Gentegningskladder', f'Navnet er uændret ({bk["name"]!r})')
check(bk['sub'] == 'Linjer samlet før CCW-R', f'Underteksten er "Linjer samlet før CCW-R" ({bk["sub"]!r})')

print('3) Link, visning og adgang uændret:')
check('data-qkind' not in bk['attrs'], 'Ingen tilbudstype (data-qkind): klik skifter ikke Renewal/EA-tilbud')
check('data-collection-nav' in bk['attrs'], 'Følger fortsat den gamle visningsindstilling uden rettigheder (data-collection-nav), som før flytningen')
check("'#basketPanel':'renewal'" in src, 'Adgangen følger fortsat Fornyelsesoverblik (PANEL_FUNC #basketPanel → renewal)')
check("target==='#basketPanel'?'baskets'" in src and "location.hash==='#basketPanel'?'baskets'" in src,
      'Klik og direkte link åbner fortsat siden Gentegningskladder')
check(src.count('<section class="panel" id="basketPanel">') == 1, 'Siden Gentegningskladder findes uændret én gang')

print()
if fails: print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle kontroller bestået.')
