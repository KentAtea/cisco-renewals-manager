"""#213 (v1.46.0): klik på firmanavn i Fornyelsesoverblikket – uden server.
1) De skrivebeskyttede rækker fra tidligere perioder følger kolonnefilteret Kunde (præcis værdi) – målingerne gør ikke.
2) Brugerfladen (index.html): navnet er sin egen knap i hoved-, minor- og tidligere-periode-rækker, klik genbruger
   kolonnefilteret Kunde, mærket kan fjerne kun firmafilteret, og rn-fold/markering/tilbudslinks er uændrede.
Kun opdigtede data (TESTKUNDE ALFA A/S m.fl.). Kør fra repo-roden: python tests/firmaklik_213_test.py"""
import sys, os, json, re
sys.path.insert(0, os.path.abspath('.'))
import period_status, renewal, statuses

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

ALFA, ALFA2, OE = 'TESTKUNDE ALFA A/S', 'TESTKUNDE ALFA ApS', "TESTKUNDE Ø&'S ÆBLE A/S"
def item(key, cust, cat, current):
    return {'kind': 'line', 'key': key, 'period': '2026-11-15', 'cat': cat, 'status': '', 'reason': '', 'current': current,
            'new_end': '', 'customer': cust, 'owner': 'Anna', 'product': 'C9300-24P'}
ITEMS = [item('I:1', ALFA, statuses.BOOKED_CAT, False), item('I:2', ALFA2, statuses.BOOKED_CAT, False),
         item('I:3', ' ' + OE + ' ', statuses.DECLINED, False), item('I:4', ALFA, 'none', True), item('I:5', ALFA2, 'in_progress', True)]
orig = period_status.line_items
period_status.line_items = lambda db, rs, owner_ok=None, types=None: [dict(x) for x in ITEMS]
try:
    print('1) Tidligere perioder følger firmafilteret:')
    base = {'quarters': 'FY27-Q2'}
    w0 = renewal.period_window('ingen.db', dict(base))
    keys = lambda w: sorted(x['key'] for x in w['previous'])
    check(keys(w0) == ['I:1', 'I:2', 'I:3'] and w0['previous_total'] == 3, f'Uden firmafilter: alle tidligere perioder ({keys(w0)})')
    w1 = renewal.period_window('ingen.db', dict(base, cf=json.dumps({'customer': {'in': [ALFA]}})))
    check(keys(w1) == ['I:1'] and w1['previous_total'] == 1, f'Firmafilter ALFA A/S: kun præcis det navn – ikke ALFA ApS ({keys(w1)})')
    check(w1['stats'] == w0['stats'] and w1['current'] == w0['current'], 'Målingerne (periodekortene) er uændrede af firmafilteret')
    w2 = renewal.period_window('ingen.db', dict(base, cf=json.dumps({'customer': {'in': [OE]}})))
    check(keys(w2) == ['I:3'], f'Specialtegn (&, apostrof, æøå) og mellemrum omkring navnet matcher som i listen (TRIM) ({keys(w2)})')
    w3 = renewal.period_window('ingen.db', dict(base, declined='hide', cf=json.dumps({'customer': {'in': [OE]}})))
    w3b = renewal.period_window('ingen.db', dict(base, declined='hide', cf=json.dumps({'customer': {'in': [ALFA]}})))
    check(w3['previous_declined_hidden'] == 1 and w3b['previous_declined_hidden'] == 0, '"fravalgte skjult" tæller kun firmaets egne tidligere perioder')
    w4 = renewal.period_window('ingen.db', dict(base, cf=json.dumps({'product': {'in': ['XYZ']}})))
    check(keys(w4) == keys(w0), 'Andre kolonnefiltre ændrer ikke de tidligere perioder (som før)')
    w5 = renewal.period_window('ingen.db', dict(base, cf=json.dumps({'customer': {'in': ['TESTKUNDE INGEN A/S']}})))
    check(w5['previous'] == [] and w5['stats'] == w0['stats'], 'Firma uden tidligere perioder: ingen rækker, samme målinger')
    check(period_status.window('ingen.db', [('2026-11-01', '2027-01-31')], 'line', show_declined=True)['previous_total'] == 3, 'period_status.window uden keep: uændret')
finally:
    period_status.line_items = orig

print('2) Brugerfladen (index.html):')
html = open('index.html', encoding='utf-8').read()
check("'</td><td>'+fold+custBtn(r.customer)+(r.gu_name" in html, 'Hoved- og minor-linjer: navnet er knappen custBtn efter ＋ (rn-fold)')
check("<td></td><td>'+custBtn(x.customer)+'</td>" in html, 'Rækker fra en afsluttet periode: navnet er også en knap')
m = re.search(r"const custBtn=c=>\{(.*?)\};\n", html)
check(m and 'type="button" class="rn-cust" data-cust=' in m.group(1) and "Vis kun linjer for " in m.group(1)
      and "' – vis kun linjer for dette firma'" in m.group(1) and 'H(n)' in m.group(1), 'Knappen har type=button, title og aria-label, og navnet er escapet')
check("S.cf.f.customer={in:[n]}" in html and 'changed();E(\'rnMain\').focus()' in html, 'Klik sætter kolonnefilteret Kunde til præcis navnet og går via changed() (side 1, markering nulstilles)')
check("closest('[data-cust]')" in html and "closest('[data-fold]')" in html, 'Firmaklik og ＋-udfoldning har hver sin handler')
check("if(o.decorate)o.decorate(bar,I)" in html and "b.setAttribute('aria-label','Fjern firmafilteret '+n)" in html, 'Mærket "Kunde: <navn>" får ✕ med "Fjern firmafilteret <navn>"')
check("'Ingen linjer for '+firm()+' passer til de øvrige filtre.',action:'Fjern firmafilteret',actionId:'rnEmptyFirm'" in html, 'Tom tilstand med "Fjern firmafilteret"')
check("if(fm)parts.push('kun '+fm)" in html, 'Antal-linjen siger "kun <navn>"')
line = next(l for l in html.split('\n') if "if(fm)parts.push('kun '+fm)" in l)
check('if(S.go&&S.goLabel)parts.push(S.goLabel);' in line.split('//')[0], '"Fra Min uge" står fortsat i antal-linjen (ikke udkommenteret)')
check('.rn-table button.rn-cust:hover{text-decoration:underline' in html and 'color:inherit' in html and 'outline:var(--focus-outline)' in html,
      'Tillæg 1: almindelig tekst, understreget ved mus over, fokusramme ved tastatur')
check(html.count('window.rnGo=') == 1 and "window.rnGo=({customer=''" in html, 'window.rnGo er uændret (bruges ikke af firmaklik)')

print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
