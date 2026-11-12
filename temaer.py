"""#275 (v1.60.0, del 1 · PR A): sæsontemaer – temapakker, kontrol, lagring, perioder og det aktive tema.

Ejerens beslutninger 12-11-2026 (designspec issuecomment-6817717176 + tillæg 1 issuecomment-6817860141, krav og tekniske
afklaringer T1–T11 i #275). Kort:

* En temapakke er én .zip (højst 5 MB) med beskrivelsen `tema.json` og billeder med faste navne pr. plads (PLACES).
  Pakken læses kun i hukommelsen og pakkes aldrig ud på disken. Værn mod zip-bomber: højst 10 filer, højst 1 MB pr.
  billede og 5 MB i alt udpakket – også når zip-filens egne oplysninger lyver (`_read_member` læser højst grænsen + 1).
* Kun SVG og PNG (ejerens beslutning 12-11-2026, review AFL-309-4 – kun de kan kontrolleres helt; WebP afvises med besked).
  Filtypen afgøres af indholdet, og endelsen skal passe. SVG kontrolleres efter en hvidliste og
  AFVISES (rettes ikke) ved DOCTYPE/ENTITY, script, foreignObject, tekst, style-elementer, billeder, links, "on…"-attributter,
  henvisninger uden for filen og data:/internetadresser (T3). PNG: hele filen kontrolleres, animation afvises (ingen bevægelse); tekst i
  billedet kan ikke kontrolleres – kontrollen siger det med en grå linje (T4).
* Medfølgende temaer ligger som mapper i `assets/temaer/<navn>/` (tema.json + billeder) og kontrolleres med PRÆCIS den samme
  kontrol (`check_package`) som en uploadet pakke. En uploadet nyere version af et medfølgende tema bruges i stedet.
* Uploadede temaer gemmes i databasen (T1, samme mønster som profilbillederne): `theme_packages`, `theme_images` og
  `theme_settings`. Alle kun tilføjelse – triggere forhindrer sletning; "Fjern" markerer pakken med tid og person.
  En indstilling (periode, Automatisk, pladser, stop) er en ny række; den nyeste række pr. tema gælder.
* Perioder er dag-måned uden år, gentages hvert år og må gå over nytår; "påske" = palmesøndag – 2. påskedag (T6).
  29-02 kan ikke vælges. Perioder for temaer med Automatisk må ikke overlappe (kontrolleres i år og de næste 10 år).
* Det aktive tema afgøres af serveren ud fra dansk dato (`today()` → dktime, T7). "Stop <tema> nu" gemmer den igangværende
  periodes startdato og ophører af sig selv, når perioden er slut. Det automatiske skift ved midnat logges ikke.
* `{fornavn}` = første ord i visningsnavnet for den profil, siden vises for (serveren afgør profilen, T5).
* "Vis sæsonpynt" gemmes pr. profil i `user_prefs` (nøgle `theme.show`); standard = vis (T8).
* Ændringer logges i aktivitetsloggen med navn, version, periode og pladser – aldrig filer eller billeder (T10).
Brugerfladen (PR B) må kun vise billederne som billeder (`<img>`/baggrund) og teksterne som tekst – aldrig som HTML.
"""
import base64
import datetime
import hashlib
import io
import json
import os
import re
import struct
import zipfile
import zlib
import xml.etree.ElementTree as ET
from pathlib import Path

import dktime

APP_VERSION = ''          # sættes af app.py ved start
ROOT = Path(__file__).resolve().parent
BUNDLED_DIR = ROOT / 'assets' / 'temaer'

MAX_ZIP = 5 * 1024 * 1024          # selve .zip-filen
MAX_FILES = 10                     # filer i pakken (beskrivelsen medregnet)
MAX_IMAGE = 1024 * 1024            # pr. billede, udpakket
MAX_TOTAL = 5 * 1024 * 1024        # alt udpakket
MAX_MANIFEST = 16 * 1024
MANIFEST = 'tema.json'
FORMAT = 1
SIZE_TOLERANCE = 0.02              # forholdet mellem bredde og højde må afvige 2 %
MAX_SCALE = 4                      # PNG må være op til 4 gange målet (skarpe skærme)

# Billeder: nøgle -> (filnavn uden endelse, bredde, højde, dansk navn). Mål fra designspec afsnit 5.
IMAGES = {
    'menu_top': ('menu-top', 232, 46, 'Menu øverst'),
    'menu_bottom': ('menu-bund', 232, 120, 'Menu nederst'),
    'band_wide': ('baand-bred', 670, 150, 'Bånd (bred tegning)'),
    'band_narrow': ('baand-smal', 150, 116, 'Bånd (smal tegning)'),
    'figure': ('figur', 70, 62, 'Figur på kassen'),
    'hat': ('hue', 30, 22, 'Hue på profilbilledet'),
}
# Pladser, administratoren vælger pr. tema (designspec afsnit 2). 'band' kræver den brede tegning; 'snow' kræver "sne": true.
PLACES = {
    'menu_top': 'Menu øverst',
    'menu_bottom': 'Menu nederst',
    'band': 'Bånd øverst på Min uge og EA – Min side',
    'snow': 'Sne på kasserne',
    'figure': 'Figur på kassen',
    'hat': 'Hue på profilbilledet',
}
PLACE_IMAGES = {'menu_top': ('menu_top',), 'menu_bottom': ('menu_bottom',), 'band': ('band_wide', 'band_narrow'),
                'figure': ('figure',), 'hat': ('hat',), 'snow': ()}
# Båndets baggrund: kun fem mørke Atea-farver med hvid tekst (krav 7). Værdierne er fra assets/atea-tokens.css.
BAND_COLORS = {
    'blaa-700': ('Blå 700', '#053D6A', '--color-blue-700'),
    'graa-800': ('Grå 800', '#1F2325', '--color-grey-800'),
    'teal-700': ('Teal 700', '#054452', '--color-teal-700'),
    'groen-700': ('Grøn 700', '#005300', '--color-green-700'),
    'roed-700': ('Rød 700', '#801619', '--color-red-700'),
}
TEXT_WHITE = '#FFFFFF'
TEXT_SUB = '#DBDDDF'               # grå 100 (båndets undertekst)
MANIFEST_KEYS = {'format', 'navn', 'version', 'beskrivelse', 'programversion', 'baandfarve', 'overskrift', 'undertekst',
                 'nedtaelling', 'periode', 'sne'}
LIMITS = {'navn': 30, 'beskrivelse': 120, 'overskrift': 40, 'undertekst': 60, 'nedtaelling': 60}
NAME_RE = re.compile(r"^[0-9A-Za-zÆØÅæøåÄÖÜäöüÉéèêáàíóúñ][0-9A-Za-zÆØÅæøåÄÖÜäöüÉéèêáàíóúñ '\-]*$")
VERSION_RE = re.compile(r'^\d{1,3}(\.\d{1,3}){0,2}$')
DAYMONTH_RE = re.compile(r'^(\d{1,2})-(\d{1,2})$')
EASTER = 'påske'
PREF = 'theme.show'
YEARS_AHEAD = 10                   # overlap kontrolleres i år og de næste 10 år (T6)
BUNDLED_AUTO_ON = {'jul'}          # medfølgende temaer med Automatisk fra start (ejerens beslutning 12-11-2026)

# Kontrollerne i kontroldialogen (designspec afsnit 4) – i den rækkefølge, de vises.
CHECKS = (
    ('kode', 'Kun billeder og tekst – ingen programkode'),
    ('net', 'Ingen henvisninger til internettet'),
    ('tekst', 'Ingen tekst i billederne'),
    ('maal', 'Billederne har de rigtige mål'),
    ('kontrast', 'Teksten i båndet kan læses (kontrastforhold)'),
)
RASTER_TEXT_NOTE = 'Tekst i PNG-billeder kan ikke kontrolleres – den, der har tegnet temaet, står inde for det.'

# ------------------------------------------------------------------------------------------------ SVG-hvidliste (T3)
SVG_NS = 'http://www.w3.org/2000/svg'
XLINK_NS = 'http://www.w3.org/1999/xlink'
XML_NS = 'http://www.w3.org/XML/1998/namespace'
SVG_ELEMENTS = {'svg', 'g', 'path', 'rect', 'circle', 'ellipse', 'line', 'polyline', 'polygon', 'defs', 'linearGradient',
                'radialGradient', 'stop', 'clipPath', 'mask', 'use', 'symbol'}
TEXT_ELEMENTS = {'text', 'tspan', 'textPath'}
PRESENTATION = {'fill', 'fill-opacity', 'fill-rule', 'stroke', 'stroke-width', 'stroke-opacity', 'stroke-linecap',
                'stroke-linejoin', 'stroke-miterlimit', 'stroke-dasharray', 'stroke-dashoffset', 'opacity', 'stop-color',
                'stop-opacity', 'clip-path', 'clip-rule', 'mask', 'display', 'visibility', 'color', 'vector-effect',
                'shape-rendering', 'paint-order', 'transform'}
SVG_ATTRS = PRESENTATION | {'id', 'class', 'd', 'x', 'y', 'x1', 'y1', 'x2', 'y2', 'cx', 'cy', 'r', 'rx', 'ry', 'fx', 'fy', 'fr',
                            'width', 'height', 'points', 'viewBox', 'preserveAspectRatio', 'version', 'offset',
                            'gradientUnits', 'gradientTransform', 'spreadMethod', 'clipPathUnits', 'maskUnits',
                            'maskContentUnits', 'pathLength', 'href', 'style'}
_BAD_VALUE = re.compile(r'data:|://|//|javascript:|vbscript:|expression\s*\(|@import|\\', re.I)
_ID = r'#[A-Za-z_][\w.\-]*'
_URL_LOCAL = re.compile(r'url\(\s*(?:' + _ID + r'|"' + _ID + r'"|\'' + _ID + r'\')\s*\)', re.I)
_HREF_LOCAL = re.compile(r'^\s*' + _ID + r'\s*$')


class PackageError(ValueError):
    """En temapakke, der ikke kan bruges. `problems` = [(kontrol, tekst)]."""

    def __init__(self, problems):
        self.problems = problems
        super().__init__('; '.join(t for _, t in problems))


class Conflict(ValueError):
    """Forældet kontrol/indstilling eller en tilstand, der ikke tillader handlingen (svar 409)."""

    def __init__(self, msg, **data):
        super().__init__(msg)
        self.data = data


# ================================================================================================ datoer og perioder
def today():
    """Dansk dato (T7). CRM_TEST_TODAY bruges KUN af testene (som deadlines.today)."""
    t = os.environ.get('CRM_TEST_TODAY', '').strip()
    if t:
        try:
            return datetime.date.fromisoformat(t[:10])
        except ValueError:
            pass
    return dktime.today()


def easter(year):
    """Påskedag (gregoriansk, den kendte anonyme påskeformel – kun standardbiblioteket)."""
    a, b, c = year % 19, year // 100, year % 100
    d, e = b // 4, b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i, k = c // 4, c % 4
    l_ = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l_) // 451
    month = (h + l_ - 7 * m + 114) // 31
    day = (h + l_ - 7 * m + 114) % 31 + 1
    return datetime.date(year, month, day)


def easter_period(year):
    """Palmesøndag – 2. påskedag (begge dage med)."""
    e = easter(year)
    return e - datetime.timedelta(days=7), e + datetime.timedelta(days=1)


def parse_daymonth(s, field='Datoen'):
    """'1-12' / '01-12' -> (12, 1) som (måned, dag). 29-02 kan ikke vælges (T6)."""
    m = DAYMONTH_RE.match(str(s or '').strip())
    if not m:
        raise ValueError(f'{field} skal skrives som dag-måned, fx 1-12.')
    day, month = int(m.group(1)), int(m.group(2))
    if (month, day) == (2, 29):
        raise ValueError(f'{field}: 29-02 kan ikke vælges, fordi datoen ikke findes hvert år.')
    try:
        datetime.date(2001, month, day)
    except ValueError:
        raise ValueError(f'{field}: {s} er ikke en dato.')
    return month, day


def fmt_dm(md):
    return f'{md[1]:02d}-{md[0]:02d}'


def norm_period(p):
    """Gyldig periode i fast form: None, 'påske' eller {'from': 'DD-MM', 'to': 'DD-MM'}. Ellers ValueError."""
    if p in (None, '', {}):
        return None
    if isinstance(p, str):
        if p.strip().casefold() in ('påske', 'paaske', 'easter'):
            return EASTER
        raise ValueError('Perioden skal være dag-måned – dag-måned eller "påske".')
    if not isinstance(p, dict) or set(p) - {'from', 'to', 'fra', 'til'}:
        raise ValueError('Perioden skal have en fra-dato og en til-dato.')
    a = parse_daymonth(p.get('from', p.get('fra')), 'Fra-datoen')
    b = parse_daymonth(p.get('to', p.get('til')), 'Til-datoen')
    if a == b:
        raise ValueError('Perioden skal være mindst to dage (fra og til er samme dag).')
    return {'from': fmt_dm(a), 'to': fmt_dm(b)}


def period_text(p):
    if not p:
        return ''
    if p == EASTER:
        return 'Palmesøndag – 2. påskedag'
    return f"{p['from']} – {p['to']}"


def occurrence(p, start_year):
    """Periodens forekomst, der STARTER i start_year: (første dag, sidste dag). Over nytår slutter den året efter."""
    if p == EASTER:
        return easter_period(start_year)
    a, b = parse_daymonth(p['from']), parse_daymonth(p['to'])
    first = datetime.date(start_year, *a)
    last = datetime.date(start_year + (1 if b < a else 0), *b)
    return first, last


def current_occurrence(p, d):
    """Forekomsten, der omfatter dagen d, ellers None."""
    if not p:
        return None
    for y in (d.year - 1, d.year):
        first, last = occurrence(p, y)
        if first <= d <= last:
            return first, last
    return None


def next_occurrence(p, d):
    """Første forekomst, der starter EFTER dagen d."""
    if not p:
        return None
    for y in (d.year, d.year + 1):
        first, last = occurrence(p, y)
        if first > d:
            return first, last
    return None


def _days(p, from_year, years):
    out = set()
    for y in range(from_year - 1, from_year + years + 1):
        first, last = occurrence(p, y)
        n = (last - first).days
        out.update(first + datetime.timedelta(days=i) for i in range(n + 1))
    lo, hi = datetime.date(from_year, 1, 1), datetime.date(from_year + years, 12, 31)
    return {x for x in out if lo <= x <= hi}


def overlap(p1, p2, d):
    """Første fælles dag for to perioder i år og de næste YEARS_AHEAD år, ellers None."""
    if not p1 or not p2:
        return None
    common = _days(p1, d.year, YEARS_AHEAD) & _days(p2, d.year, YEARS_AHEAD)
    common = sorted(x for x in common if x >= d) or sorted(common)
    return common[0] if common else None


def dm(d):
    return f'{d.day:02d}-{d.month:02d}'


# ================================================================================================ kontrol af pakken
def _version_tuple(v):
    return tuple(int(x) for x in str(v).split('.'))


def version_cmp(a, b):
    ta, tb = _version_tuple(a), _version_tuple(b)
    n = max(len(ta), len(tb))
    ta, tb = ta + (0,) * (n - len(ta)), tb + (0,) * (n - len(tb))
    return (ta > tb) - (ta < tb)


def _luminance(hexcolor):
    h = hexcolor.lstrip('#')
    rgb = [int(h[i:i + 2], 16) / 255 for i in (0, 2, 4)]
    lin = [x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4 for x in rgb]
    return 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2]


def contrast(fg, bg):
    a, b = sorted((_luminance(fg), _luminance(bg)), reverse=True)
    return round((a + 0.05) / (b + 0.05), 1)


def _read_member(z, info, limit):
    """Læs højst limit + 1 bytes – en zip-fil kan lyve om den udpakkede størrelse (zip-bombe)."""
    with z.open(info) as f:
        data = f.read(limit + 1)
    return data


def _sniff(data):
    if data.startswith(b'\x89PNG\r\n\x1a\n'):
        return 'image/png'
    head = data[:512].lstrip(b'\xef\xbb\xbf').lstrip()
    if head.startswith(b'<'):
        return 'image/svg+xml'
    return ''


_PNG_CHANNELS = {0: 1, 2: 3, 3: 1, 4: 2, 6: 4}
_PNG_DEPTHS = {0: (1, 2, 4, 8, 16), 2: (8, 16), 3: (1, 2, 4, 8), 4: (8, 16), 6: (8, 16)}
_ADAM7 = ((0, 0, 8, 8), (4, 0, 8, 8), (0, 4, 4, 8), (2, 0, 4, 4), (0, 2, 2, 4), (1, 0, 2, 2), (0, 1, 1, 2))


def _png_rows(w, h, ctype, depth, interlace):
    """Længden af hver række i de udpakkede billeddata (inkl. filterbyten), i rækkefølge – også for de syv
    delbilleder ved interlace."""
    bits = _PNG_CHANNELS[ctype] * depth
    row = lambda width: 1 + (width * bits + 7) // 8
    if not interlace:
        return [(h, row(w))]
    out = []
    for x0, y0, dx, dy in _ADAM7:
        pw, ph = (w - x0 + dx - 1) // dx, (h - y0 + dy - 1) // dy
        if pw > 0 and ph > 0:
            out.append((ph, row(pw)))
    return out


def _png_raw_size(w, h, ctype, depth, interlace):
    """Præcis størrelse af de udpakkede billeddata (med filterbyte pr. linje)."""
    return sum(n * size for n, size in _png_rows(w, h, ctype, depth, interlace))


def _png_filters_ok(out, rows):
    """Review AFL-309-4: hver række skal begynde med en gyldig filtertype (0–4). Sammen med den præcise længde er
    billeddataene dermed gyldige – alle øvrige bytes er pixelværdier. (Blokkene omkring dem kontrolleres i `_png_info`.)"""
    pos = 0
    for n, size in rows:
        for _ in range(n):
            if out[pos] > 4:
                return False
            pos += size
    return pos == len(out)


def _png_extra(typ, body, ctype, depth, plte_len, seen):
    """Review AFL-309-6: PNG's ekstra blokke kontrolleres efter en hvidliste – længde, værdier og placering. Returnerer
    årsagen, hvis blokken ikke kan bruges, ellers ''. Blokke uden for listen afvises i `_png_info` (de kan ikke
    kontrolleres). `seen` = bloktyperne før denne."""
    n = len(body)
    before_plte_idat = b'PLTE' not in seen and b'IDAT' not in seen
    if typ in (b'gAMA', b'sRGB', b'cHRM'):
        if not before_plte_idat:
            return 'står efter paletten eller billeddataene'
        if typ == b'gAMA' and (n != 4 or not int.from_bytes(body, 'big')):
            return 'har en ugyldig værdi'
        if typ == b'sRGB' and (n != 1 or body[0] > 3):
            return 'har en ugyldig værdi'
        if typ == b'cHRM' and n != 32:
            return 'har en forkert længde'
        return ''
    if typ in (b'tRNS', b'bKGD'):
        if b'IDAT' in seen:
            return 'står efter billeddataene'
        if ctype == 3:
            if not plte_len:
                return 'står før paletten'
            if typ == b'tRNS' and not 0 < n <= plte_len // 3:
                return 'har en forkert længde'
            if typ == b'bKGD' and (n != 1 or body[0] >= plte_len // 3):
                return 'har en ugyldig værdi'
            return ''
        if typ == b'tRNS' and ctype in (4, 6):
            return 'må ikke bruges ved billeder med gennemsigtighed'
        want = 2 if ctype in (0, 4) else 6
        if n != want:
            return 'har en forkert længde'
        if any(int.from_bytes(body[i:i + 2], 'big') >> depth for i in range(0, n, 2)):
            return 'har en ugyldig værdi'
        return ''
    if typ == b'pHYs':
        if b'IDAT' in seen:
            return 'står efter billeddataene'
        return '' if n == 9 and body[8] in (0, 1) else 'har en ugyldig værdi'
    if typ == b'tIME':
        if n != 7:
            return 'har en forkert længde'
        y, mo, d, hh, mi, ss = struct.unpack('>HBBBBB', body)
        return '' if 1 <= mo <= 12 and 1 <= d <= 31 and hh <= 23 and mi <= 59 and ss <= 60 else 'har en ugyldig værdi'
    if typ == b'tEXt':
        key, sep, text = body.partition(b'\x00')
        ok_char = lambda c: 32 <= c <= 126 or 161 <= c <= 255
        if not sep or not 1 <= len(key) <= 79 or not all(map(ok_char, key)) or key != key.strip() or b'  ' in key:
            return 'har et ugyldigt nøgleord'
        if any(c < 32 and c != 10 or 127 <= c <= 160 for c in text):
            return 'indeholder styretegn'
        return ''
    return None


_PNG_EXTRA_ONCE = {b'gAMA', b'sRGB', b'cHRM', b'tRNS', b'bKGD', b'pHYs', b'tIME'}   # tEXt må stå flere gange


def _png_info(data, fname):
    """(bredde, højde, problemer). Review AFL-309-2/-4/-6: hele filen kontrolleres:
    * signaturen og hver blok (hel, rigtig kontrolsum), IHDR først med gyldige værdier, IEND til sidst og intet efter;
    * de nødvendige blokke: PLTE (gyldig palet, før billeddataene ved palet), mindst én IDAT samlet;
    * de ekstra blokke efter en hvidliste (`_png_extra`: gAMA, sRGB, cHRM, tRNS, bKGD, pHYs, tIME, tEXt) med længde, værdier
      og placering; alle andre blokke (fx farveprofil iCCP, komprimeret tekst, animation) afvises med årsag;
    * billeddataene pakkes ud til præcis den størrelse, IHDR lover (højst den størrelse læses), og hver række – også i de
      syv delbilleder ved interlace – har filtertype 0–4.
    Dermed kontrolleres alle de blokke, en godkendt PNG må indeholde. Animeret PNG (acTL) afvises."""
    bad = lambda why='': (0, 0, [('pakke', f'{fname} kan ikke læses som PNG-billede{why}.')])
    if len(data) < 8 + 25 + 12 or data[:8] != b'\x89PNG\r\n\x1a\n' or data[12:16] != b'IHDR':
        return bad(' (filen er ufuldstændig)')
    pos, chunks, idat, info, plte_len = 8, [], [], None, 0
    while True:
        if pos + 12 > len(data):
            return bad(' (filen er afkortet)')
        n, typ = struct.unpack('>I4s', data[pos:pos + 8])
        if pos + 12 + n > len(data):
            return bad(' (en blok er afkortet)')
        body = data[pos + 8:pos + 8 + n]
        if struct.unpack('>I', data[pos + 8 + n:pos + 12 + n])[0] != zlib.crc32(typ + body) & 0xFFFFFFFF:
            return bad(' (forkert kontrolsum – filen er ødelagt)')
        if not chunks and typ != b'IHDR':
            return bad()
        seen = list(chunks)
        chunks.append(typ)
        pos += 12 + n
        if typ == b'IHDR':
            if n != 13 or seen:
                return bad()
            info = struct.unpack('>IIBBBBB', body)
            w, h, depth, ctype, comp, filt, interlace = info
            if not w or not h or ctype not in _PNG_CHANNELS or depth not in _PNG_DEPTHS[ctype] or comp or filt or interlace > 1:
                return bad(' (ugyldigt billedhoved)')
        elif typ == b'PLTE':
            if b'PLTE' in seen or b'IDAT' in seen or ctype in (0, 4) or not 0 < n <= 768 or n % 3:
                return bad(' (ugyldig palet)')
            plte_len = n
        elif typ == b'acTL':
            return 0, 0, [('kode', f'{fname} er et animeret billede. Temaer må ikke bevæge sig.')]
        elif typ == b'IDAT':
            if idat and seen[-1] != b'IDAT':
                return bad(' (billeddata er delt op)')
            idat.append(body)
        elif typ == b'IEND':
            if n:
                return bad(' (ugyldig slutblok)')
            break
        else:
            name = typ.decode('latin-1') if typ.isalpha() else typ.hex()
            why = _png_extra(typ, body, ctype, depth, plte_len, seen)
            if why is None:
                return bad(f' (blokken "{name}" kan ikke kontrolleres – gem billedet uden ekstra oplysninger, fx farveprofil)')
            if why:
                return bad(f' (blokken "{name}" {why})')
            if typ in _PNG_EXTRA_ONCE and typ in seen:
                return bad(f' (blokken "{name}" står flere gange)')
    if pos != len(data):
        return bad(' (der står data efter slutningen)')
    if not idat:
        return bad(' (ingen billeddata)')
    if ctype == 3 and not plte_len:
        return bad(' (paletten mangler)')
    want = _png_raw_size(w, h, ctype, depth, interlace)
    if want > 64 * 1024 * 1024:
        return bad(' (billedet er for stort)')
    z = zlib.decompressobj()
    try:
        out = z.decompress(b''.join(idat), want + 1)
    except zlib.error:
        return bad(' (billeddataene er ødelagte)')
    if len(out) != want or not z.eof:
        return bad(' (billeddataene passer ikke til billedets mål)')
    if not _png_filters_ok(out, _png_rows(w, h, ctype, depth, interlace)):
        return bad(' (billeddataene er ødelagte – ukendt filtertype)')
    return w, h, []


def _check_value(v, fname, where):
    """Review AFL-309-2: hvert "url(" skal være en hel, intern henvisning url(#id) – også et url( uden slutparentes
    (CSS læser det alligevel som en adresse) eller med en relativ/protokolrelativ adresse afvises."""
    probs = []
    if _BAD_VALUE.search(v):
        probs.append(('net', f'{fname}: {where} henviser til noget uden for billedet (fx en internetadresse eller data:).'))
    for m in re.finditer(r'url\(', v, re.I):
        ok = _URL_LOCAL.match(v, m.start())
        if not ok:
            ref = v[m.end():m.end() + 40]
            probs.append(('net', f'{fname}: {where} henviser uden for billedet eller er ufuldstændig (url({ref}).'))
    return probs


def _local(tag):
    if tag.startswith('{'):
        ns, name = tag[1:].split('}', 1)
        return ns, name
    return '', tag


def _svg_info(data, fname):
    """(bredde, højde ud fra viewBox, problemer). Hvidliste efter T3 – en SVG med noget uden for listen afvises."""
    probs = []
    try:
        text = data.decode('utf-8-sig')
    except UnicodeDecodeError:
        return 0, 0, [('pakke', f'{fname} skal være gemt som UTF-8.')]
    if re.search(r'<!(?!--)', text):
        probs.append(('kode', f'{fname} indeholder DOCTYPE, ENTITY eller CDATA. Det er ikke tilladt.'))
    pis = re.findall(r'<\?([^?]*)\?>', text)
    if any(not p.strip().lower().startswith('xml ') and p.strip().lower() != 'xml' for p in pis) or \
            (pis and not text.lstrip().startswith('<?xml')) or len(pis) > 1:
        probs.append(('kode', f'{fname} indeholder behandlingsinstruktioner (<?…?>). Det er ikke tilladt.'))
    if probs:
        return 0, 0, probs
    try:
        root = ET.fromstring(text)
    except ET.ParseError:
        return 0, 0, [('pakke', f'{fname} kan ikke læses som SVG-billede.')]
    ns, name = _local(root.tag)
    if ns != SVG_NS or name != 'svg':
        return 0, 0, [('pakke', f'{fname} er ikke et SVG-billede (mangler <svg xmlns="{SVG_NS}">).')]
    seen = set()
    for el in root.iter():
        if not isinstance(el.tag, str):   # kommentarer fjernes af parseren; for en sikkerheds skyld
            continue
        ns, name = _local(el.tag)
        if ns != SVG_NS:
            key = ('kode', f'{fname}: elementet {name} hører ikke til SVG og er ikke tilladt.')
        elif name in TEXT_ELEMENTS:
            key = ('tekst', f'{fname} indeholder tekst (<{name}>). Tekst skal stå i beskrivelsen, ikke i billedet.')
        elif name not in SVG_ELEMENTS:
            key = ('kode', f'{fname}: elementet <{name}> er ikke tilladt (kun tegneelementer).')
        else:
            key = None
        if key:
            if key not in seen:
                probs.append(key)
                seen.add(key)
            for an, av in el.attrib.items():   # også et afvist element kan pege på internettet – det skal stå i kontrollen
                if _local(an)[1] == 'href' and not _HREF_LOCAL.match(av):
                    probs.append(('net', f'{fname}: henvisningen {av[:40]!r} peger uden for billedet.'))
                else:
                    probs.extend(_check_value(av, fname, f'attributten {_local(an)[1]}'))
            continue
        if (el.text or '').strip() or (el.tail or '').strip():
            k = ('tekst', f'{fname} indeholder tekst uden for et tegneelement.')
            if k not in seen:
                probs.append(k)
                seen.add(k)
        for an, av in el.attrib.items():
            ans, aname = _local(an)
            if aname.lower().startswith('on'):
                probs.append(('kode', f'{fname}: attributten {aname} (programkode) er ikke tilladt.'))
                continue
            if ans == XLINK_NS and aname == 'href' or ans == '' and aname == 'href':
                if not _HREF_LOCAL.match(av) or name != 'use' and name not in ('linearGradient', 'radialGradient'):
                    probs.append(('net', f'{fname}: henvisningen {av[:40]!r} peger uden for billedet.'))
                continue
            if ans == XML_NS and aname == 'space':
                continue
            if ans or aname not in SVG_ATTRS:
                probs.append(('kode', f'{fname}: attributten {aname} er ikke tilladt.'))
                continue
            probs.extend(_check_value(av, fname, f'attributten {aname}'))
            if aname == 'style':
                for decl in av.split(';'):
                    if not decl.strip():
                        continue
                    prop = decl.split(':', 1)[0].strip().lower()
                    if ':' not in decl or prop not in PRESENTATION:
                        probs.append(('kode', f'{fname}: style-egenskaben {prop[:30]!r} er ikke tilladt.'))
    vb = (root.get('viewBox') or '').replace(',', ' ').split()
    try:
        x, y, w, h = (float(v) for v in vb)
        if w <= 0 or h <= 0:
            raise ValueError
    except ValueError:
        probs.append(('maal', f'{fname} mangler en gyldig viewBox (fx viewBox="0 0 670 150").'))
        return 0, 0, probs
    return w, h, probs


def _check_size(img, w, h, mime, fname):
    _, tw, th, label = IMAGES[img]
    if not w or not h:
        return []
    want = f'{tw} × {th}'
    if abs((w / h) / (tw / th) - 1) > SIZE_TOLERANCE:
        return [('maal', f'{fname} har forholdet {w:g} × {h:g}, men {label} skal være {want} (eller samme forhold).')]
    if mime != 'image/svg+xml' and not tw <= w <= tw * MAX_SCALE:
        return [('maal', f'{fname} er {w:g} × {h:g} px. {label} skal være {want} px (højst {MAX_SCALE} gange så stor).')]
    return []


def _text(m, key, probs, required=False):
    v = m.get(key)
    if v is None or v == '':
        if required:
            probs.append(('pakke', f'Beskrivelsen mangler feltet "{key}".'))
        return ''
    if not isinstance(v, str):
        probs.append(('pakke', f'Feltet "{key}" skal være tekst.'))
        return ''
    v = v.strip()
    if re.search(r'[\x00-\x1f\x7f<>]', v):
        probs.append(('pakke', f'Feltet "{key}" må ikke indeholde tegnene < > eller styretegn.'))
    lim = LIMITS.get(key)
    if lim and len(v) > lim:
        probs.append(('pakke', f'Feltet "{key}" er {len(v)} tegn – højst {lim}.'))
    return v


def _manifest(raw, probs):
    try:
        m = json.loads(raw.decode('utf-8-sig'))
    except (UnicodeDecodeError, ValueError):
        probs.append(('pakke', f'{MANIFEST} kan ikke læses (skal være JSON i UTF-8).'))
        return None
    if not isinstance(m, dict):
        probs.append(('pakke', f'{MANIFEST} skal være et JSON-objekt.'))
        return None
    extra = sorted(set(m) - MANIFEST_KEYS)
    if extra:
        probs.append(('pakke', f'{MANIFEST} har ukendte felter: {", ".join(extra[:5])}.'))
    if m.get('format') != FORMAT:
        probs.append(('pakke', f'{MANIFEST}: "format" skal være {FORMAT}.'))
    out = {'name': _text(m, 'navn', probs, True), 'description': _text(m, 'beskrivelse', probs),
           'title': _text(m, 'overskrift', probs), 'subtitle': _text(m, 'undertekst', probs)}
    if out['name'] and not NAME_RE.match(out['name']):
        probs.append(('pakke', 'Navnet må kun indeholde bogstaver, tal, mellemrum, bindestreg og apostrof.'))
    v = m.get('version')
    out['version'] = str(v).strip() if isinstance(v, (str, int, float)) and not isinstance(v, bool) else ''
    if not VERSION_RE.match(out['version']):
        probs.append(('pakke', 'Versionen skal skrives som tal med punktum, fx 1.0 eller 1.2.'))
        out['version'] = ''
    pv = m.get('programversion')
    out['min_program'] = str(pv).strip() if isinstance(pv, str) else ''
    if not re.match(r'^\d{1,3}\.\d{1,3}\.\d{1,3}$', out['min_program']):
        probs.append(('pakke', 'Feltet "programversion" skal være en programversion, fx 1.60.0.'))
        out['min_program'] = ''
    elif APP_VERSION and version_cmp(out['min_program'], APP_VERSION) > 0:
        probs.append(('version', f'Temaet kræver programversion {out["min_program"]} eller nyere.'))
    color = m.get('baandfarve')
    out['band_color'] = color if color in BAND_COLORS else ''
    if color is not None and color not in BAND_COLORS:
        probs.append(('pakke', 'Båndets farve skal være en af: ' + ', '.join(BAND_COLORS) + '.'))
    for k in ('overskrift', 'undertekst'):
        vv = out['title' if k == 'overskrift' else 'subtitle']
        bad = set(re.findall(r'\{([^}]*)\}', vv)) - ({'fornavn'} if k == 'overskrift' else set())
        if bad or vv.count('{') != vv.count('}'):
            probs.append(('pakke', f'Feltet "{k}" har en ukendt pladsholder. Kun {{fornavn}} i overskriften.'))
    out['countdown'] = None
    cd = m.get('nedtaelling')
    if cd is not None:
        if not isinstance(cd, dict) or set(cd) - {'dato', 'tekst'}:
            probs.append(('pakke', 'Feltet "nedtaelling" skal have "dato" (dag-måned) og "tekst".'))
        else:
            t = _text(cd, 'tekst', probs, True)
            if len(t) > LIMITS['nedtaelling']:
                probs.append(('pakke', f'Nedtællingens tekst er {len(t)} tegn – højst {LIMITS["nedtaelling"]}.'))
            if t and ('{dage}' not in t or set(re.findall(r'\{([^}]*)\}', t)) - {'dage'}):
                probs.append(('pakke', 'Nedtællingens tekst skal indeholde {dage} og ingen andre pladsholdere.'))
            try:
                out['countdown'] = {'date': fmt_dm(parse_daymonth(cd.get('dato'), 'Nedtællingens dato')), 'text': t}
            except ValueError as e:
                probs.append(('pakke', str(e)))
    try:
        out['period'] = norm_period(m.get('periode'))
    except ValueError as e:
        probs.append(('pakke', 'Foreslået periode: ' + str(e)))
        out['period'] = None
    sne = m.get('sne', False)
    if not isinstance(sne, bool):
        probs.append(('pakke', 'Feltet "sne" skal være true eller false.'))
        sne = False
    out['snow'] = sne
    return out


def check_package(raw):
    """Kontrollér en temapakke (bytes). Returnerer (pakke, problemer). pakke = {'manifest', 'images': {nøgle: (mime, data,
    bredde, højde)}, 'size', 'sha256', 'raster'} – også når der er problemer (til kontroldialogen); kun pakker uden problemer
    må gemmes. Intet gemmes og intet skrives på disken."""
    probs = []
    pkg = {'manifest': None, 'images': {}, 'size': len(raw or b''), 'sha256': hashlib.sha256(raw or b'').hexdigest(), 'raster': []}
    if not raw:
        return pkg, [('pakke', 'Filen er tom.')]
    if len(raw) > MAX_ZIP:
        return pkg, [('pakke', f'Temapakken fylder {len(raw) / 1048576:.1f} MB – højst 5 MB.')]
    try:
        z = zipfile.ZipFile(io.BytesIO(raw))
        infos = z.infolist()
    except (zipfile.BadZipFile, zipfile.LargeZipFile, ValueError, OSError):
        return pkg, [('pakke', 'Filen er ikke en .zip-fil.')]
    if len(infos) > MAX_FILES:
        return pkg, [('pakke', f'Temapakken har {len(infos)} filer – højst {MAX_FILES}.')]
    names = {v[0]: k for k, v in IMAGES.items()}
    total, seen, manifest_raw = 0, set(), None
    for info in infos:
        fname = info.filename
        if fname in seen:
            probs.append(('pakke', f'Filen {fname} står flere gange i pakken.'))
            continue
        seen.add(fname)
        if info.is_dir() or '/' in fname or '\\' in fname:
            probs.append(('kode', f'{fname}: mapper er ikke tilladt – alle filer skal ligge direkte i pakken.'))
            continue
        if info.flag_bits & 0x1:
            probs.append(('pakke', f'{fname} er krypteret. Det er ikke tilladt.'))
            continue
        if info.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED):
            probs.append(('pakke', f'{fname} er pakket på en måde, programmet ikke læser (kun almindelig zip).'))
            continue
        stem, dot, ext = fname.rpartition('.')
        if fname == MANIFEST:
            limit = MAX_MANIFEST
        elif dot and stem in names and ext.lower() in ('svg', 'png'):
            limit = MAX_IMAGE
        elif dot and stem in names and ext.lower() == 'webp':
            # Ejerens beslutning 12-11-2026 (review AFL-309-4): kun SVG og PNG, fordi kun de kan kontrolleres helt.
            probs.append(('pakke', f'{fname}: WebP-billeder kan ikke bruges i en temapakke. Gem billedet som PNG eller SVG.'))
            continue
        else:
            probs.append(('kode', f'{fname} er ikke tilladt i en temapakke (kun {MANIFEST} og billeder med de faste navne).'))
            continue
        if info.file_size > limit:
            probs.append(('pakke', f'{fname} fylder {info.file_size / 1048576:.1f} MB udpakket – højst {limit // 1024} kB.'))
            continue
        try:
            data = _read_member(z, info, limit)
        except (zipfile.BadZipFile, OSError, RuntimeError, ValueError, EOFError):
            probs.append(('pakke', f'{fname} kan ikke læses (ødelagt zip-fil).'))
            continue
        if len(data) > limit:
            probs.append(('pakke', f'{fname} fylder mere udpakket, end zip-filen oplyser – højst {limit // 1024} kB.'))
            continue
        total += len(data)
        if total > MAX_TOTAL:
            return pkg, probs + [('pakke', 'Temapakken fylder mere end 5 MB udpakket.')]
        if fname == MANIFEST:
            manifest_raw = data
            continue
        img = names[stem]
        if any(k == img for k in pkg['images']):
            probs.append(('pakke', f'Der er flere billeder til {IMAGES[img][3]} (fx både .svg og .png).'))
            continue
        mime = _sniff(data)
        want = {'svg': 'image/svg+xml', 'png': 'image/png'}[ext.lower()]
        if mime != want:
            probs.append(('kode', f'{fname} er ikke et {ext.upper()}-billede (indholdet passer ikke til endelsen).'))
            continue
        w, h, p = (_svg_info if mime == 'image/svg+xml' else _png_info)(data, fname)
        p = p + ([] if p else _check_size(img, w, h, mime, fname))
        probs.extend(p)
        if not p:
            pkg['images'][img] = (mime, data, int(round(w)), int(round(h)))
            if mime != 'image/svg+xml':
                pkg['raster'].append(fname)
    if manifest_raw is None:
        probs.append(('pakke', f'Pakken mangler beskrivelsen {MANIFEST}.'))
    else:
        pkg['manifest'] = _manifest(manifest_raw, probs)
    probs = list(dict.fromkeys(probs))   # samme fund nævnes kun én gang
    m = pkg['manifest']
    if not any(names[n.rpartition('.')[0]] for n in seen if n.rpartition('.')[0] in names):
        probs.append(('pakke', 'Pakken skal have mindst ét billede.'))
    if m:
        if 'band_wide' in pkg['images'] or any(n.startswith('baand-bred.') for n in seen):
            if not m['title']:
                probs.append(('pakke', 'Båndet kræver en overskrift i beskrivelsen ("overskrift").'))
            if not m['band_color']:
                probs.append(('kontrast', 'Båndet kræver en baggrundsfarve ("baandfarve") blandt de fem mørke Atea-farver.'))
        if 'band_narrow' in pkg['images'] and 'band_wide' not in pkg['images'] and not any(n.startswith('baand-bred.') for n in seen):
            probs.append(('pakke', 'Den smalle båndtegning kræver også den brede (baand-bred).'))
        if m['band_color']:
            hexc = BAND_COLORS[m['band_color']][1]
            if contrast(TEXT_WHITE, hexc) < 4.5 or contrast(TEXT_SUB, hexc) < 4.5:
                probs.append(('kontrast', 'Teksten i båndet kan ikke læses på den valgte farve.'))
    return pkg, probs


def places_in(pkg_manifest, image_keys):
    """De pladser, pakken har billeder (eller sne) til – i fast rækkefølge."""
    out = []
    for p in PLACES:
        if p == 'band' and 'band_wide' in image_keys or p == 'snow' and (pkg_manifest or {}).get('snow') or p in image_keys:
            out.append(p)
    return out


def first_name(name):
    parts = str(name or '').split()
    return parts[0] if parts else ''


def fill_title(title, fornavn):
    """{fornavn} -> fornavnet; uden navn fjernes {fornavn} og kommaet foran ("Glædelig jul")."""
    if fornavn:
        return title.replace('{fornavn}', fornavn).strip()
    return re.sub(r'\s+', ' ', re.sub(r',?\s*\{fornavn\}', '', title)).strip(' ,')


def countdown_days(cd, d, last=None):
    """Dage til nedtællingens dato – kun FØR datoen og (for det aktive tema) inden for den igangværende periode."""
    if not cd:
        return None
    month, day = parse_daymonth(cd['date'])
    for y in (d.year, d.year + 1):
        target = datetime.date(y, month, day)
        if target > d:
            break
    if last is not None and target > last:
        return None
    return (target - d).days


def texts(manifest, fornavn, d, last=None):
    days = countdown_days(manifest.get('countdown'), d, last)
    return {'title': fill_title(manifest.get('title', ''), fornavn), 'subtitle': manifest.get('subtitle', ''),
            'countdown': manifest['countdown']['text'].replace('{dage}', str(days)) if days is not None else ''}


# ================================================================================================ lagring (T1)
def setup(c):
    c.execute('CREATE TABLE IF NOT EXISTS theme_packages (id INTEGER PRIMARY KEY, name TEXT NOT NULL, key TEXT NOT NULL, '
              'version TEXT NOT NULL, manifest TEXT NOT NULL, size INTEGER NOT NULL, sha256 TEXT NOT NULL, '
              'uploaded_at TEXT NOT NULL, uploaded_by TEXT NOT NULL, removed_at TEXT, removed_by TEXT)')
    c.execute('CREATE TABLE IF NOT EXISTS theme_images (package_id INTEGER NOT NULL, image TEXT NOT NULL, mime TEXT NOT NULL, '
              'width INTEGER, height INTEGER, data BLOB NOT NULL, PRIMARY KEY(package_id, image))')
    c.execute("CREATE TABLE IF NOT EXISTS theme_settings (id INTEGER PRIMARY KEY, key TEXT NOT NULL, period TEXT NOT NULL DEFAULT '', "
              "auto INTEGER NOT NULL DEFAULT 0, places TEXT NOT NULL DEFAULT '', stopped TEXT NOT NULL DEFAULT '', "
              "at TEXT NOT NULL, by TEXT NOT NULL)")
    c.execute('CREATE INDEX IF NOT EXISTS theme_settings_key ON theme_settings(key, id)')
    for t in ('theme_packages', 'theme_images', 'theme_settings'):
        c.execute(f"CREATE TRIGGER IF NOT EXISTS {t}_no_delete BEFORE DELETE ON {t} BEGIN SELECT RAISE(ABORT,'Sæsontemaer kan ikke slettes'); END")
    for t in ('theme_images', 'theme_settings'):
        c.execute(f"CREATE TRIGGER IF NOT EXISTS {t}_no_update BEFORE UPDATE ON {t} BEGIN SELECT RAISE(ABORT,'Sæsontemaer kan ikke ændres'); END")
    # Kun "Fjern" (removed_at/removed_by) må skrives – én gang. Alt andet i en gemt pakke er låst.
    c.execute("CREATE TRIGGER IF NOT EXISTS theme_packages_no_update BEFORE UPDATE ON theme_packages WHEN "
              "OLD.removed_at IS NOT NULL OR NEW.name IS NOT OLD.name OR NEW.key IS NOT OLD.key OR NEW.version IS NOT OLD.version "
              "OR NEW.manifest IS NOT OLD.manifest OR NEW.size IS NOT OLD.size OR NEW.sha256 IS NOT OLD.sha256 "
              "OR NEW.uploaded_at IS NOT OLD.uploaded_at OR NEW.uploaded_by IS NOT OLD.uploaded_by OR NEW.removed_at IS NULL "
              "BEGIN SELECT RAISE(ABORT,'Sæsontemaer kan ikke ændres'); END")


def _now():
    return datetime.datetime.now().isoformat(timespec='seconds')


def theme_key(name):
    return ' '.join(str(name or '').split()).casefold()


def _slug(name):
    return re.sub(r'[^a-z0-9]+', '-', theme_key(name).translate(str.maketrans({'æ': 'ae', 'ø': 'oe', 'å': 'aa'}))).strip('-')


_bundled_cache = {'sig': None, 'themes': {}, 'problems': {}}


def _zip_dir(d):
    """Mappens filer som en .zip i hukommelsen, så et medfølgende tema får PRÆCIS samme kontrol som en uploadet pakke."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
        for f in sorted(d.iterdir()):
            z.writestr(f.name + ('/' if f.is_dir() else ''), b'' if f.is_dir() else f.read_bytes())
    return buf.getvalue()


def bundled():
    """{nøgle: tema} for de medfølgende temaer i assets/temaer/<mappe>/. Et medfølgende tema med problemer bruges ikke."""
    if not BUNDLED_DIR.is_dir():
        return {}
    dirs = sorted(p for p in BUNDLED_DIR.iterdir() if p.is_dir())
    sig = tuple((d.name, tuple((f.name, f.stat().st_mtime_ns, f.stat().st_size) for f in sorted(d.iterdir()))) for d in dirs) + (APP_VERSION,)
    if sig == _bundled_cache['sig']:
        return _bundled_cache['themes']
    themes, problems = {}, {}
    for d in dirs:
        raw = _zip_dir(d)
        pkg, probs = check_package(raw)
        if probs or not pkg['manifest']:
            problems[d.name] = probs
            continue
        m = pkg['manifest']
        k = theme_key(m['name'])
        themes[k] = {'ref': 'm-' + _slug(m['name']), 'key': k, 'name': m['name'], 'version': m['version'], 'manifest': m,
                     'images': {i: v for i, v in pkg['images'].items()}, 'bundled': True, 'uploaded_at': '', 'uploaded_by': '',
                     'size': pkg['size'], 'raster': pkg['raster']}
    _bundled_cache.update(sig=sig, themes=themes, problems=problems)
    return themes


def _uploaded(c):
    """{nøgle: nyeste ikke-fjernede uploadede pakke} – kun metadata (billederne hentes ved behov)."""
    out = {}
    for pid, name, key, version, manifest, size, at, by in c.execute(
            'SELECT id,name,key,version,manifest,size,uploaded_at,uploaded_by FROM theme_packages WHERE removed_at IS NULL ORDER BY id'):
        m = json.loads(manifest)
        imgs = [r[0] for r in c.execute('SELECT image FROM theme_images WHERE package_id=?', (pid,))]
        cur = out.get(key)
        if cur and version_cmp(cur['version'], version) >= 0:
            continue
        out[key] = {'ref': str(pid), 'id': pid, 'key': key, 'name': name, 'version': version, 'manifest': m,
                    'image_keys': imgs, 'bundled': False, 'uploaded_at': at, 'uploaded_by': by, 'size': size}
    return out


def themes(c):
    """{nøgle: det tema, der gælder} – den højeste version af medfølgende og uploadede (ikke fjernede)."""
    out = {}
    for k, t in bundled().items():
        out[k] = dict(t, image_keys=list(t['images']), has_bundled=True)
    for k, t in _uploaded(c).items():
        b = out.get(k)
        if not b or version_cmp(t['version'], b['version']) > 0:
            out[k] = dict(t, has_bundled=bool(b), bundled_version=b['version'] if b else '')
    return out


def _settings_row(c, key):
    r = c.execute('SELECT period,auto,places,stopped,at,by FROM theme_settings WHERE key=? ORDER BY id DESC LIMIT 1', (key,)).fetchone()
    return r


def _default_auto(c, t, period):
    """Automatisk uden gemt række: kun for de medfølgende temaer i BUNDLED_AUTO_ON (ejerens beslutning 12-11-2026: Jul er
    slået til fra start) – og kun når perioden ikke overlapper et andet tema, hvis gemte række har Automatisk."""
    if t['key'] not in BUNDLED_AUTO_ON or not t.get('has_bundled', t.get('bundled')) or not period:
        return False
    d = today()
    for key, per in c.execute('SELECT key, period FROM theme_settings s WHERE auto=1 AND key<>? AND id=(SELECT MAX(id) FROM '
                              'theme_settings WHERE key=s.key)', (t['key'],)):
        other = EASTER if per == EASTER else (json.loads(per) if per else None)
        if other and overlap(period, other, d):
            return False
    return True


def settings(c, t):
    """Temaets gældende indstillinger. Uden gemt række: den foreslåede periode, alle pladser og Automatisk FRA – undtagen
    de medfølgende temaer i BUNDLED_AUTO_ON (`_default_auto`)."""
    r = _settings_row(c, t['key'])
    avail = places_in(t['manifest'], t['image_keys'])
    if not r:
        period = t['manifest'].get('period')
        return {'period': period, 'auto': _default_auto(c, t, period), 'places': avail, 'places_default': True, 'stopped': '',
                'saved': False}
    period = json.loads(r[0]) if r[0] and r[0] != EASTER else (EASTER if r[0] == EASTER else None)
    places = [p for p in json.loads(r[2]) if p in avail] if r[2] else avail
    return {'period': period, 'auto': bool(r[1]) and period is not None, 'places': places, 'places_default': not r[2],
            'stopped': r[3], 'saved': True}


def _period_store(p):
    return '' if not p else EASTER if p == EASTER else json.dumps(p, sort_keys=True)


def rev(c):
    a = c.execute('SELECT COALESCE(MAX(id),0), COUNT(removed_at) FROM theme_packages').fetchone()
    b = c.execute('SELECT COALESCE(MAX(id),0) FROM theme_settings').fetchone()
    return f'{a[0]}.{a[1]}.{b[0]}'


def _state(c, d):
    """Alle temaer med indstillinger og hvilket der er aktivt på dagen d."""
    ts = themes(c)
    rows = []
    for k, t in ts.items():
        s = settings(c, t)
        occ = current_occurrence(s['period'], d) if s['auto'] else None
        stopped = bool(occ) and s['stopped'] == occ[0].isoformat()
        rows.append({'t': t, 's': s, 'occ': occ, 'active': bool(occ) and not stopped, 'stopped': stopped,
                     'next': next_occurrence(s['period'], d) if s['auto'] else None})
    rows.sort(key=lambda r: (r['t']['name'].casefold(), r['t']['key']))
    active = next((r for r in rows if r['active']), None)
    return rows, active


def active_theme(c, d):
    """Det tema, der er aktivt på dagen d (dict), ellers None."""
    _, a = _state(c, d)
    return a


# ================================================================================================ visning
def image_url(t, img):
    return f"/api/temaer/billede/{t['ref']}/{img}"


def image_blob(c, ref, img):
    """(mime, data) for et billede – medfølgende ('m-<navn>') eller uploadet (pakkens id). Også fjernede pakker kan vises
    ikke; et fjernet tema findes ikke længere."""
    if img not in IMAGES:
        return None
    if ref.startswith('m-'):
        for t in bundled().values():
            if t['ref'] == ref and img in t['images']:
                return t['images'][img][:2]
        return None
    if not ref.isdigit():
        return None
    r = c.execute('SELECT i.mime,i.data FROM theme_images i JOIN theme_packages p ON p.id=i.package_id '
                  'WHERE i.package_id=? AND i.image=? AND p.removed_at IS NULL', (int(ref), img)).fetchone()
    return (r[0], bytes(r[1])) if r else None


def _view(t, s, fornavn, d, last=None, places=None):
    m = t['manifest']
    places = list(s['places'] if places is None else places)
    color = BAND_COLORS.get(m.get('band_color') or '')
    return {'key': t['key'], 'name': t['name'], 'version': t['version'], 'places': places,
            'images': {i: image_url(t, i) for i in t['image_keys'] if any(i in PLACE_IMAGES.get(p, ()) for p in places)},
            'band': {'color': m.get('band_color') or '', 'token': color[2] if color else '', 'hex': color[1] if color else '',
                     **texts(m, fornavn, d, last)} if 'band' in places else None,
            'snow': 'snow' in places}


def get_show(c, users_mod, name):
    p = users_mod.profile(c, name)
    if not p:
        return True
    r = c.execute('SELECT value FROM user_prefs WHERE employee_id=? AND key=?', (p['id'], PREF)).fetchone()
    return not (r and r[0] == '0')


def set_show(c, users_mod, name, show):
    """"Vis sæsonpynt" pr. profil – serveren afgør profilen. Gælder også kommende temaer. Logges ikke (visningsvalg)."""
    p = users_mod.profile(c, name)
    if not p:
        raise users_mod.Forbidden('Log ind først. Valget gemmes på din profil.')
    if not isinstance(show, bool):
        raise ValueError('Ugyldigt valg')
    c.execute('INSERT INTO user_prefs(employee_id,key,value) VALUES(?,?,?) ON CONFLICT(employee_id,key) DO UPDATE SET value=excluded.value',
              (p['id'], PREF, '1' if show else '0'))
    return {'show': show}


def active_view(c, users_mod, name, d, preview=None, is_admin=False):
    """Det, siden skal vise for profilen: aktivt tema (eller administratorens forhåndsvisning), profilens valg og dagen.
    `show` = profilens "Vis sæsonpynt". Forhåndsvisning (kun administrator) viser temaet uanset periode – intet gemmes."""
    rows, a = _state(c, d)
    fornavn = first_name(name)
    out = {'today': d.isoformat(), 'show': get_show(c, users_mod, name), 'active': None, 'preview': None}
    if a:
        out['active'] = _view(a['t'], a['s'], fornavn, d, a['occ'][1])
    if preview:
        if not is_admin:
            raise users_mod.Forbidden('Kun administratoren kan forhåndsvise temaer.')
        r = next((x for x in rows if x['t']['key'] == theme_key(preview)), None)
        if not r:
            raise ValueError('Temaet findes ikke.')
        out['preview'] = _view(r['t'], r['s'], fornavn, d)
    return out


def _status(r, d):
    s = r['s']
    if not s['period']:
        return {'state': 'none', 'text': 'Ingen periode'}
    if not s['auto']:
        return {'state': 'off', 'text': 'Automatisk er slået fra'}
    if r['active']:
        return {'state': 'active', 'text': f"Aktiv · til {dm(r['occ'][1])}", 'until': r['occ'][1].isoformat()}
    if r['stopped']:
        nx = r['next']
        return {'state': 'stopped', 'text': f"Stoppet · starter igen {dm(nx[0])}" if nx else 'Stoppet', 'next': nx[0].isoformat() if nx else ''}
    nx = r['next']
    return {'state': 'later', 'text': f'Næste {dm(nx[0])}', 'next': nx[0].isoformat()} if nx else {'state': 'none', 'text': 'Ingen periode'}


def overview(c, d, can_edit):
    """Indstillinger → System → Sæsontema: alle temaer, perioder, Automatisk, status og pladser. Kun læsning."""
    rows, a = _state(c, d)
    items = []
    for r in rows:
        t, s = r['t'], r['s']
        st = _status(r, d)
        items.append({'key': t['key'], 'name': t['name'], 'version': t['version'], 'bundled': t['bundled'],
                      'has_bundled': t.get('has_bundled', False), 'bundled_version': t.get('bundled_version', ''),
                      'uploaded_at': t['uploaded_at'], 'uploaded_by': t['uploaded_by'],
                      'description': t['manifest'].get('description', ''), 'thumb': image_url(t, _thumb(t)) if _thumb(t) else '',
                      'period': s['period'], 'period_text': period_text(s['period']), 'suggested_period': t['manifest'].get('period'),
                      'auto': s['auto'], 'places': s['places'], 'available_places': places_in(t['manifest'], t['image_keys']),
                      'status': st, 'removable': not t['bundled'] and not r['active']})
    upcoming = sorted((r for r in rows if r['next'] and not r['active']), key=lambda r: r['next'][0])
    # Den nærmeste kommende periode vises som "Næste" (teal); de øvrige som "Næste" i gråt (tillæg 1 A).
    if upcoming:
        nk = upcoming[0]['t']['key']
        for it in items:
            if it['key'] == nk and it['status']['state'] == 'later':
                it['status']['state'] = 'next'
    nxt = upcoming[0] if upcoming else None
    now = {'active': {'key': a['t']['key'], 'name': a['t']['name'], 'until': a['occ'][1].isoformat()} if a else None,
           'next': {'key': nxt['t']['key'], 'name': nxt['t']['name'], 'from': nxt['next'][0].isoformat()} if nxt else None}
    y = d.year
    return {'today': d.isoformat(), 'themes': items, 'now': now, 'rev': rev(c), 'can_edit': bool(can_edit),
            'places': PLACES, 'band_colors': {k: {'label': v[0], 'hex': v[1], 'token': v[2]} for k, v in BAND_COLORS.items()},
            'easter': {str(yy): [x.isoformat() for x in easter_period(yy)] for yy in (y, y + 1)},
            'limits': {'zip': MAX_ZIP, 'files': MAX_FILES, 'image': MAX_IMAGE, 'total': MAX_TOTAL}}


def _thumb(t):
    for i in ('band_wide', 'menu_top', 'menu_bottom', 'figure', 'band_narrow', 'hat'):
        if i in t['image_keys']:
            return i
    return ''


# ================================================================================================ kontrol (dialogen)
def _token(sha, r):
    return f'{sha}:{r}'


def report(c, raw, d, fornavn):
    """Kontroldialogen (designspec afsnit 4 + tillæg 1 B). Gemmer intet. `token` skal sendes med "Gem tema"."""
    pkg, probs = check_package(raw)
    m = pkg['manifest']
    info, warnings, notes = {}, [], []
    replaces = None
    ts = themes(c)
    if m and m['name']:
        k = theme_key(m['name'])
        cur = ts.get(k)
        if cur and m['version']:
            replaces = {'name': cur['name'], 'version': cur['version'], 'bundled': cur['bundled']}
            if version_cmp(m['version'], cur['version']) <= 0:
                probs.append(('version', f"{cur['name']} {cur['version']} findes allerede. En ny pakke skal have en højere version "
                                         f"(nu {m['version']})."))
        if m['period'] and not cur:
            for k2, t2 in ts.items():
                s2 = settings(c, t2)
                if s2['auto'] and overlap(m['period'], s2['period'], d):
                    warnings.append(f"Perioden overlapper {t2['name']}. Ret datoerne, før temaet kan komme af sig selv.")
                    break
        info = {'name': m['name'], 'version': m['version'], 'description': m['description'], 'min_program': m['min_program'],
                'size': pkg['size'], 'max_size': MAX_ZIP, 'band_color': m['band_color'], 'snow': m['snow'],
                'texts': texts(m, fornavn, d) if m['title'] or m['subtitle'] or m['countdown'] else None,
                'suggested_period': m['period'], 'suggested_period_text': period_text(m['period']),
                'auto_on_save': bool(m['period']) and not warnings and not replaces}
    if pkg['raster']:
        notes.append(RASTER_TEXT_NOTE)
    checks = []
    for key, label in CHECKS:
        mine = [t for k, t in probs if k == key]
        row = {'key': key, 'label': label, 'ok': not mine, 'problems': mine}
        if key == 'tekst' and not mine and pkg['raster']:
            row['note'] = RASTER_TEXT_NOTE
        if key == 'kontrast' and m and m['band_color']:
            hexc = BAND_COLORS[m['band_color']][1]
            row['ratio'] = {'title': contrast(TEXT_WHITE, hexc), 'subtitle': contrast(TEXT_SUB, hexc)}
        checks.append(row)
    image_keys = list(pkg['images'])
    present = places_in(m, image_keys) if m else []
    out = {'ok': not probs, 'problems': [{'check': k, 'text': t} for k, t in probs],
           'general': [t for k, t in probs if k in ('pakke', 'version')], 'checks': checks, 'info': info,
           'replaces': replaces, 'warnings': warnings, 'notes': notes,
           'places': [{'key': p, 'label': PLACES[p], 'present': p in present} for p in PLACES],
           # Kun billeder, der har bestået deres egen kontrol, og kun som data-URL til <img> (aldrig indsat som HTML).
           'images': {i: f"data:{v[0]};base64,{base64.b64encode(v[1]).decode('ascii')}" for i, v in pkg['images'].items()},
           'token': _token(pkg['sha256'], rev(c))}
    return out


# ================================================================================================ ændringer (kun administrator)
def _log(activity, c, action, t, **kw):
    activity.log(c, action, 'theme', t['key'], ref=f"{t['name']} {t['version']}".strip(), **kw)


def save_package(c, activity, raw, token, actor, d):
    """"Gem tema" / "Erstat …": kontrollér pakken igen og gem den (kun tilføjelse). Forældet kontrol -> Conflict (409).
    Et nyt tema får den foreslåede periode og Automatisk, hvis perioden ikke overlapper (tillæg 1 B)."""
    pkg, probs = check_package(raw)
    if not token or token != _token(pkg['sha256'], rev(c)):
        raise Conflict('Kontrollen er forældet – temaerne er ændret, siden pakken blev kontrolleret. Kontrollér pakken igen. Intet er gemt.')
    m = pkg['manifest']
    if probs or not m:
        raise PackageError(probs or [('pakke', 'Temapakken kan ikke bruges.')])
    k = theme_key(m['name'])
    ts = themes(c)
    cur = ts.get(k)
    if cur and version_cmp(m['version'], cur['version']) <= 0:
        raise PackageError([('version', f"{cur['name']} {cur['version']} findes allerede. En ny pakke skal have en højere version.")])
    now = _now()
    pid = c.execute('INSERT INTO theme_packages(name,key,version,manifest,size,sha256,uploaded_at,uploaded_by) VALUES(?,?,?,?,?,?,?,?)',
                    (m['name'], k, m['version'], json.dumps(m, ensure_ascii=False, sort_keys=True), pkg['size'], pkg['sha256'],
                     now, actor or '')).lastrowid
    for img, (mime, data, w, h) in pkg['images'].items():
        c.execute('INSERT INTO theme_images(package_id,image,mime,width,height,data) VALUES(?,?,?,?,?,?)', (pid, img, mime, w, h, data))
    t = {'key': k, 'name': m['name'], 'version': m['version']}
    places = places_in(m, list(pkg['images']))
    warning = ''
    if cur:
        _log(activity, c, 'theme_replaced', t, old=cur['version'], new=m['version'],
             details={'pladser': places, 'erstatter': 'medfølgende' if cur['bundled'] else 'uploadet'})
        auto = settings(c, cur)['auto']
    else:
        auto = bool(m['period'])
        for k2, t2 in ts.items():
            s2 = settings(c, t2)
            if auto and s2['auto'] and overlap(m['period'], s2['period'], d):
                auto = False
                warning = f"Perioden overlapper {t2['name']}. Ret datoerne, før temaet kan komme af sig selv."
        c.execute('INSERT INTO theme_settings(key,period,auto,places,stopped,at,by) VALUES(?,?,?,?,?,?,?)',
                  (k, _period_store(m['period']), int(auto), '', '', now, actor or ''))
        _log(activity, c, 'theme_uploaded', t, new=m['version'], period=period_text(m['period'])[:10],
             details={'periode': period_text(m['period']), 'automatisk': auto, 'pladser': places})
    return {'ok': True, 'key': k, 'name': m['name'], 'version': m['version'], 'replaced': cur['version'] if cur else '',
            'auto': auto, 'warning': warning, 'rev': rev(c)}


def save_settings(c, activity, data, actor, d):
    """"Gem" i tabellen Temaer: periode, Automatisk og pladser for et eller flere temaer – alt eller intet.
    Overlappende perioder for temaer med Automatisk afvises (ValueError med `field`), og intet gemmes."""
    if not isinstance(data, dict) or not isinstance(data.get('themes'), list) or len(data['themes']) > 100:
        raise ValueError('Ugyldig forespørgsel')
    if str(data.get('rev', '')) != rev(c):
        raise Conflict('Temaerne er ændret, siden siden blev hentet. Hent siden igen. Intet er gemt.')
    ts = themes(c)
    plan, seen = {}, set()
    for x in data['themes']:
        if not isinstance(x, dict):
            raise ValueError('Ugyldig forespørgsel')
        k = theme_key(x.get('key') or x.get('name'))
        t = ts.get(k)
        if not t or k in seen:
            raise ValueError('Temaet findes ikke: ' + str(x.get('key') or x.get('name') or '')[:40])
        seen.add(k)
        s = settings(c, t)
        new = dict(s)
        if 'period' in x:
            try:
                new['period'] = norm_period(x['period'])
            except ValueError as e:
                raise PeriodError(f"{t['name']}: {e} Intet er gemt.", key=k)
        if 'auto' in x:
            if not isinstance(x['auto'], bool):
                raise ValueError('Ugyldigt valg for Automatisk')
            new['auto'] = x['auto']
        if new['auto'] and not new['period']:
            raise PeriodError(f"{t['name']}: vælg en periode, før Automatisk kan slås til. Intet er gemt.", key=k)
        if 'places' in x:
            avail = places_in(t['manifest'], t['image_keys'])
            if not isinstance(x['places'], list) or any(p not in avail for p in x['places']):
                raise ValueError(f"{t['name']}: ukendt plads – temaet har kun billeder til {', '.join(PLACES[p] for p in avail)}.")
            new['places'] = [p for p in PLACES if p in x['places']]
            new['places_default'] = False
        plan[k] = (t, s, new)
    final = {k: settings(c, t) for k, t in ts.items()}
    for k, (t, s, new) in plan.items():
        final[k] = new
    autos = sorted((k for k, s in final.items() if s['auto'] and s['period']), key=lambda k: ts[k]['name'].casefold())
    for i, a in enumerate(autos):
        for b in autos[i + 1:]:
            day = overlap(final[a]['period'], final[b]['period'], d)
            if day:
                raise PeriodError(f"Perioderne for {ts[a]['name']} og {ts[b]['name']} overlapper ({dm(day)}). Ret datoerne, før du gemmer. "
                                  'Intet er gemt.', key=b if b in plan else a, other=a if b in plan else b)
    now, changed = _now(), []
    for k, (t, s, new) in plan.items():
        diff_p = new['period'] != s['period']
        diff_a = new['auto'] != s['auto']
        diff_pl = new['places'] != s['places'] or new.get('places_default') != s.get('places_default')
        if not (diff_p or diff_a or diff_pl):
            continue
        c.execute('INSERT INTO theme_settings(key,period,auto,places,stopped,at,by) VALUES(?,?,?,?,?,?,?)',
                  (k, _period_store(new['period']), int(new['auto']), '' if new.get('places_default') else json.dumps(new['places']),
                   s['stopped'], now, actor or ''))
        if diff_p:
            _log(activity, c, 'theme_period', t, field='periode', old=period_text(s['period']), new=period_text(new['period']))
        if diff_a:
            _log(activity, c, 'theme_auto', t, field='automatisk', old='til' if s['auto'] else 'fra', new='til' if new['auto'] else 'fra',
                 details={'periode': period_text(new['period'])})
        if diff_pl and new['places'] != s['places']:
            _log(activity, c, 'theme_places', t, field='pladser', old=', '.join(PLACES[p] for p in s['places']),
                 new=', '.join(PLACES[p] for p in new['places']), details={'pladser': new['places']})
        if diff_p or diff_a or diff_pl:
            changed.append(k)
    return dict(overview(c, d, True), ok=True, changed=changed)


class PeriodError(ValueError):
    """En periode, der ikke kan gemmes (svar 400 med feltet, så siden kan markere det med rød kant)."""

    def __init__(self, msg, key='', other=''):
        super().__init__(msg)
        self.key, self.other = key, other


def stop(c, activity, data, actor, d):
    """"Stop <tema> nu": kun det aktive tema og kun den igangværende periode (gemmes som periodens startdato)."""
    if str((data or {}).get('rev', '')) != rev(c):
        raise Conflict('Temaerne er ændret, siden siden blev hentet. Hent siden igen. Intet er gemt.')
    k = theme_key((data or {}).get('key') or (data or {}).get('name'))
    rows, a = _state(c, d)
    if not a or a['t']['key'] != k:
        raise Conflict('Temaet er ikke aktivt lige nu. Intet er gemt.')
    t, s = a['t'], a['s']
    c.execute('INSERT INTO theme_settings(key,period,auto,places,stopped,at,by) VALUES(?,?,?,?,?,?,?)',
              (k, _period_store(s['period']), int(s['auto']), '' if s['places_default'] else json.dumps(s['places']),
               a['occ'][0].isoformat(), _now(), actor or ''))
    _log(activity, c, 'theme_stopped', t, period=a['occ'][0].isoformat(),
         details={'periode': f"{dm(a['occ'][0])} – {dm(a['occ'][1])}"})
    return dict(overview(c, d, True), ok=True)


def remove(c, activity, data, actor, d):
    """"Fjern": markér temaets uploadede pakker fjernet med tid og person (intet slettes). Medfølgende temaer kan ikke
    fjernes – fjernes en uploadet nyere version af et medfølgende tema, gælder det medfølgende igen. Et aktivt tema
    skal stoppes først."""
    if str((data or {}).get('rev', '')) != rev(c):
        raise Conflict('Temaerne er ændret, siden siden blev hentet. Hent siden igen. Intet er gemt.')
    k = theme_key((data or {}).get('key') or (data or {}).get('name'))
    rows, a = _state(c, d)
    r = next((x for x in rows if x['t']['key'] == k), None)
    if not r:
        raise ValueError('Temaet findes ikke.')
    if r['t']['bundled']:
        raise ValueError('Temaer, der følger med programmet, kan ikke fjernes.')
    if r['active']:
        raise Conflict(f"{r['t']['name']} er aktivt lige nu. Stop temaet, før det fjernes. Intet er gemt.")
    now = _now()
    n = c.execute('UPDATE theme_packages SET removed_at=?, removed_by=? WHERE key=? AND removed_at IS NULL', (now, actor or '', k)).rowcount
    _log(activity, c, 'theme_removed', r['t'], old=r['t']['version'],
         details={'pakker': n, 'medfølgende igen': r['t'].get('bundled_version', '')})
    return dict(overview(c, d, True), ok=True)
