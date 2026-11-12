"""#275 (v1.60.0, del 1 · PR A): sæsontemaer på serveren – uden server.

Kontrollerer temaer.py med opdigtede pakker (tests/temaer_275_data.py):
1) påske (T6: 2026 29-03 – 06-04 · 2027 21-03 – 29-03 · 2028 09-04 – 17-04), perioder (dag-måned, over nytår, 29-02 afvist),
   forekomster og overlap (også påske i de næste 10 år);
2) pakkekontrollen (T2–T4): gyldig pakke, ikke zip, for stor, for mange filer, mapper, ukendte filer, ingen beskrivelse,
   ødelagt/ukendt beskrivelse, endelse ≠ indhold, zip-bombe (også når zip-filen lyver om størrelsen), PNG-mål og
   animation, SVG-hvidlisten (script, foreignObject, tekst, style, billeder, links, on…, eksterne henvisninger, data:,
   DOCTYPE/ENTITY, behandlingsinstruktioner, fremmede navnerum), mål og viewBox, tekster og pladsholdere, båndets farve
   og kontrast, laveste programversion, grå linje for PNG; WebP afvises (ejerens beslutning 12-11-2026);
3) lagring (T1): Gem tema med token, forældet kontrol (409), samme/lavere version afvist, Erstat, medfølgende tema med
   samme kontrol og uploadet nyere version vinder, Fjern (markering, medfølgende igen, aktivt tema kan ikke fjernes),
   triggere mod sletning/ændring, intet gemt ved fejl;
4) indstillinger: overlap afvist (intet gemt), Automatisk kræver periode, pladser, aktivt tema efter dato (over nytår,
   påske), Stop kun den igangværende periode (næste år igen), status og "Lige nu";
5) aktivitetsloggen (T10) uden filer/billeder, {fornavn} (T5), nedtælling og "Vis sæsonpynt" pr. profil (T8).
Kun opdigtede data. Kør fra repo-roden: python tests/temaer_275_test.py"""
import datetime
import io
import json
import os
import shutil
import sqlite3
import sys
import tempfile
import zipfile
from pathlib import Path

sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('tests'))
import activity   # noqa: E402
import temaer as T   # noqa: E402
import temaer_275_data as D   # noqa: E402

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
def keys(probs): return {k for k, _ in probs}
def has(probs, key, word=''): return any(k == key and word in t for k, t in probs)
dd = datetime.date
T.APP_VERSION = '1.60.0'
TMP = Path(tempfile.mkdtemp(prefix='temaer275_'))
T.BUNDLED_DIR = TMP / 'medfoelger'   # ingen medfølgende temaer, før testen lægger et


print('1) Påske, perioder og overlap')
check(T.easter_period(2026) == (dd(2026, 3, 29), dd(2026, 4, 6)), 'Påske 2026: 29-03 – 06-04')
check(T.easter_period(2027) == (dd(2027, 3, 21), dd(2027, 3, 29)), 'Påske 2027: 21-03 – 29-03')
check(T.easter_period(2028) == (dd(2028, 4, 9), dd(2028, 4, 17)), 'Påske 2028: 09-04 – 17-04')
check(T.easter(2024) == dd(2024, 3, 31) and T.easter(2038) == dd(2038, 4, 25), 'Påskeformlen: 2024 og 2038')
for bad in ('29-2', '29-02', '31-11', '1/12', 'x', ''):
    try:
        T.parse_daymonth(bad); check(False, f'{bad!r} skulle afvises')
    except ValueError as e:
        check(True, f'{bad!r} afvises: {e}')
check(T.norm_period({'fra': '1-12', 'til': '26-12'}) == {'from': '01-12', 'to': '26-12'}, 'Periode i fast form (01-12 – 26-12)')
check(T.norm_period('Påske') == 'påske' and T.norm_period(None) is None, '"påske" og ingen periode')
ny = T.norm_period({'from': '27-12', 'to': '2-1'})
check(T.current_occurrence(ny, dd(2026, 12, 27)) == (dd(2026, 12, 27), dd(2027, 1, 2)), 'Over nytår: 27-12 hører til perioden, der slutter 02-01 året efter')
check(T.current_occurrence(ny, dd(2027, 1, 2)) == (dd(2026, 12, 27), dd(2027, 1, 2)), 'Over nytår: 02-01 er sidste dag')
check(T.current_occurrence(ny, dd(2027, 1, 3)) is None and T.current_occurrence(ny, dd(2026, 12, 26)) is None, 'Over nytår: 26-12 og 03-01 er uden for')
check(T.next_occurrence(ny, dd(2027, 1, 1))[0] == dd(2027, 12, 27), 'Næste forekomst efter den igangværende')
jul = T.norm_period({'from': '1-12', 'to': '26-12'})
check(T.overlap(jul, ny, dd(2026, 11, 12)) is None, 'Jul 01-12 – 26-12 og Nytår 27-12 – 02-01 overlapper ikke')
check(T.overlap(jul, T.norm_period({'from': '26-12', 'to': '2-1'}), dd(2026, 11, 12)) == dd(2026, 12, 26), 'Jul og 26-12 – 02-01 overlapper (26-12)')
# 01-04 – 05-04 rammer ikke påsken 2027 eller 2028, men påsken 2029 (25-03 – 02-04) – den første fælles dag fra i dag vises
check(T.overlap(T.norm_period({'from': '1-4', 'to': '5-4'}), 'påske', dd(2026, 11, 12)) == dd(2029, 4, 1), 'Overlap med påske findes i de kommende år (2029)')
check(T.overlap(T.norm_period({'from': '20-4', 'to': '22-4'}), 'påske', dd(2026, 11, 12)) == dd(2030, 4, 20), '20-04 – 22-04 overlapper påsken 2030 (14-04 – 22-04)')
check(T.overlap(T.norm_period({'from': '1-5', 'to': '3-5'}), 'påske', dd(2026, 11, 12)) is None, '01-05 – 03-05 overlapper aldrig påske')

print('2) Pakkekontrollen')
pkg, p = T.check_package(D.pack())
check(p == [] and len(pkg['images']) == 6 and pkg['manifest']['name'] == 'Testjul', f'Gyldig pakke med alle seks billeder ({p})')
check(T.places_in(pkg['manifest'], list(pkg['images'])) == list(T.PLACES), 'Alle seks pladser (også sne)')
_, p = T.check_package(b'ikke en zip')
check(has(p, 'pakke', 'ikke en .zip'), 'Ikke en zip-fil afvises')
_, p = T.check_package(b'')
check(has(p, 'pakke', 'tom'), 'Tom fil afvises')
_, p = T.check_package(b'x' * (T.MAX_ZIP + 1))
check(has(p, 'pakke', 'højst 5 MB'), 'Over 5 MB afvises')
_, p = T.check_package(D.pack(files={**D.FULL, **{f'x{i}.svg': D.svg(1, 1) for i in range(5)}}))
check(has(p, 'pakke', 'højst 10'), 'Over 10 filer afvises')
_, p = T.check_package(D.pack(files={**D.FULL, 'mappe/figur.svg': D.svg(70, 62)}))
check(has(p, 'kode', 'mapper'), 'Mapper afvises med filnavnet')
_, p = T.check_package(D.pack(files={**D.FULL, 'start.js': b'alert(1)'}))
check(has(p, 'kode', 'start.js'), 'Ukendt fil (programkode) afvises med filnavnet')
_, p = T.check_package(D.pack(files={**D.FULL, 'Inter.woff2': b'wOF2'}))
check(has(p, 'kode', 'Inter.woff2'), 'Skrifttype afvises med filnavnet')
_, p = T.check_package(D.pack(m=False))
check(has(p, 'pakke', 'mangler beskrivelsen'), 'Pakke uden tema.json afvises')
_, p = T.check_package(D.pack(files={**D.FULL, 'tema.json': b'{ikke json'}))
check(has(p, 'pakke', 'kan ikke læses'), 'Ødelagt tema.json afvises')
_, p = T.check_package(D.pack(m=dict(D.manifest(), farve='lilla')))
check(has(p, 'pakke', 'ukendte felter'), 'Ukendt felt i beskrivelsen afvises')
_, p = T.check_package(D.pack(files={'figur.svg': D.png(70, 62)}))
check(has(p, 'kode', 'ikke et SVG'), 'PNG-indhold med endelsen .svg afvises (filtypen afgøres af indholdet)')
_, p = T.check_package(D.pack(files={'figur.png': b'<svg xmlns="http://www.w3.org/2000/svg"/>'}))
check(has(p, 'kode', 'ikke et PNG'), 'SVG-indhold med endelsen .png afvises')
_, p = T.check_package(D.pack(files={}))
check(has(p, 'pakke', 'mindst ét billede'), 'Pakke uden billeder afvises')
# zip-bombe: meget lille .zip, men over 1 MB udpakket
big = D.svg(70, 62, '<rect width="1" height="1"/>' * 60000)
_, p = T.check_package(D.pack(files={'figur.svg': big}))
check(has(p, 'pakke', 'udpakket'), f'Billede over 1 MB udpakket afvises ({len(big)} bytes)')
# zip-filen lyver: oplyser 100 bytes, men indeholder over 1 MB
raw = D.pack(files={'figur.svg': big})
true_size = len(big).to_bytes(4, 'little')
lying = raw.replace(true_size, (100).to_bytes(4, 'little'))
check(lying != raw, 'Testpakke med forkert oplyst størrelse er lavet')
try:
    _, p = T.check_package(lying)
    check(bool(p) and 'figur' not in str(T.check_package(lying)[0]['images']), f'En zip-fil, der lyver om størrelsen, afvises uden fejl ({p[:1]})')
except Exception as e:
    check(False, f'En zip-fil, der lyver om størrelsen, gav en undtagelse: {e!r}')
# PNG
_, p = T.check_package(D.pack(files={'hue.png': D.png(60, 44)}))
check(p == [], 'PNG 60 × 44 (2 × 30 × 22) godkendes')
pk, p = T.check_package(D.pack(files={'hue.png': D.png(31, 30)}))
check(has(p, 'maal'), 'PNG med forkert forhold afvises (mål)')
_, p = T.check_package(D.pack(files={'hue.png': D.png(15, 11)}))
check(has(p, 'maal', 'px'), 'PNG mindre end målet afvises')
_, p = T.check_package(D.pack(files={'hue.png': D.png(30, 22, animated=True)}))
check(has(p, 'kode', 'animeret'), 'Animeret PNG afvises (ingen bevægelse)')
# Ejerens beslutning 12-11-2026 (review AFL-309-4): kun SVG og PNG – WebP kan ikke kontrolleres helt og afvises med besked,
# også en helt gyldig WebP-fil og reviewerens to falske WebP-filer (VP8 uden billeddata, falsk VP8L med korrekt længde)
vp8_head = b'\x10\x00\x00\x9d\x01\x2a' + (30).to_bytes(2, 'little') + (22).to_bytes(2, 'little')
vp8_only = b'RIFF' + (4 + 8 + len(vp8_head)).to_bytes(4, 'little') + b'WEBPVP8 ' + len(vp8_head).to_bytes(4, 'little') + vp8_head
fake_l = D.webp_vp8l(60, 44)
fake_l = fake_l[:4] + (len(fake_l) + 1 - 8).to_bytes(4, 'little') + fake_l[8:] + b'\x00'
for nm, data in (('gyldig tabsfri', D.WEBP_LOSSLESS_60x44), ('gyldig tabsgivende', D.WEBP_LOSSY_60x44), ('animeret', D.WEBP_ANIM_60x44),
                 ('VP8 med kun hoved (reviewerens eksempel 1)', vp8_only), ('falsk VP8L med korrekt længde (reviewerens eksempel 2)', fake_l)):
    pk_w, p = T.check_package(D.pack(files={'hue.webp': data}))
    check(has(p, 'pakke', 'Gem billedet som PNG eller SVG') and 'hat' not in pk_w['images'], f'WebP ({nm}) afvises med besked om PNG eller SVG')
import struct, zlib   # noqa: E402
ihdr = struct.pack('>IIBBBBB', 30, 22, 8, 6, 0, 0, 0)
good_idat = zlib.compress(b''.join(b'\x00' + b'\x00' * 120 for _ in range(22)))
for nm, data in (('afkortet efter IHDR (33 bytes)', D.png(30, 22)[:33]), ('afkortet midt i billeddata', D.png(30, 22)[:-20]),
                 ('uden IEND', D.png_chunks([(b'IHDR', ihdr), (b'IDAT', good_idat)])),
                 ('uden billeddata', D.png_chunks([(b'IHDR', ihdr), (b'IEND', b'')])),
                 ('med forkert kontrolsum', D.png(30, 22)[:-5] + b'\x00\x00\x00\x00\x00'),
                 ('med data efter IEND', D.png(30, 22) + b'x'),
                 ('billeddata passer ikke til målene', D.png_chunks([(b'IHDR', ihdr), (b'IDAT', zlib.compress(b'\x00' * 10)), (b'IEND', b'')])),
                 ('ødelagte billeddata', D.png_chunks([(b'IHDR', ihdr), (b'IDAT', b'ikke zlib'), (b'IEND', b'')])),
                 ('palet uden PLTE', D.png_chunks([(b'IHDR', struct.pack('>IIBBBBB', 30, 22, 8, 3, 0, 0, 0)),
                                                    (b'IDAT', zlib.compress(b''.join(b'\x00' + b'\x00' * 30 for _ in range(22)))), (b'IEND', b'')])),
                 ('ugyldig farvetype', D.png_chunks([(b'IHDR', struct.pack('>IIBBBBB', 30, 22, 8, 5, 0, 0, 0)), (b'IDAT', good_idat), (b'IEND', b'')]))):
    _, p = T.check_package(D.pack(files={'hue.png': data}))
    check(has(p, 'pakke', 'PNG'), f'PNG {nm} afvises ({p[:1]})')
# Review AFL-309-4: hver række skal have en gyldig filtertype (0–4) – også ved interlace (de syv delbilleder)
bad_filter = D.png_chunks([(b'IHDR', ihdr), (b'IDAT', zlib.compress((b'\x05' + b'\x00' * 120) * 22)), (b'IEND', b'')])
_, p = T.check_package(D.pack(files={'hue.png': bad_filter}))
check(has(p, 'pakke', 'filtertype'), f'PNG med filterbyte 5 på hver række afvises (reviewerens eksempel 3) ({p[:1]})')
one_bad = (b'\x00' + b'\x00' * 120) * 21 + b'\x07' + b'\x00' * 120
_, p = T.check_package(D.pack(files={'hue.png': D.png_chunks([(b'IHDR', ihdr), (b'IDAT', zlib.compress(one_bad)), (b'IEND', b'')])}))
check(has(p, 'pakke', 'filtertype'), 'PNG med ugyldig filtertype kun på sidste række afvises')
ihdr_i = struct.pack('>IIBBBBB', 30, 22, 8, 6, 0, 0, 1)
def interlaced(first_byte_of_last_row=0):
    rows = T._png_rows(30, 22, 6, 8, 1)
    parts = [bytes([f]) + b'\x00' * (size - 1) for n, size in rows for f in [0] * n]
    parts[-1] = bytes([first_byte_of_last_row]) + parts[-1][1:]
    return D.png_chunks([(b'IHDR', ihdr_i), (b'IDAT', zlib.compress(b''.join(parts))), (b'IEND', b'')])
_, p = T.check_package(D.pack(files={'hue.png': interlaced()}))
check(p == [], f'Interlaced PNG med gyldige filtre godkendes ({p})')
_, p = T.check_package(D.pack(files={'hue.png': interlaced(9)}))
check(has(p, 'pakke', 'filtertype'), 'Interlaced PNG med ugyldig filtertype i det sidste delbillede afvises')
for nm, chunks in (('palet med 0 farver', [(b'PLTE', b'')]), ('palet med 257 farver', [(b'PLTE', b'\x00' * 771)]),
                   ('palet, der ikke går op i 3', [(b'PLTE', b'\x00' * 4)]), ('to paletter', [(b'PLTE', b'\x00' * 3), (b'PLTE', b'\x00' * 3)])):
    data = D.png_chunks([(b'IHDR', struct.pack('>IIBBBBB', 30, 22, 8, 3, 0, 0, 0))] + chunks +
                        [(b'IDAT', zlib.compress(b''.join(b'\x00' + b'\x00' * 30 for _ in range(22)))), (b'IEND', b'')])
    _, p = T.check_package(D.pack(files={'hue.png': data}))
    check(has(p, 'pakke', 'PNG'), f'PNG med {nm} afvises')
# Review AFL-309-6: ekstra PNG-blokke med rigtig kontrolsum, men ugyldigt indhold eller ukendt type, afvises
ihdr2 = struct.pack('>IIBBBBB', 30, 22, 8, 2, 0, 0, 0)
idat2 = zlib.compress((b'\x00' + bytes(90)) * 22)
ihdr3 = struct.pack('>IIBBBBB', 30, 22, 8, 3, 0, 0, 0)
idat3 = zlib.compress((b'\x00' + bytes(30)) * 22)
pal3 = (b'PLTE', b'\x33\xa1\x33\xff\xff\xff')
def png2(*extra, before=True, ih=ihdr2, idat=idat2, pre=()):
    return D.png_chunks([(b'IHDR', ih), *pre, *(extra if before else ()), (b'IDAT', idat), *(() if before else extra), (b'IEND', b'')])
for nm, data, word in (
        ('1-byte tRNS (reviewerens eksempel)', png2((b'tRNS', b'x')), 'tRNS'),
        ('1-byte gAMA (reviewerens eksempel)', png2((b'gAMA', b'x')), 'gAMA'),
        ('gAMA = 0', png2((b'gAMA', bytes(4))), 'gAMA'),
        ('sRGB med værdi 7', png2((b'sRGB', b'\x07')), 'sRGB'),
        ('cHRM med 31 bytes', png2((b'cHRM', bytes(31))), 'cHRM'),
        ('pHYs med ukendt enhed', png2((b'pHYs', bytes(8) + b'\x05')), 'pHYs'),
        ('pHYs efter billeddata', png2((b'pHYs', bytes(9)), before=False), 'pHYs'),
        ('gAMA efter billeddata', png2((b'gAMA', b'\x00\x00\xb1\x8f'), before=False), 'gAMA'),
        ('tRNS med værdi over bitdybden (16-bit værdi i 8-bit billede)', png2((b'tRNS', b'\x01\x00' + bytes(4))), 'tRNS'),
        ('tRNS i billede med gennemsigtighed (RGBA)', png2((b'tRNS', bytes(6)), ih=ihdr, idat=good_idat), 'tRNS'),
        ('tRNS længere end paletten', png2((b'tRNS', b'\x00\x00\x00'), ih=ihdr3, idat=idat3, pre=(pal3,)), 'tRNS'),
        ('tRNS før paletten', D.png_chunks([(b'IHDR', ihdr3), (b'tRNS', b'\x00'), pal3, (b'IDAT', idat3), (b'IEND', b'')]), 'tRNS'),
        ('bKGD med indeks uden for paletten', png2((b'bKGD', b'\x05'), ih=ihdr3, idat=idat3, pre=(pal3,)), 'bKGD'),
        ('tIME med måned 13', png2((b'tIME', b'\x07\xea\x0d\x01\x00\x00\x00')), 'tIME'),
        ('tEXt uden nøgleord', png2((b'tEXt', b'\x00tekst')), 'tEXt'),
        ('tEXt med styretegn', png2((b'tEXt', b'Comment\x00a\x01b')), 'tEXt'),
        ('to gAMA-blokke', png2((b'gAMA', b'\x00\x00\xb1\x8f'), (b'gAMA', b'\x00\x00\xb1\x8f')), 'gAMA'),
        ('farveprofil (iCCP)', png2((b'iCCP', b'sRGB\x00\x00' + zlib.compress(b'x'))), 'iCCP'),
        ('komprimeret tekst (zTXt)', png2((b'zTXt', b'Comment\x00\x00' + zlib.compress(b'x'))), 'zTXt'),
        ('ukendt privat blok', png2((b'vpAg', bytes(9))), 'vpAg'),
        ('IEND med indhold', D.png_chunks([(b'IHDR', ihdr2), (b'IDAT', idat2), (b'IEND', b'x')]), 'slutblok')):
    pk_x, p = T.check_package(D.pack(files={'hue.png': data}))
    check(has(p, 'pakke', word) and 'hat' not in pk_x['images'], f'PNG med {nm} afvises ({p[:1]})')
for nm, extra, kw in (('gAMA, sRGB, cHRM, pHYs, tIME og tEXt', [(b'gAMA', b'\x00\x00\xb1\x8f'), (b'sRGB', b'\x00'), (b'cHRM', bytes(32)),
                                                               (b'pHYs', b'\x00\x00\x0b\x13\x00\x00\x0b\x13\x01'), (b'tIME', b'\x07\xea\x0b\x0c\x0c\x00\x00'),
                                                               (b'tEXt', b'Software\x00Opdigtet 1.0'), (b'tEXt', b'Title\x00Hue')], {}),
                      ('tRNS og bKGD i RGB', [(b'tRNS', b'\x00\x33\x00\xa1\x00\x33'), (b'bKGD', bytes(6))], {}),
                      ('tRNS og bKGD i palet', [(b'tRNS', b'\x00\xff'), (b'bKGD', b'\x01')], {'ih': ihdr3, 'idat': idat3, 'pre': (pal3,)})):
    _, p = T.check_package(D.pack(files={'hue.png': png2(*extra, **kw)}))
    check(p == [], f'PNG med gyldige ekstra blokke ({nm}) godkendes ({p[:1]})')
_, p = T.check_package(D.pack(files={'hue.png': png2((b'tEXt', b'Software\x00x'), (b'tIME', b'\x07\xea\x0b\x0c\x0c\x00\x00'), before=False)}))
check(p == [], 'tEXt og tIME efter billeddataene godkendes (tilladt placering)')
_, p = T.check_package(D.pack(files={'hue.png': D.png_chunks([(b'IHDR', ihdr), (b'IDAT', good_idat[:20]), (b'IDAT', good_idat[20:]), (b'IEND', b'')])}))
check(p == [], 'PNG med billeddata delt i flere IDAT-blokke godkendes')
pal = D.png_chunks([(b'IHDR', struct.pack('>IIBBBBB', 30, 22, 8, 3, 0, 0, 0)), (b'PLTE', b'\x33\xa1\x33'),
                    (b'IDAT', zlib.compress(b''.join(b'\x00' + b'\x00' * 30 for _ in range(22)))), (b'IEND', b'')])
_, p = T.check_package(D.pack(files={'hue.png': pal}))
check(p == [], 'PNG med palet godkendes')
try:   # uafhængig kontrol: alt, der godkendes, kan også afkodes af et billedbibliotek (kun hvis Pillow findes)
    from PIL import Image
    for data in (D.png(30, 22), D.png(60, 44), pal, interlaced()):
        Image.open(io.BytesIO(data)).load()
    check(True, 'De godkendte PNG-testbilleder kan afkodes med Pillow')
    # Egenskabstest (review AFL-309-4): hver godkendt variant af en ødelagt PNG skal også kunne afkodes uafhængigt.
    # 600 faste tilfældige ændringer (afkortning, byte-ombytning, ny filterbyte) af et gyldigt billede; intet godkendt
    # billede må være uvisbart.
    import random
    rnd = random.Random(275)
    base = D.png(30, 22)
    raw_rows = b''.join(bytes([rnd.randrange(5)]) + bytes(rnd.randrange(256) for _ in range(120)) for _ in range(22))
    variants, accepted, unreadable = [base, D.png_chunks([(b'IHDR', ihdr), (b'IDAT', zlib.compress(raw_rows)), (b'IEND', b'')])], 0, []
    for i in range(600):
        src = bytearray(rnd.choice(variants))
        kind = i % 4
        if kind == 0:
            src = src[:rnd.randrange(8, len(src))]
        elif kind == 1:
            src[rnd.randrange(len(src))] = rnd.randrange(256)
        else:   # samme ramme og kontrolsum: en ny filterbyte (0–7) eller nye pixelbytes i tilfældige rækker
            rows = bytearray(raw_rows)
            for _ in range(rnd.randrange(1, 4)):
                r = rnd.randrange(22) * 121
                if kind == 2:
                    rows[r] = rnd.randrange(8)
                else:
                    rows[r + 1 + rnd.randrange(120)] = rnd.randrange(256)
            src = bytearray(D.png_chunks([(b'IHDR', ihdr), (b'IDAT', zlib.compress(bytes(rows))), (b'IEND', b'')]))
        if T._png_info(bytes(src), 'x')[2]:
            continue
        accepted += 1
        try:
            Image.open(io.BytesIO(bytes(src))).load()
        except Exception as e:   # noqa: BLE001
            unreadable.append(str(e)[:60])
    check(not unreadable, f'Egenskabstest: {accepted} godkendte varianter kan alle afkodes med Pillow ({unreadable[:2]})')
    # Review AFL-309-6: PNG'er gemt af et rigtigt billedprogram (Pillow) med almindelige ekstra oplysninger godkendes
    from PIL import PngImagePlugin
    def pil_png(mode, **kw):
        im = Image.new(mode, (30, 22), 1 if mode in ('P', 'L', '1') else (51, 161, 51, 255)[:len(mode)])
        if mode == 'P':
            im.putpalette([51, 161, 51, 255, 255, 255, 0, 0, 0])
        b = io.BytesIO(); im.save(b, 'PNG', **kw); return b.getvalue()
    info = PngImagePlugin.PngInfo(); info.add_text('Software', 'Opdigtet tegneprogram 1.0')
    for nm, data in (('RGBA med tekst og dpi', pil_png('RGBA', pnginfo=info, dpi=(144, 144))),
                     ('palet med gennemsigtighed', pil_png('P', transparency=1)),
                     ('RGB med gennemsigtig farve', pil_png('RGB', transparency=(51, 161, 51))),
                     ('gråtone med gennemsigtighed', pil_png('L', transparency=1)),
                     ('sort/hvid', pil_png('1')), ('interlace', pil_png('RGBA', optimize=False))):
        _, p = T.check_package(D.pack(files={'hue.png': data}))
        check(p == [], f'PNG gemt af et billedprogram ({nm}) godkendes ({p[:1]})')
    # Egenskabstest for ekstra blokke: tilfældige hvidlistede og ukendte blokke (rigtig kontrolsum, tilfældig længde og
    # indhold, tilfældig placering). Hvert godkendt billede skal kunne afkodes med Pillow.
    kinds = [b'gAMA', b'sRGB', b'cHRM', b'tRNS', b'bKGD', b'pHYs', b'tIME', b'tEXt', b'iCCP', b'zTXt', b'iTXt', b'sBIT', b'vpAg', b'eXIf']
    good_lens = {b'gAMA': 4, b'sRGB': 1, b'cHRM': 32, b'tRNS': 6, b'bKGD': 6, b'pHYs': 9, b'tIME': 7}
    valid = {b'gAMA': lambda: rnd.randrange(1, 2 ** 32).to_bytes(4, 'big'), b'sRGB': lambda: bytes([rnd.randrange(4)]),
             b'cHRM': lambda: bytes(rnd.randrange(256) for _ in range(32)), b'tRNS': lambda: bytes(rnd.choice((0, 0, 7)) for _ in range(6)),
             b'bKGD': lambda: bytes(rnd.choice((0, 0, 9)) for _ in range(6)),
             b'pHYs': lambda: bytes(rnd.randrange(256) for _ in range(8)) + bytes([rnd.randrange(2)]),
             b'tIME': lambda: struct.pack('>HBBBBB', rnd.randrange(65536), rnd.randrange(1, 13), rnd.randrange(1, 32), rnd.randrange(24),
                                          rnd.randrange(60), rnd.randrange(61))}
    ihdr_rgb = struct.pack('>IIBBBBB', 30, 22, 8, 2, 0, 0, 0)
    idat_rgb = zlib.compress((b'\x00' + bytes(90)) * 22)
    acc2, bad2 = 0, []
    for i in range(800):
        extra = []
        for _ in range(rnd.randrange(1, 4)):
            k = rnd.choice(kinds)
            if k == b'tEXt':
                body = rnd.choice([b'Software\x00Opdigtet', b'', b'Title', b' x\x00y', b'Comment\x00a\x01b', bytes(rnd.randrange(256) for _ in range(rnd.randrange(12)))])
            elif k in valid and rnd.random() < 0.5:
                body = valid[k]()
            else:
                ln = good_lens.get(k, 4) if rnd.random() < 0.6 else rnd.randrange(0, 12)
                body = bytes(rnd.randrange(256) if rnd.random() < 0.5 else rnd.choice((0, 1)) for _ in range(ln))
            extra.append((k, body))
        where = rnd.randrange(3)   # før IDAT, efter IDAT eller blandet
        chunks = [(b'IHDR', ihdr_rgb)] + (extra if where != 1 else []) + [(b'IDAT', idat_rgb)] + (extra if where == 1 else []) + [(b'IEND', b'')]
        data = D.png_chunks(chunks)
        if T._png_info(data, 'x')[2]:
            continue
        acc2 += 1
        try:
            Image.open(io.BytesIO(data)).load()
        except Exception as e:   # noqa: BLE001
            bad2.append(f'{[k for k, _ in extra]}: {str(e)[:50]}')
    check(acc2 > 50 and not bad2, f'Egenskabstest for ekstra blokke: {acc2} godkendte billeder kan alle afkodes med Pillow ({bad2[:2]})')
except ImportError:
    print('  (Pillow findes ikke – den uafhængige afkodning springes over)')
pk, p = T.check_package(D.pack(files={'hue.png': D.png(30, 22)}))
check(pk['raster'] == ['hue.png'], 'PNG registreres til den grå linje om tekst i billeder (T4)')
# SVG-hvidlisten (T3)
def svgprob(body='', extra='', raw=None):
    return T.check_package(D.pack(files={'figur.svg': raw if raw is not None else D.svg(70, 62, body or '<path d="M0 0h1"/>', extra)}))[1]
check(has(svgprob('<script>alert(1)</script>'), 'kode', 'script'), 'SVG med <script> afvises')
check(has(svgprob('<foreignObject><div/></foreignObject>'), 'kode', 'foreignObject'), 'SVG med <foreignObject> afvises')
check(has(svgprob('<text>Hej</text>'), 'tekst'), 'SVG med <text> afvises (Ingen tekst i billederne)')
check(has(svgprob('<g><tspan>x</tspan></g>'), 'tekst'), 'SVG med <tspan> afvises')
check(has(svgprob('<style>rect{fill:red}</style>'), 'kode', 'style'), 'SVG med <style>-element afvises')
check(has(svgprob('<image href="#a"/>'), 'kode', 'image'), 'SVG med <image> afvises')
check(has(svgprob('<a href="https://example.com"><rect width="1" height="1"/></a>'), 'net'), 'SVG med link til internettet afvises (net)')
check(has(svgprob(extra=' onload="alert(1)"'), 'kode', 'onload'), 'SVG med onload afvises')
check(has(svgprob('<rect width="1" height="1" onclick="x()"/>'), 'kode', 'onclick'), 'Element med onclick afvises')
check(has(svgprob(f'<use href="https://example.com/a.svg#x"/>'), 'net'), '<use> med ekstern henvisning afvises')
check(svgprob('<defs><g id="a"><rect width="1" height="1"/></g></defs><use href="#a"/>') == [], '<use href="#a"> inde i filen godkendes')
check(svgprob('<defs><linearGradient id="g"><stop offset="0" stop-color="#fff"/></linearGradient></defs><rect width="1" height="1" fill="url(#g)"/>') == [],
      'Gradient med url(#g) godkendes')
check(has(svgprob('<rect width="1" height="1" fill="url(https://example.com/x)"/>'), 'net'), 'url(https://…) afvises')
check(has(svgprob('<rect width="1" height="1" style="fill:url(data:image/png;base64,AA)"/>'), 'net'), 'data: i style afvises')
check(has(svgprob('<rect width="1" height="1" style="behavior:x"/>'), 'kode', 'style-egenskaben'), 'Ukendt style-egenskab afvises')
# Review AFL-309-2: url( uden slutparentes læses af CSS som en adresse – afvises, både i style og i præsentationsattributter
for val in ('url(//example.com/a.svg#x', 'url(a.svg#x', "url('//example.com/a.svg#x'", 'url("a.svg#x"', 'url(#g', 'url(#g) url(x.svg',
            'url( //example.com/x )', 'URL(a.svg)'):
    q = "'" if '"' in val else '"'   # XML-attributten skal stå i det citationstegn, værdien ikke bruger
    check(has(svgprob(f'<rect width="1" height="1" style={q}fill:{val}{q}/>'), 'net'), f'style="fill:{val}" afvises (net)')
    check(has(svgprob(f'<rect width="1" height="1" fill={q}{val}{q}/>'), 'net'), f'fill="{val}" afvises (net)')
check(has(svgprob(raw=b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 70 62"><rect width="1" height="1" style="fill:url(//example.com/a.svg#x"/></svg>'), 'net'),
      'Reviewerens eksempel (style="fill:url(//example.com/a.svg#x") afvises')
for val in ('url(#g)', "url('#g')", 'url( "#g" )'):
    q = "'" if '"' in val else '"'
    check(svgprob(f'<defs><linearGradient id="g"><stop offset="0" stop-color="#fff"/></linearGradient></defs><rect width="1" height="1" style={q}fill:{val}{q}/>') == [],
          f'Intern henvisning {val} godkendes')
check(has(svgprob('<defs><g id="a"/></defs><use href="#a b"/>'), 'net'), 'href med mere end en intern henvisning afvises')
check(has(svgprob(raw=b'<?xml version="1.0"?><!DOCTYPE svg [<!ENTITY x "y">]><svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 70 62"/>'), 'kode', 'DOCTYPE'),
      'SVG med DOCTYPE/ENTITY afvises (før læsning)')
check(has(svgprob(raw=b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 70 62"><![CDATA[x]]></svg>'), 'kode'), 'SVG med CDATA afvises')
check(has(svgprob(raw=b'<?xml-stylesheet href="http://x/a.css"?><svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 70 62"/>'), 'kode', 'behandlingsinstruktion'),
      'SVG med xml-stylesheet afvises')
check(svgprob(raw=b'<?xml version="1.0" encoding="UTF-8"?><!-- tegnet af Anna --><svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 70 62"><path d="M0 0h1"/></svg>') == [],
      'SVG med <?xml …?> og kommentar godkendes')
check(has(svgprob(raw=b'<svg xmlns="http://www.w3.org/2000/svg" xmlns:h="http://www.w3.org/1999/xhtml" viewBox="0 0 70 62"><h:div/></svg>'), 'kode', 'hører ikke til SVG'),
      'Element fra et fremmed navnerum afvises')
check(has(svgprob(raw=b'<svg xmlns="http://www.w3.org/2000/svg" xmlns:i="urn:x" viewBox="0 0 70 62" i:x="1"/>'), 'kode', 'attributten'), 'Fremmed attribut afvises')
check(has(svgprob(raw=b'<svg viewBox="0 0 70 62"/>'), 'pakke', 'ikke et SVG'), 'SVG uden navnerum afvises')
check(has(svgprob(raw=b'<svg xmlns="http://www.w3.org/2000/svg"><path d="M0 0h1"/></svg>'), 'maal', 'viewBox'), 'SVG uden viewBox afvises (mål)')
check(has(T.check_package(D.pack(files={'figur.svg': D.svg(100, 100)}))[1], 'maal'), 'SVG med forkert forhold afvises (figur 70 × 62)')
check(T.check_package(D.pack(files={'figur.svg': D.svg(140, 124)}))[1] == [], 'SVG med samme forhold (140 × 124) godkendes')
check(has(svgprob('<path d="M0 0h1">hej</path>'), 'tekst'), 'Tekst inde i et tegneelement afvises')
# beskrivelsen
_, p = T.check_package(D.pack(programversion='9.0.0'))
check(has(p, 'version', 'kræver programversion 9.0.0'), 'Kræver pakken en nyere programversion, afvises den')
_, p = T.check_package(D.pack(baandfarve='lilla'))
check(has(p, 'pakke', 'Båndets farve'), 'Ukendt båndfarve afvises')
_, p = T.check_package(D.pack(baandfarve=None))
check(has(p, 'kontrast', 'baggrundsfarve'), 'Bånd uden farve afvises (kontrast)')
_, p = T.check_package(D.pack(overskrift=None))
check(has(p, 'pakke', 'overskrift'), 'Bånd uden overskrift afvises')
_, p = T.check_package(D.pack(files={'hue.svg': D.svg(30, 22)}, overskrift=None, baandfarve=None, undertekst=None))
check(p == [], 'Pakke med kun en hue kræver ingen overskrift eller båndfarve')
_, p = T.check_package(D.pack(overskrift='x' * 41))
check(has(p, 'pakke', 'højst 40'), 'Overskrift over 40 tegn afvises')
_, p = T.check_package(D.pack(undertekst='<b>fed</b>'))
check(has(p, 'pakke', '< >'), 'HTML-tegn i teksten afvises')
_, p = T.check_package(D.pack(overskrift='Hej {navn}'))
check(has(p, 'pakke', 'pladsholder'), 'Ukendt pladsholder afvises')
_, p = T.check_package(D.pack(nedtaelling={'dato': '24-12', 'tekst': 'snart jul'}))
check(has(p, 'pakke', '{dage}'), 'Nedtælling uden {dage} afvises')
_, p = T.check_package(D.pack(periode={'fra': '29-2', 'til': '3-3'}))
check(has(p, 'pakke', '29-02'), 'Foreslået periode med 29-02 afvises')
_, p = T.check_package(D.pack(version='1.x'))
check(has(p, 'pakke', 'Versionen'), 'Ugyldig version afvises')
_, p = T.check_package(D.pack(navn='<script>'))
check(has(p, 'pakke'), 'Ugyldigt navn afvises')
_, p = T.check_package(D.pack(files={'baand-smal.svg': D.svg(150, 116)}))
check(has(p, 'pakke', 'baand-bred'), 'Smal båndtegning uden den brede afvises')
for k in T.BAND_COLORS:
    hexc = T.BAND_COLORS[k][1]
    check(T.contrast('#FFFFFF', hexc) >= 9 and T.contrast(T.TEXT_SUB, hexc) >= 4.5, f'Kontrast på {k}: hvid {T.contrast("#FFFFFF", hexc)}:1, grå 100 {T.contrast(T.TEXT_SUB, hexc)}:1')

print('3) Lagring: Gem tema, Erstat, medfølgende og Fjern')
DB = TMP / 't.db'
c = sqlite3.connect(DB, isolation_level=None)
activity.setup(c)
T.setup(c)
T.setup(c)   # anden opstart ændrer intet
activity.set_context('Anna', 'login')
DAY = dd(2026, 11, 12)
rep = T.report(c, D.pack(), DAY, 'Anna')
check(rep['ok'] and rep['info']['name'] == 'Testjul' and rep['info']['auto_on_save'] and rep['info']['texts']['title'] == 'Glædelig jul, Anna',
      'Kontrollen: ok, navn, tekster med fornavn og "Automatisk" ved gem')
check(rep['info']['texts']['countdown'] == '42 dage til juleaften', f"Nedtælling i kontrollen ({rep['info']['texts']['countdown']})")
check(all(x['present'] for x in rep['places']) and set(rep['images']) == set(T.IMAGES), 'Kontrollen viser alle pladser og billederne som data-URL')
check(all(v.startswith('data:image/svg+xml;base64,') for v in rep['images'].values()), 'Billeder kun som data-URL (til <img>)')
check(c.execute('SELECT COUNT(*) FROM theme_packages').fetchone()[0] == 0 and c.execute('SELECT COUNT(*) FROM activity_log').fetchone()[0] == 0,
      'Kontrollen gemmer intet og logger intet')
bad = T.report(c, D.pack(files={'figur.svg': D.svg(70, 62, '<script/>')}), DAY, 'Anna')
check(not bad['ok'] and not next(x for x in bad['checks'] if x['key'] == 'kode')['ok'] and 'figure' not in bad['images'],
      'Kontrollen viser fejlen under "Kun billeder og tekst" og viser ikke det afviste billede')
pngrep = T.report(c, D.pack(files={'hue.png': D.png(30, 22)}, overskrift=None, baandfarve=None, navn='Hue'), DAY, 'Anna')
check(pngrep['ok'] and pngrep['notes'] == [T.RASTER_TEXT_NOTE] and next(x for x in pngrep['checks'] if x['key'] == 'tekst').get('note') == T.RASTER_TEXT_NOTE,
      'PNG: grå linje "Tekst i PNG-billeder kan ikke kontrolleres" (ikke en fejl, T4)')
try:
    c.execute('BEGIN IMMEDIATE'); T.save_package(c, activity, D.pack(), 'forkert', 'Anna', DAY); c.execute('COMMIT')
    check(False, 'Forkert token skulle afvises')
except T.Conflict:
    c.execute('ROLLBACK'); check(True, 'Gem tema med forkert token (forældet kontrol) afvises (409)')
try:
    T.save_package(c, activity, D.pack(files={'figur.svg': D.svg(70, 62, '<script/>')}),
                   bad['token'], 'Anna', DAY)
    check(False, 'Ugyldig pakke skulle afvises')
except T.PackageError:
    check(True, 'Gem tema kontrollerer pakken igen og afviser en ugyldig pakke')
check(c.execute('SELECT COUNT(*) FROM theme_packages').fetchone()[0] == 0, 'Intet gemt efter afvisningerne')
c.execute('BEGIN IMMEDIATE')
r = T.save_package(c, activity, D.pack(), rep['token'], 'Anna', DAY)
c.execute('COMMIT')
check(r['ok'] and r['auto'] and r['version'] == '1.0', f'Gem tema: gemt med den foreslåede periode og Automatisk ({r})')
check(c.execute('SELECT COUNT(*) FROM theme_images').fetchone()[0] == 6, 'Seks billeder gemt i databasen')
rep2 = T.report(c, D.pack(), DAY, 'Anna')
check(not rep2['ok'] and has([(x['check'], x['text']) for x in rep2['problems']], 'version', 'højere version'), 'Samme version igen: advarsel, kan ikke gemmes')
try:
    T.save_package(c, activity, D.pack(), rep['token'], 'Anna', DAY); check(False, 'Gammel token efter gem skulle afvises')
except T.Conflict:
    check(True, 'En kontrol fra før gemningen er forældet (409)')
rep3 = T.report(c, D.pack(version='1.1', periode={'fra': '2-12', 'til': '20-12'}), DAY, 'Anna')
check(rep3['ok'] and rep3['replaces'] == {'name': 'Testjul', 'version': '1.0', 'bundled': False} and not rep3['info']['auto_on_save'],
      'Højere version: "Erstat Testjul 1.0 med 1.1"')
c.execute('BEGIN IMMEDIATE'); r = T.save_package(c, activity, D.pack(version='1.1', periode={'fra': '2-12', 'til': '20-12'}), rep3['token'], 'Anna', DAY); c.execute('COMMIT')
ov = T.overview(c, DAY, True)
tj = next(x for x in ov['themes'] if x['key'] == 'testjul')
check(r['replaced'] == '1.0' and tj['version'] == '1.1' and tj['period'] == {'from': '01-12', 'to': '26-12'} and tj['auto'],
      'Erstat: ny version gælder, men periode og Automatisk er bevaret')
ev = [x[0] for x in c.execute("SELECT action FROM activity_log WHERE entity_type='theme' ORDER BY id")]
check(ev == ['theme_uploaded', 'theme_replaced'], f'Aktivitetslog: uploadet og erstattet ({ev})')
blob = ' '.join(str(x) for row in c.execute('SELECT details,old_value,new_value,ref FROM activity_log') for x in row)
check('<svg' not in blob and 'base64' not in blob and 'Testjul 1.1' in blob, 'Loggen har navn og version – ingen filer eller billeder')
for sql in ('DELETE FROM theme_packages', 'DELETE FROM theme_images', 'DELETE FROM theme_settings', "UPDATE theme_images SET mime='x'",
            "UPDATE theme_settings SET auto=0", "UPDATE theme_packages SET version='9'"):
    try:
        c.execute(sql); check(False, f'{sql} skulle afvises')
    except sqlite3.DatabaseError:
        check(True, f'Databasen afviser: {sql}')
# medfølgende tema: samme kontrol; en uploadet nyere version vinder
mf = T.BUNDLED_DIR / 'nytaar'
mf.mkdir(parents=True)
(mf / 'tema.json').write_text(json.dumps(D.manifest(navn='Nytår', periode={'fra': '27-12', 'til': '2-1'}, nedtaelling=None)), encoding='utf-8')
(mf / 'menu-top.svg').write_bytes(D.svg(232, 46))
(mf / 'baand-bred.svg').write_bytes(D.svg(670, 150))
bad_dir = T.BUNDLED_DIR / 'farlig'
bad_dir.mkdir()
(bad_dir / 'tema.json').write_text(json.dumps(D.manifest(navn='Farlig')), encoding='utf-8')
(bad_dir / 'figur.svg').write_bytes(D.svg(70, 62, '<script/>'))
b = T.bundled()
check(set(b) == {'nytår'} and b['nytår']['ref'] == 'm-nytaar', f'Medfølgende tema kontrolleres som en pakke; et usikkert medfølgende tema bruges ikke ({sorted(b)})')
check('farlig' in T._bundled_cache['problems'], 'Det usikre medfølgende tema er registreret med sine problemer')
ov = T.overview(c, DAY, True)
nt = next(x for x in ov['themes'] if x['key'] == 'nytår')
check(nt['bundled'] and not nt['auto'] and not nt['removable'] and nt['status']['state'] == 'off', 'Medfølgende tema: Automatisk fra som standard og kan ikke fjernes')
check(T.image_blob(c, 'm-nytaar', 'menu_top')[0] == 'image/svg+xml' and T.image_blob(c, 'm-nytaar', 'hat') is None, 'Medfølgende billede kan hentes; manglende plads giver intet')
try:
    T.remove(c, activity, {'key': 'nytår', 'rev': T.rev(c)}, 'Anna', DAY); check(False, 'Medfølgende tema skulle ikke kunne fjernes')
except ValueError as e:
    check(not isinstance(e, T.Conflict), f'Medfølgende tema kan ikke fjernes ({e})')
rep4 = T.report(c, D.pack(files={'menu-top.svg': D.svg(232, 46), 'baand-bred.svg': D.svg(670, 150)}, navn='Nytår', version='1.1',
                          periode={'fra': '27-12', 'til': '2-1'}, nedtaelling=None), DAY, 'Anna')
check(rep4['ok'] and rep4['replaces']['bundled'], 'Uploadet nyere version af et medfølgende tema: "erstatter"')
c.execute('BEGIN IMMEDIATE'); T.save_package(c, activity, D.pack(files={'menu-top.svg': D.svg(232, 46), 'baand-bred.svg': D.svg(670, 150)}, navn='Nytår', version='1.1',
                          periode={'fra': '27-12', 'til': '2-1'}, nedtaelling=None), rep4['token'], 'Anna', DAY); c.execute('COMMIT')
nt = next(x for x in T.overview(c, DAY, True)['themes'] if x['key'] == 'nytår')
check(nt['version'] == '1.1' and not nt['bundled'] and nt['has_bundled'] and nt['removable'], 'Den uploadede nyere version bruges i stedet for den medfølgende')
c.execute('BEGIN IMMEDIATE'); T.remove(c, activity, {'key': 'nytår', 'rev': T.rev(c)}, 'Anna', DAY); c.execute('COMMIT')
nt = next(x for x in T.overview(c, DAY, True)['themes'] if x['key'] == 'nytår')
check(nt['version'] == '1.0' and nt['bundled'], 'Fjern: den medfølgende version gælder igen')
check(c.execute("SELECT COUNT(*) FROM theme_packages WHERE key='nytår' AND removed_at IS NOT NULL AND removed_by='Anna'").fetchone()[0] == 1,
      'Fjern markerer pakken med tid og person – intet slettes')
check(T.image_blob(c, str(c.execute("SELECT id FROM theme_packages WHERE key='nytår'").fetchone()[0]), 'menu_top') is None, 'Et fjernet temas billeder vises ikke længere')
try:
    c.execute("UPDATE theme_packages SET removed_at=NULL WHERE key='nytår'"); check(False, 'Fjernelse skulle ikke kunne fortrydes i databasen')
except sqlite3.DatabaseError:
    check(True, 'En fjernet pakke kan ikke ændres igen')

print('4) Indstillinger, aktivt tema og Stop')
R = T.rev(c)
try:
    T.save_settings(c, activity, {'rev': R, 'themes': [{'key': 'nytår', 'auto': True, 'period': {'from': '26-12', 'to': '2-1'}}]}, 'Anna', DAY)
    check(False, 'Overlap skulle afvises')
except T.PeriodError as e:
    check('Testjul' in str(e) and 'Nytår' in str(e) and '(26-12)' in str(e) and 'Intet er gemt' in str(e) and e.key == 'nytår',
          f'Overlap: "Perioderne for … overlapper (26-12)" med feltet ({e})')
check(T.rev(c) == R, 'Intet gemt ved overlap')
try:
    T.save_settings(c, activity, {'rev': R, 'themes': [{'key': 'nytår', 'auto': True, 'period': None}]}, 'Anna', DAY); check(False, 'Automatisk uden periode')
except T.PeriodError:
    check(True, 'Automatisk kræver en periode')
try:
    T.save_settings(c, activity, {'rev': R, 'themes': [{'key': 'nytår', 'places': ['hat']}]}, 'Anna', DAY); check(False, 'Ukendt plads')
except ValueError:
    check(True, 'En plads, temaet ikke har billede til, afvises')
try:
    T.save_settings(c, activity, {'rev': 'gammel', 'themes': []}, 'Anna', DAY); check(False, 'Forældet rev')
except T.Conflict:
    check(True, 'Forældet side (rev) afvises med 409')
c.execute('BEGIN IMMEDIATE')
r = T.save_settings(c, activity, {'rev': R, 'themes': [{'key': 'nytår', 'auto': True, 'period': {'from': '27-12', 'to': '2-1'}},
                                                        {'key': 'testjul', 'places': ['band', 'snow', 'hat']}]}, 'Anna', DAY)
c.execute('COMMIT')
check(r['ok'] and set(r['changed']) == {'nytår', 'testjul'}, 'Gem: periode, Automatisk og pladser for to temaer')
ev = [x[0] for x in c.execute("SELECT action FROM activity_log WHERE action IN ('theme_period','theme_auto','theme_places') ORDER BY id")]
check(sorted(ev) == ['theme_auto', 'theme_places'], f'Log: Automatisk til og pladser ændret (perioden var allerede foreslået) ({ev})')
c.execute('BEGIN IMMEDIATE'); r2 = T.save_settings(c, activity, {'rev': T.rev(c), 'themes': [{'key': 'nytår', 'auto': True}]}, 'Anna', DAY); c.execute('COMMIT')
check(r2['changed'] == [], 'Gem uden ændringer skriver intet')


def act(day):
    a = T.active_theme(c, day)
    return a['t']['key'] if a else None


check(act(dd(2026, 11, 30)) is None, '30-11: intet tema')
check(act(dd(2026, 12, 1)) == 'testjul', '01-12: Testjul slår sig selv til')
check(act(dd(2026, 12, 26)) == 'testjul' and act(dd(2026, 12, 27)) == 'nytår', '26-12 Testjul, 27-12 Nytår')
check(act(dd(2027, 1, 2)) == 'nytår' and act(dd(2027, 1, 3)) is None, 'Over nytår: 02-01 Nytår, 03-01 intet')
ov = T.overview(c, dd(2026, 12, 5), True)
check(ov['now']['active']['name'] == 'Testjul' and ov['now']['next']['name'] == 'Nytår' and ov['now']['next']['from'] == '2026-12-27', '"Lige nu: Testjul … Derefter Nytår fra 27-12"')
st = {x['key']: x['status'] for x in ov['themes']}
check(st['testjul'] == {'state': 'active', 'text': 'Aktiv · til 26-12', 'until': '2026-12-26'} and st['nytår']['state'] == 'next' and st['nytår']['text'] == 'Næste 27-12',
      f'Status: "Aktiv · til 26-12" og "Næste 27-12" ({st})')
check(not next(x for x in ov['themes'] if x['key'] == 'testjul')['removable'], 'Et aktivt tema kan ikke fjernes')
try:
    T.remove(c, activity, {'key': 'testjul', 'rev': T.rev(c)}, 'Anna', dd(2026, 12, 5)); check(False, 'Aktivt tema fjernet')
except T.Conflict:
    check(True, 'Fjern af et aktivt tema afvises (409) – stop det først')
try:
    T.stop(c, activity, {'key': 'nytår', 'rev': T.rev(c)}, 'Anna', dd(2026, 12, 5)); check(False, 'Stop af ikke-aktivt tema')
except T.Conflict:
    check(True, 'Stop af et tema, der ikke er aktivt, afvises')
c.execute('BEGIN IMMEDIATE'); T.stop(c, activity, {'key': 'testjul', 'rev': T.rev(c)}, 'Anna', dd(2026, 12, 5)); c.execute('COMMIT')
check(act(dd(2026, 12, 5)) is None and act(dd(2026, 12, 26)) is None, 'Stop: Testjul vises ikke resten af perioden')
check(act(dd(2026, 12, 27)) == 'nytår', 'Stop gælder kun Testjul – Nytår kommer som planlagt')
check(act(dd(2027, 12, 1)) == 'testjul', 'Stop ophører af sig selv: næste år starter Testjul igen')
st = {x['key']: x['status'] for x in T.overview(c, dd(2026, 12, 5), True)['themes']}
check(st['testjul']['state'] == 'stopped' and st['testjul']['text'] == 'Stoppet · starter igen 01-12', f"Status efter stop ({st['testjul']['text']})")
ev = c.execute("SELECT action,period FROM activity_log WHERE action='theme_stopped'").fetchall()
check(ev == [('theme_stopped', '2026-12-01')], f'Log: stoppet for perioden der startede 01-12-2026 ({ev})')
c.execute('BEGIN IMMEDIATE'); T.save_settings(c, activity, {'rev': T.rev(c), 'themes': [{'key': 'testjul', 'places': ['band', 'hat']}]}, 'Anna', dd(2026, 12, 5)); c.execute('COMMIT')
check(act(dd(2026, 12, 6)) is None, 'Stop bevares, når andre indstillinger gemmes')
# Påske
pk = T.check_package(D.pack(files={'figur.svg': D.svg(70, 62)}, navn='Påske', periode='påske', overskrift=None, baandfarve=None, undertekst=None, nedtaelling=None))
rp = T.report(c, D.pack(files={'figur.svg': D.svg(70, 62)}, navn='Påske', periode='påske', overskrift=None, baandfarve=None, undertekst=None, nedtaelling=None), DAY, 'Anna')
c.execute('BEGIN IMMEDIATE'); T.save_package(c, activity, D.pack(files={'figur.svg': D.svg(70, 62)}, navn='Påske', periode='påske', overskrift=None, baandfarve=None,
                                                                 undertekst=None, nedtaelling=None), rp['token'], 'Anna', DAY); c.execute('COMMIT')
check(act(dd(2027, 3, 20)) is None and act(dd(2027, 3, 21)) == 'påske' and act(dd(2027, 3, 29)) == 'påske' and act(dd(2027, 3, 30)) is None,
      'Påske 2027: palmesøndag 21-03 til 2. påskedag 29-03')
check(act(dd(2028, 4, 9)) == 'påske' and act(dd(2028, 4, 8)) is None, 'Påske 2028 følger de bevægelige datoer')
# Foreslået periode, der overlapper et tema med Automatisk: gemmes uden flueben med advarsel (tillæg 1 B)
ovl = D.pack(files={'hue.svg': D.svg(30, 22)}, navn='Advent', periode={'fra': '20-12', 'til': '24-12'}, overskrift=None, baandfarve=None, undertekst=None, nedtaelling=None)
ro = T.report(c, ovl, DAY, 'Anna')
check(ro['ok'] and ro['warnings'] and 'overlapper Testjul' in ro['warnings'][0] and not ro['info']['auto_on_save'], 'Kontrollen advarer om overlap med en foreslået periode')
c.execute('BEGIN IMMEDIATE'); r = T.save_package(c, activity, ovl, ro['token'], 'Anna', DAY); c.execute('COMMIT')
check(not r['auto'] and 'overlapper' in r['warning'], 'Temaet gemmes uden flueben i Automatisk')

print('5) Visning for medarbejderen, {fornavn}, nedtælling og Vis sæsonpynt')
check(T.fill_title('Glædelig jul, {fornavn}', 'Anna') == 'Glædelig jul, Anna', '{fornavn} = fornavnet')
check(T.fill_title('Glædelig jul, {fornavn}', '') == 'Glædelig jul', 'Uden navn fjernes {fornavn} og kommaet foran')
check(T.fill_title('{fornavn}, god påske', '') == 'god påske', 'Uden navn i starten af teksten')
check(T.first_name('Anna Andersen') == 'Anna' and T.first_name('') == '', 'Fornavn = første ord i visningsnavnet')


class FakeUsers:
    class Forbidden(Exception):
        pass

    @staticmethod
    def profile(c, name):
        return {'id': 7, 'name': name} if name == 'Anna Andersen' else None


c.execute('CREATE TABLE IF NOT EXISTS user_prefs (employee_id INTEGER NOT NULL, key TEXT NOT NULL, value TEXT NOT NULL, PRIMARY KEY(employee_id,key))')
c.execute('BEGIN IMMEDIATE'); T.set_show(c, FakeUsers, 'Anna Andersen', True); c.execute('COMMIT')
v = T.active_view(c, FakeUsers, 'Anna Andersen', dd(2027, 12, 20))
check(v['show'] and v['active']['key'] == 'testjul' and v['active']['band']['title'] == 'Glædelig jul, Anna', 'Aktivt tema med båndets overskrift og fornavn')
check(v['active']['band']['countdown'] == '4 dage til juleaften' and v['active']['band']['token'] == '--color-blue-700', 'Nedtælling og båndfarve (Atea-token)')
check(v['active']['places'] == ['band', 'hat'] and set(v['active']['images']) == {'band_wide', 'band_narrow', 'hat'} and not v['active']['snow'],
      'Kun de valgte pladser og deres billeder sendes')
v = T.active_view(c, FakeUsers, 'Anna Andersen', dd(2027, 12, 25))
check(v['active']['band']['countdown'] == '', 'Efter datoen vises ingen nedtælling (kun overskriften)')
c.execute('BEGIN IMMEDIATE'); T.set_show(c, FakeUsers, 'Anna Andersen', False); c.execute('COMMIT')
check(T.active_view(c, FakeUsers, 'Anna Andersen', dd(2027, 12, 20))['show'] is False, '"Vis sæsonpynt" fra gemmes på profilen')
check(T.active_view(c, FakeUsers, 'Anna Andersen', dd(2028, 3, 1))['show'] is False, 'Valget gælder også senere/kommende temaer')
check(T.active_view(c, FakeUsers, 'Bo', dd(2027, 12, 20))['show'] is True, 'Uden gemt valg vises pynten')
try:
    T.set_show(c, FakeUsers, 'Ukendt', False); check(False, 'Uden profil')
except FakeUsers.Forbidden:
    check(True, 'Uden profil gemmes intet valg')
check(c.execute("SELECT COUNT(*) FROM activity_log WHERE action LIKE 'theme%' AND field='vis'").fetchone()[0] == 0, '"Vis sæsonpynt" logges ikke')
try:
    T.active_view(c, FakeUsers, 'Anna Andersen', DAY, preview='Nytår', is_admin=False); check(False, 'Forhåndsvisning uden administrator')
except FakeUsers.Forbidden:
    check(True, 'Forhåndsvisning kræver administrator')
v = T.active_view(c, FakeUsers, 'Anna Andersen', DAY, preview='Nytår', is_admin=True)
check(v['active'] is None and v['preview']['key'] == 'nytår', 'Forhåndsvisning viser temaet uden for perioden – intet gemmes')
check(T.rev(c) == T.rev(c) and c.execute("SELECT COUNT(*) FROM activity_log WHERE action LIKE 'theme%'").fetchone()[0] >= 6, 'Hændelserne findes i loggen')
check(set(activity.CATALOG) >= {'theme_uploaded', 'theme_replaced', 'theme_removed', 'theme_period', 'theme_auto', 'theme_places', 'theme_stopped'},
      'Hændelseskataloget har de syv temahændelser (T10)')
check(activity.verify(c)['ok'], 'Aktivitetsloggens kæde er hel')
c.close()

print('7) Den medfølgende Jul (PR B) – samme kontrol, Automatisk fra start (ejerens beslutning 12-11-2026)')
import re   # noqa: E402
T.BUNDLED_DIR = Path('assets') / 'temaer'
jb = T.bundled()
check('jul' in jb and not T._bundled_cache['problems'], f"Jul følger med og består pakkekontrollen ({T._bundled_cache['problems']})")
jt = jb['jul']
check(set(jt['images']) == set(T.IMAGES) and all(v[0] == 'image/svg+xml' for v in jt['images'].values()), 'Alle seks billeder som SVG')
check(jt['manifest']['period'] == {'from': '01-12', 'to': '26-12'} and jt['manifest']['band_color'] == 'blaa-700' and jt['manifest']['snow'],
      'Periode 01-12 – 26-12, blå 700 og sne')
tokens = {v.upper() for v in re.findall(r'#[0-9A-Fa-f]{6}', (Path('assets') / 'atea-tokens.css').read_text(encoding='utf-8'))}
used = {v.upper() for f in (Path('assets') / 'temaer' / 'jul').glob('*.svg') for v in re.findall(r'#[0-9A-Fa-f]{6}', f.read_text(encoding='utf-8'))}
check(used and used <= tokens, f'Kun farver fra Atea-tokens ({sorted(used - tokens)})')
T.APP_VERSION = '1.59.1'
T._bundled_cache['sig'] = None
check('jul' not in T.bundled(), 'En ældre programversion end temaets bruger det ikke')
T.APP_VERSION = '1.60.0'
T._bundled_cache['sig'] = None
c = sqlite3.connect(TMP / 'jul.db', isolation_level=None)
activity.setup(c)
T.setup(c)
c.execute('CREATE TABLE user_prefs (employee_id INTEGER NOT NULL, key TEXT NOT NULL, value TEXT NOT NULL, PRIMARY KEY(employee_id,key))')
ov = T.overview(c, dd(2026, 11, 12), True)
j = next(x for x in ov['themes'] if x['key'] == 'jul')
check(j['bundled'] and j['auto'] and j['status']['state'] == 'next' and j['status']['next'] == '2026-12-01',
      f"Jul: Automatisk til fra start og næste 01-12 ({j['status']})")
check(ov['now']['active'] is None and ov['now']['next']['key'] == 'jul', 'Lige nu: intet tema, Jul er det næste')
a = T.active_theme(c, dd(2026, 12, 5))
check(a and a['t']['key'] == 'jul' and a['occ'][1] == dd(2026, 12, 26), 'Jul er aktiv 05-12 til og med 26-12')
check(T.active_theme(c, dd(2026, 12, 27)) is None and T.active_theme(c, dd(2026, 11, 30)) is None, 'Uden for perioden: intet tema')
v = T.active_view(c, FakeUsers, 'Anna Andersen', dd(2026, 12, 12))
check(v['active']['band']['title'] == 'Glædelig jul, Anna' and v['active']['band']['countdown'] == '12 dage til juleaften'
      and v['active']['snow'] and set(v['active']['places']) == set(T.PLACES), 'Båndet: "Glædelig jul, Anna", "12 dage til juleaften", alle pladser')
check(c.execute('SELECT COUNT(*) FROM theme_settings').fetchone()[0] == 0, 'Standarden gemmes ikke – intet skrives ved aflæsning')
# et uploadet tema med Automatisk, der overlapper, slår standarden fra (to temaer kan aldrig være aktive samtidig)
c.execute("INSERT INTO theme_settings(key,period,auto,places,stopped,at,by) VALUES('vinter',?,1,'','','x','Anna')",
          (json.dumps({'from': '20-11', 'to': '05-12'}),))
check(not next(x for x in T.overview(c, dd(2026, 11, 12), True)['themes'] if x['key'] == 'jul')['auto'],
      'Overlapper et andet tema med Automatisk: Jul får ikke Automatisk af sig selv')
c.execute("INSERT INTO theme_settings(key,period,auto,places,stopped,at,by) VALUES('vinter',?,0,'','','x','Anna')",
          (json.dumps({'from': '20-11', 'to': '05-12'}),))
check(next(x for x in T.overview(c, dd(2026, 11, 12), True)['themes'] if x['key'] == 'jul')['auto'], 'Er det andet tema slået fra, gælder standarden igen')
# administratorens valg vinder over standarden
c.execute('BEGIN IMMEDIATE'); T.save_settings(c, activity, {'rev': T.rev(c), 'themes': [{'key': 'jul', 'auto': False}]}, 'Anna', dd(2026, 11, 12)); c.execute('COMMIT')
check(not T.active_theme(c, dd(2026, 12, 5)), 'Slår administratoren Automatisk fra, gemmes det og gælder')
check(c.execute("SELECT COUNT(*) FROM activity_log WHERE action='theme_auto' AND old_value='til' AND new_value='fra'").fetchone()[0] == 1,
      'Ændringen logges fra "til" til "fra"')
c.close()
shutil.rmtree(TMP, ignore_errors=True)
print('\nResultat:', 'ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
