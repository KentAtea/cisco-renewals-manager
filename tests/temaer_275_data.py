"""#275: opdigtede temapakker til testene (kun syntetiske tegninger – ingen rigtige billeder eller kundedata)."""
import io
import json
import struct
import zipfile
import zlib

NS = 'http://www.w3.org/2000/svg'


def svg(w, h, body='<rect x="0" y="0" width="10" height="10" fill="#33A133"/>', extra=''):
    return f'<svg xmlns="{NS}" viewBox="0 0 {w} {h}"{extra}>{body}</svg>'.encode()


def png(w, h, animated=False):
    def chunk(t, d):
        return struct.pack('>I', len(d)) + t + d + struct.pack('>I', zlib.crc32(t + d) & 0xffffffff)
    raw = b''.join(b'\x00' + b'\x00\x00\x00\x00' * w for _ in range(h))
    out = b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 6, 0, 0, 0))
    if animated:
        out += chunk(b'acTL', struct.pack('>II', 2, 0))
    return out + chunk(b'IDAT', zlib.compress(raw)) + chunk(b'IEND', b'')


def webp_vp8x(w, h, animated=False):
    payload = bytes([0x02 if animated else 0x00, 0, 0, 0]) + (w - 1).to_bytes(3, 'little') + (h - 1).to_bytes(3, 'little')
    chunk = b'VP8X' + struct.pack('<I', len(payload)) + payload
    return b'RIFF' + struct.pack('<I', 4 + len(chunk)) + b'WEBP' + chunk


def webp_vp8l(w, h):
    a, b = w - 1, h - 1
    bits = a | (b << 14)
    payload = b'\x2f' + bits.to_bytes(4, 'little') + b'\x00' * 8
    chunk = b'VP8L' + struct.pack('<I', len(payload)) + payload
    return b'RIFF' + struct.pack('<I', 4 + len(chunk)) + b'WEBP' + chunk


def manifest(**over):
    m = {'format': 1, 'navn': 'Testjul', 'version': '1.0', 'beskrivelse': 'Opdigtet testtema',
         'programversion': '1.0.0', 'baandfarve': 'blaa-700', 'overskrift': 'Glædelig jul, {fornavn}',
         'undertekst': 'Rolig december', 'nedtaelling': {'dato': '24-12', 'tekst': '{dage} dage til juleaften'},
         'periode': {'fra': '1-12', 'til': '26-12'}, 'sne': True}
    for k, v in over.items():
        if v is None:
            m.pop(k, None)
        else:
            m[k] = v
    return m


FULL = {'menu-top.svg': svg(232, 46), 'menu-bund.svg': svg(232, 120), 'baand-bred.svg': svg(670, 150),
        'baand-smal.svg': svg(150, 116), 'figur.svg': svg(70, 62), 'hue.svg': svg(30, 22)}


def pack(files=None, m=None, **mover):
    """En .zip i hukommelsen. files = {navn: bytes}; m = beskrivelse (dict) – None giver standardbeskrivelsen."""
    files = dict(FULL if files is None else files)
    if m is not False:
        files.setdefault('tema.json', json.dumps(m if m is not None else manifest(**mover)).encode())
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
        for n, d in files.items():
            z.writestr(n, d)
    return buf.getvalue()
