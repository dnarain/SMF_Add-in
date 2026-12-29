#!/usr/bin/env python3
"""Build the add-in from the modules in code/, without Excel.

    pip install oletools
    python3 mac/build_offline.py TEMPLATE.xlam OUTPUT.xlam      (.xla to .xla also works)

TEMPLATE is an existing release of the add-in: its worksheets and document modules are kept and its
VBA project is replaced. The project is stored as source only, so Excel compiles it on first load.
References to Windows-only libraries are dropped, so the result is for Mac Excel.
"""
import glob, io, os, re, struct, sys, zipfile
import olefile
from oletools.olevba import decompress_stream

SKIP = {'exportMods'}                       # developer tool; needs the VBA Extensibility library
KEEP_REFS = (b'stdole', b'Office')
BIN = 'xl/vbaProject.bin'
CLASS_ATTRS = ('Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"\r\n',
               'Attribute VB_TemplateDerived = False\r\nAttribute VB_Customizable = False\r\n')


def compress(data):
    """MS-OVBA 2.4.1 compression."""
    out = bytearray(b'\x01')
    for start in range(0, len(data), 4096):
        chunk = data[start:start + 4096]
        body, pos = bytearray(), 0
        while pos < len(chunk):
            flags, tokens = 0, bytearray()
            for bit in range(8):
                if pos >= len(chunk):
                    break
                bits = 4
                while (1 << bits) < pos:
                    bits += 1
                maxlen = (0xFFFF >> bits) + 3
                best, off, n = 0, 0, 3
                while n <= min(maxlen, len(chunk) - pos):
                    at = chunk.rfind(chunk[pos:pos + n], 0, pos + n - 1)
                    if at < 0:
                        break
                    best, off, n = n, pos - at, n + 1
                if best:
                    flags |= 1 << bit
                    tokens += struct.pack('<H', ((off - 1) << (16 - bits)) | (best - 3))
                    pos += best
                else:
                    tokens.append(chunk[pos])
                    pos += 1
            body.append(flags)
            body += tokens
        if len(body) > 4096:
            if len(chunk) != 4096:
                raise ValueError('incompressible final chunk')
            out += struct.pack('<H', 0x3FFF) + chunk
        else:
            out += struct.pack('<H', 0xB000 | (len(body) - 1)) + body
    return bytes(out)


def rec(rid, data):
    return struct.pack('<HI', rid, len(data)) + data


def dir_records(raw):
    pos = 0
    while pos < len(raw):
        rid, size = struct.unpack_from('<HI', raw, pos)
        if rid == 0x09:                     # PROJECTVERSION: its size field does not count the last 2 bytes
            size = 6
        yield rid, raw[pos + 6:pos + 6 + size], raw[pos:pos + 6 + size]
        pos += 6 + size


def rebuild_dir(raw, modules):
    """modules: list of (name, 'std' | 'class' | 'doc')"""
    head, ref, in_refs = bytearray(), [], False
    for rid, data, whole in dir_records(raw):
        if rid == 0x0F:
            break
        if rid == 0x16:
            in_refs = True
            ref.append([data, bytearray()])
        if in_refs:
            ref[-1][1] += whole
        else:
            head += whole
    for name, blob in ref:
        if name in KEEP_REFS:
            head += blob
    out = head + rec(0x0F, struct.pack('<H', len(modules))) + rec(0x13, b'\xff\xff')
    for name, kind in modules:
        n, u = name.encode('cp1252'), name.encode('utf-16-le')
        out += rec(0x19, n) + rec(0x47, u) + rec(0x1A, n) + rec(0x32, u) + rec(0x1C, b'') + rec(0x48, b'')
        out += rec(0x31, struct.pack('<I', 0)) + rec(0x1E, struct.pack('<I', 0)) + rec(0x2C, b'\xff\xff')
        out += rec(0x21 if kind == 'std' else 0x22, b'') + rec(0x2B, b'')
    return bytes(out + rec(0x10, b''))


def write_cfb(streams, clsids):
    """Return a version 3 compound file. streams: {path tuple: bytes}; clsids: {storage path tuple: 16 bytes}"""
    FREE, END, FATSECT, NONE = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFF
    nodes = [{'name': 'Root Entry', 'type': 5, 'path': ()}]
    index = {(): 0}
    for p in sorted(streams):
        for d in range(1, len(p) + 1):
            if p[:d] not in index:
                index[p[:d]] = len(nodes)
                nodes.append({'name': p[d - 1], 'type': 2 if d == len(p) else 1, 'path': p[:d]})
    for n in nodes:
        n.update(left=NONE, right=NONE, child=NONE, color=1, start=0, size=0)

    def tree(ids, depth, red_depth):
        if not ids:
            return NONE
        m = len(ids) // 2
        nodes[ids[m]].update(left=tree(ids[:m], depth + 1, red_depth), right=tree(ids[m + 1:], depth + 1, red_depth),
                             color=0 if depth == red_depth else 1)
        return ids[m]

    for n in nodes:
        if n['type'] != 2:
            d = len(n['path'])
            kids = [i for i, k in enumerate(nodes) if i and len(k['path']) == d + 1 and k['path'][:d] == n['path']]
            kids.sort(key=lambda i: (len(nodes[i]['name'].encode('utf-16-le')), nodes[i]['name'].upper()))
            full = (len(kids) + 1) & len(kids) == 0             # a perfect tree is all black
            n['child'] = tree(kids, 0, -1 if full else len(kids).bit_length() - 1)

    fat, sectors, minifat, mini = [], [], [], bytearray()

    def add(data):
        if not data:
            return END
        first, count = len(sectors), (len(data) + 511) // 512
        for i in range(count):
            sectors.append(data[i * 512:(i + 1) * 512].ljust(512, b'\0'))
            fat.append(first + i + 1 if i + 1 < count else END)
        return first

    for n in nodes:
        if n['type'] == 2:
            data = streams[n['path']]
            n['size'] = len(data)
            if not data:
                n['start'] = END
            elif len(data) >= 4096:
                n['start'] = add(data)
            else:
                first, count = len(minifat), (len(data) + 63) // 64
                n['start'] = first
                minifat += [first + i + 1 for i in range(count - 1)] + [END]
                mini += data.ljust(count * 64, b'\0')
    nodes[0]['start'], nodes[0]['size'] = add(bytes(mini)), len(mini)
    minifat_bytes = struct.pack('<%dI' % len(minifat), *minifat)
    minifat_bytes = minifat_bytes.ljust((len(minifat_bytes) + 511) // 512 * 512, b'\xff')
    minifat_start = add(minifat_bytes)
    d = bytearray()
    for n in nodes:
        name = (n['name'] + '\0').encode('utf-16-le')
        d += name.ljust(64, b'\0') + struct.pack('<HBBIII', len(name), n['type'], n['color'], n['left'], n['right'], n['child'])
        d += clsids.get(n['path'], bytes(16)) + bytes(20) + struct.pack('<IQ', n['start'], n['size'])
    while len(d) % 512:
        d += bytes(68) + struct.pack('<III', NONE, NONE, NONE) + bytes(48)
    dir_start = add(bytes(d))
    nfat = 1
    while nfat * 128 < len(sectors) + nfat:
        nfat += 1
    if nfat > 109:
        raise ValueError('file too large for this writer')
    fat_start = len(sectors)
    fat += [FATSECT] * nfat
    fat += [FREE] * (nfat * 128 - len(fat))
    fat_bytes = struct.pack('<%dI' % len(fat), *fat)
    header = bytes.fromhex('D0CF11E0A1B11AE1') + bytes(16) + struct.pack('<HHHHH6x', 0x3E, 3, 0xFFFE, 9, 6)
    header += struct.pack('<IIIIIIIII', 0, nfat, dir_start, 0, 4096, minifat_start, len(minifat_bytes) // 512, END, 0)
    header += struct.pack('<109I', *([fat_start + i for i in range(nfat)] + [FREE] * (109 - nfat)))
    return header + b''.join(sectors) + fat_bytes


def load_source(path):
    text = open(path, encoding='cp1252', newline='').read()
    text = text.replace('\r\n', '\n').replace('\r', '\n').replace('\n', '\r\n')
    if path.endswith('.cls'):
        text = text[text.index('Attribute VB_Name'):]
        first, rest = text.split('\r\n', 1)
        header = re.match(r'(?:Attribute VB_\w+ = .*\r\n)*', rest).group(0)
        if 'VB_Base' not in header and 'VB_Customizable' not in header:
            cut = re.search(r'Attribute VB_Exposed = .*\r\n', header).end()
            text = first + '\r\n' + CLASS_ATTRS[0] + rest[:cut] + CLASS_ATTRS[1] + rest[cut:]
    return text.rstrip() + '\r\n'


def main(template, output):
    code = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'code')
    package = zipfile.is_zipfile(template)
    if package:
        with zipfile.ZipFile(template) as z:
            parts = [(i, z.read(i)) for i in z.infolist()]
        ole = olefile.OleFileIO(io.BytesIO(next(d for i, d in parts if i.filename == BIN)))
        top = ()
    else:
        ole = olefile.OleFileIO(template)
        top = ('_VBA_PROJECT_CUR',)
    VBA = top + ('VBA',)
    read = lambda p: ole.openstream(list(p)).read()
    streams = {tuple(e): read(e) for e in ole.listdir() if not package and e[0] != top[0]}
    old_dir = decompress_stream(bytearray(read(VBA + ('dir',))))
    project = read(top + ('PROJECT',)).decode('cp1252')

    modules, sources, offset, stream = [], {}, None, None
    docs = re.findall(r'(?m)^Document=(\w+)/', project)
    for rid, data, _ in dir_records(bytes(old_dir)):
        if rid == 0x1A:
            stream = data.decode('cp1252')
        elif rid == 0x31 and stream in docs:
            offset = struct.unpack('<I', data)[0]
            sources[stream] = bytes(decompress_stream(bytearray(read(VBA + (stream,))[offset:])))
            modules.append((stream, 'doc'))
    for path in sorted(glob.glob(os.path.join(code, '*.bas')) + glob.glob(os.path.join(code, '*.cls'))):
        text = load_source(path)
        name = re.match(r'Attribute VB_Name = "(\w+)"', text).group(1)
        if name not in SKIP:
            modules.append((name, 'class' if path.endswith('.cls') else 'std'))
            sources[name] = text.encode('cp1252')

    head = re.search(r'(?m)^ID=.*?$', project).group(0).strip()
    tail = project[re.search(r'(?m)^Name=', project).start():project.index('[Workspace]')]
    lines = [head] + ['Document=%s/&H00000000' % n for n, k in modules if k == 'doc']
    lines += [('Class=' if k == 'class' else 'Module=') + n for n, k in modules if k != 'doc']
    project = '\r\n'.join(lines) + '\r\n' + tail + '[Workspace]\r\n' + ''.join('%s=0, 0, 0, 0, C\r\n' % n for n, _ in modules)

    streams[top + ('PROJECT',)] = project.encode('cp1252')
    streams[top + ('PROJECTwm',)] = b''.join(
        n.encode('cp1252') + b'\0' + n.encode('utf-16-le') + b'\0\0' for n, _ in modules) + b'\0\0'
    streams[VBA + ('_VBA_PROJECT',)] = bytes.fromhex('CC61FFFF000000')     # no compiled code: use the source
    streams[VBA + ('dir',)] = compress(rebuild_dir(bytes(old_dir), modules))
    for name, src in sources.items():
        streams[VBA + (name,)] = compress(src)

    root = ole.root.clsid
    clsid = bytes(16)
    if root:
        a, b, c, d, e = root.split('-')
        clsid = struct.pack('<IHH', int(a, 16), int(b, 16), int(c, 16)) + bytes.fromhex(d + e)
    data = write_cfb(streams, {(): clsid})
    if package:
        with zipfile.ZipFile(output, 'w', zipfile.ZIP_DEFLATED) as z:
            for info, old in parts:
                z.writestr(info.filename, data if info.filename == BIN else old)
    else:
        with open(output, 'wb') as f:
            f.write(data)
    print('%s: %d modules' % (output, len(modules)))


if __name__ == '__main__':
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(*sys.argv[1:])
