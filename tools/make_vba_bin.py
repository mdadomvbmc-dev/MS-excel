# -*- coding: utf-8 -*-
"""
make_vba_bin.py -- Compile VBA source modules into a vbaProject.bin (MS-OVBA)
container usable inside an .xlsm workbook. Produces an Excel 2007 compatible
(32-bit, VBA6 era) project image.

Implements:
  * MS-OVBA compression (2.4.1) with a real LZ77 token encoder
  * CFBF (OLE compound file) writer, 512-byte sectors, mini-stream support
  * dir / PROJECT / PROJECTwm / _VBA_PROJECT stream construction

Validation is done externally with oletools.olevba (independent decompressor).
"""

import struct

# ---------------------------------------------------------------------------
# MS-OVBA compression (2.4.1)
# ---------------------------------------------------------------------------

def _bits_for_p(p):
    """Returns (length_width, offset_bits) per CopyToken Help algorithm."""
    bc = 4
    if p > 1:
        # smallest integer >= log2(p)
        bc = 0
        while (1 << bc) < p:
            bc += 1
        if bc < 4:
            bc = 4
    return 16 - bc, bc


def _tokens_for_chunk(chunk):
    """Greedy LZ77 token stream for one chunk (history limited to chunk)."""
    toks = []
    n = len(chunk)
    index = {}
    pos = 0
    while pos < n:
        lw, bc = _bits_for_p(pos)
        max_len = (0xFFFF >> bc) + 3
        max_dist = 1 << bc
        limit = min(n - pos, max_len)
        best_len = 0
        best_dist = 0
        if limit >= 3 and pos >= 1:
            key = chunk[pos:pos + 3]
            cands = index.get(key)
            if cands is not None:
                for cand in reversed(cands):
                    d = pos - cand
                    if d > max_dist:
                        break
                    if best_len >= limit:
                        break
                    l = 0
                    while l < limit and chunk[cand + l] == chunk[pos + l]:
                        l += 1
                    if l > best_len:
                        best_len = l
                        best_dist = d
                        if l >= limit:
                            break
        if best_len >= 3:
            token = ((best_dist - 1) << (16 - bc)) | (best_len - 3)
            toks.append((1, struct.pack('<H', token)))
            step = best_len
        else:
            toks.append((0, chunk[pos:pos + 1]))
            step = 1
        for k in range(pos, min(pos + step, n - 2)):
            index.setdefault(chunk[k:k + 3], []).append(k)
        pos += step
    return toks


def _pack_tokens(toks):
    body = bytearray()
    for i in range(0, len(toks), 8):
        group = toks[i:i + 8]
        flag = 0
        for j, (is_copy, _) in enumerate(group):
            if is_copy:
                flag |= (1 << j)
        body.append(flag)
        for _, tb in group:
            body.extend(tb)
    return bytes(body)


def _encode_chunk_literal_only(chunk):
    body = bytearray()
    for j in range(0, len(chunk), 8):
        body.append(0x00)
        body.extend(chunk[j:j + 8])
    return bytes(body)


def compress_stream(data):
    """MS-OVBA CompressedContainer. Chunks target 4096 decompressed bytes;
    a chunk that would not fit its encoded form is split into smaller
    sub-chunks (spec-valid; never happens for normal VBA source text)."""
    out = bytearray(b'\x01')   # MS-OVBA container signature byte
    n = len(data)
    if n == 0:
        out += struct.pack('<H', 0xB000)
        return bytes(out)
    pos = 0
    while pos < n:
        size = min(4096, n - pos)
        chunk = data[pos:pos + size]
        body = _pack_tokens(_tokens_for_chunk(chunk))
        if len(body) > 4096:
            half = max(1, size // 2)
            out.extend(_emit_sub(chunk[:half]))
            out.extend(_emit_sub(chunk[half:]))
        else:
            out += struct.pack('<H', 0xB000 | (2 + len(body) - 3))
            out.extend(body)
        pos += size
    return bytes(out)


def _emit_sub(chunk):
    """Fallback: literal-only encoding; always fits for chunk <= 3640."""
    if len(chunk) <= 3640:
        body = _encode_chunk_literal_only(chunk)
        return struct.pack('<H', 0xB000 | (2 + len(body) - 3)) + body
    half = max(1, len(chunk) // 2)
    return _emit_sub(chunk[:half]) + _emit_sub(chunk[half:])


# ---------------------------------------------------------------------------
# dir stream (MS-OVBA 2.3.4.2)
# ---------------------------------------------------------------------------

def _rec(rec_id, payload):
    """dir-stream record: Id (2 bytes) + Size (4 bytes) + payload."""
    return struct.pack('<H', rec_id) + struct.pack('<I', len(payload)) + payload


def build_dir_stream(codepage, project_name, modules, references):
    """modules: list of dicts {name, stream, type: 'std'|'doc'}"""
    d = bytearray()
    # PROJECTSYSKIND (Win32)
    d += _rec(0x0001, struct.pack('<I', 0x00000001))
    # PROJECTLCID
    d += _rec(0x0002, struct.pack('<I', 0x00000409))
    # PROJECTLCIDINVOKE
    d += _rec(0x0014, struct.pack('<I', 0x00000409))
    # PROJECTCODEPAGE
    d += _rec(0x0003, struct.pack('<H', codepage))
    # PROJECTNAME
    d += _rec(0x0004, project_name.encode('cp1252'))
    # PROJECTDOCSTRING
    d += _rec(0x0005, b'')
    d += _rec(0x0040, b'')
    # PROJECTHELPFILEPATH
    d += _rec(0x0006, b'')
    d += _rec(0x003D, b'')
    # PROJECTHELPCONTEXT
    d += _rec(0x0007, struct.pack('<I', 0))
    # PROJECTLIBFLAGS
    d += _rec(0x0008, struct.pack('<I', 0))
    # PROJECTVERSION: reserved 4 bytes then major(4) minor(2) -- no size field
    d += struct.pack('<H', 0x0009) + struct.pack('<I', 0x00000004)
    d += struct.pack('<I', 0x000000A4) + struct.pack('<H', 0x0002)
    # PROJECTCONSTANTS
    d += _rec(0x000C, b'')
    d += _rec(0x003C, b'')
    # references
    for refname, libid in references:
        d += _rec(0x0016, refname.encode('cp1252'))
        d += _rec(0x003E, refname.encode('utf-16-le'))
        payload = struct.pack('<I', len(libid)) + libid.encode('cp1252')
        payload += struct.pack('<I', 0) + struct.pack('<H', 0)
        d += _rec(0x000D, payload)
    # modules
    d += _rec(0x000F, struct.pack('<H', len(modules)))
    d += _rec(0x0013, struct.pack('<H', 0xFFFF))
    for m in modules:
        nm = m['name'].encode('cp1252')
        nmu = m['name'].encode('utf-16-le')
        d += _rec(0x0019, nm)
        d += _rec(0x0047, nmu)
        d += _rec(0x001A, nm)
        d += _rec(0x0032, nmu)
        d += _rec(0x001C, b'')
        d += _rec(0x0048, b'')
        d += _rec(0x0031, struct.pack('<I', 0))
        d += _rec(0x001E, struct.pack('<I', 0))
        d += _rec(0x002C, struct.pack('<H', 0xFFFF))
        type_id = 0x0022 if m['type'] == 'doc' else 0x0021
        # MODULETYPE and Terminator records have NO size field (Id + 4-byte Reserved)
        d += struct.pack('<H', type_id) + struct.pack('<I', 0)
        d += struct.pack('<H', 0x002B) + struct.pack('<I', 0)
    # PROJECTTERMINATOR
    d += _rec(0x0010, struct.pack('<I', 0))
    return bytes(d)


# ---------------------------------------------------------------------------
# CFBF writer
# ---------------------------------------------------------------------------

FREESECT = 0xFFFFFFFF
ENDOFCHAIN = 0xFFFFFFFE
FATSECT = 0xFFFFFFFD
NOSTREAM = 0xFFFFFFFF
SECT = 512
MINISECT = 64
MINI_CUTOFF = 4096


class Entry(object):
    def __init__(self, name, etype, data=None):
        self.name = name
        self.etype = etype          # 2 stream, 1 storage, 5 root
        self.data = data if data is not None else b''
        self.children = []
        self.left = NOSTREAM
        self.right = NOSTREAM
        self.child = NOSTREAM
        self.start = ENDOFCHAIN
        self.mini = False
        self.mini_size = 0
        self.index = None


def build_cfb(root):
    """root: Entry(etype=5). Returns bytes of the compound file."""
    # 1) layout streams
    mini_data = bytearray()
    minifat = []
    big_streams = []

    def assign(entry):
        if entry.etype == 2:
            if 0 < len(entry.data) < MINI_CUTOFF:
                nsec = (len(entry.data) + MINISECT - 1) // MINISECT
                start = len(minifat)
                entry.start = start
                entry.mini = True
                for i in range(nsec):
                    minifat.append((start + i + 1) if i < nsec - 1 else ENDOFCHAIN)
                mini_data.extend(entry.data)
                pad = (-len(mini_data)) % MINISECT
                mini_data.extend(b'\x00' * pad)
            elif len(entry.data) >= MINI_CUTOFF:
                big_streams.append(entry)
            # empty stream: start stays ENDOFCHAIN
        for c in entry.children:
            assign(c)

    assign(root)

    # 2) flatten directory entries (pre-order)
    entries = []

    def flatten(entry):
        entry.index = len(entries)
        entries.append(entry)
        for c in sorted(entry.children, key=lambda e: (len(e.name), e.name.upper())):
            flatten(c)

    flatten(root)

    # 3) link sibling chains (right-leaning, sorted ascending)
    def link(entry):
        kids = sorted(entry.children, key=lambda e: (len(e.name), e.name.upper()))
        for i, k in enumerate(kids):
            if i + 1 < len(kids):
                k.right = kids[i + 1].index
            if k.children:
                k.child = min(c.index for c in k.children)
            link(k)

    if root.children:
        root.child = min(c.index for c in root.children)
    link(root)

    # 4) sectors for big streams
    sectors = []       # list of 512-byte payloads
    fat = []           # parallel FAT values

    def add_big(data):
        nsec = (len(data) + SECT - 1) // SECT
        start = len(sectors)
        for i in range(nsec):
            blk = data[i * SECT:(i + 1) * SECT]
            sectors.append(blk.ljust(SECT, b'\x00'))
        for i in range(nsec):
            fat.append((start + i + 1) if i < nsec - 1 else ENDOFCHAIN)
        return start

    for e in big_streams:
        e.start = add_big(e.data)
        e.mini = False

    # ministream as regular sectors
    if len(mini_data) > 0:
        root.start = add_big(bytes(mini_data))
        root.mini_size = len(mini_data)
    else:
        root.start = ENDOFCHAIN
        root.mini_size = 0

    # 5) directory sectors
    dir_entries = len(entries)
    dir_size = dir_entries * 128
    n_dir_sect = max(1, (dir_size + SECT - 1) // SECT)
    first_dir = len(sectors)
    dirbuf = bytearray()
    for e in entries:
        dirbuf.extend(_dir_entry_bytes(e))
    dirbuf = bytes(dirbuf).ljust(n_dir_sect * SECT, b'\x00')
    for i in range(n_dir_sect):
        sectors.append(dirbuf[i * SECT:(i + 1) * SECT])
    for i in range(n_dir_sect):
        fat.append((first_dir + i + 1) if i < n_dir_sect - 1 else ENDOFCHAIN)

    # 6) minifat sectors
    if minifat:
        mf = b''.join(struct.pack('<I', v) for v in minifat)
        n_mf_sect = max(1, (len(mf) + SECT - 1) // SECT)
        first_mf = len(sectors)
        mfb = mf.ljust(n_mf_sect * SECT, b'\xFF')
        for i in range(n_mf_sect):
            sectors.append(mfb[i * SECT:(i + 1) * SECT])
        for i in range(n_mf_sect):
            fat.append((first_mf + i + 1) if i < n_mf_sect - 1 else ENDOFCHAIN)
    else:
        first_mf = ENDOFCHAIN
        n_mf_sect = 0

    # 7) FAT sectors (iterate until stable)
    n_fat = 1
    while True:
        total = len(sectors) + n_fat
        need = (total + (SECT // 4) - 1) // (SECT // 4)
        if need <= n_fat:
            break
        n_fat = need
    fat_sectors = list(range(len(sectors), len(sectors) + n_fat))
    for _ in range(n_fat):
        sectors.append(b'\x00' * SECT)   # placeholder; overwritten below
        fat.append(FATSECT)

    fatbuf = b''.join(struct.pack('<I', v) for v in fat)
    fatbuf = fatbuf.ljust(n_fat * SECT, b'\xFF')
    for i in range(n_fat):
        sectors[fat_sectors[i]] = fatbuf[i * SECT:(i + 1) * SECT]

    # 8) header
    hdr = b'\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1'
    hdr += b'\x00' * 16
    hdr += struct.pack('<HHHH', 0x003E, 0x0003, 0xFFFE, 0x0009)
    hdr += struct.pack('<H', 0x0006)
    hdr += b'\x00' * 6                 # reserved (6 bytes)
    hdr += struct.pack('<I', 0)                      # num dir sectors (v3: 0)
    hdr += struct.pack('<I', n_fat)
    hdr += struct.pack('<I', first_dir)
    hdr += struct.pack('<I', 0)                      # transaction
    hdr += struct.pack('<I', MINI_CUTOFF)
    hdr += struct.pack('<I', first_mf)
    hdr += struct.pack('<I', n_mf_sect)
    hdr += struct.pack('<I', ENDOFCHAIN)             # first DIFAT sector
    hdr += struct.pack('<I', 0)                      # num DIFAT sectors
    difat = [FREESECT] * 109
    for i, s in enumerate(fat_sectors):
        if i < 109:
            difat[i] = s
    hdr += b''.join(struct.pack('<I', v) for v in difat)

    out = hdr + b''.join(sectors)
    return out


def _dir_entry_bytes(e):
    name_u = e.name.encode('utf-16-le') + b'\x00\x00'
    if len(name_u) > 64:
        raise ValueError('name too long: %s' % e.name)
    b = name_u.ljust(64, b'\x00')
    b += struct.pack('<H', len(name_u))
    b += struct.pack('<B', e.etype)
    b += struct.pack('<B', 1)                # black
    b += struct.pack('<I', e.left)
    b += struct.pack('<I', e.right)
    b += struct.pack('<I', e.child)
    b += b'\x00' * 16                        # CLSID
    b += struct.pack('<I', 0)                # state
    b += b'\x00' * 16                        # times
    b += struct.pack('<I', e.start if not e.mini else e.start)
    size = len(e.data)
    if e.etype == 5:
        size = e.mini_size
    b += struct.pack('<I', size)
    b += struct.pack('<I', 0)
    assert len(b) == 128
    return b


# ---------------------------------------------------------------------------
# Project assembly
# ---------------------------------------------------------------------------

_STD_REFS = [
    ('VBA',
     '*\\G{000204EF-0000-0000-C000-000000000046}#4.1#0#C:\\Program Files\\Common Files\\'
     'Microsoft Shared\\VBA\\VBA6\\VBE6.DLL#Visual Basic for Applications'),
    ('Excel',
     '*\\G{00020813-0000-0000-C000-000000000046}#1.9#0#C:\\Program Files\\Microsoft Office\\'
     'Office12\\EXCEL.EXE#Microsoft Excel 12.0 Object Library'),
    ('Office',
     '*\\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#C:\\Program Files\\Common Files\\'
     'Microsoft Shared\\OFFICE12\\MSO.DLL#Microsoft Office 12.0 Object Library'),
    ('stdole',
     '*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#'
     'OLE Automation'),
]


def build_vba_project(module_sources):
    """module_sources: list of (name, kind, source_text) where kind in
    ('std', 'doc'). Returns vbaProject.bin bytes."""
    cp = 1252
    modules = []
    streams = {}
    for name, kind, src in module_sources:
        text = src.replace('\r\n', '\n').replace('\r', '\n')
        lines = []
        if kind == 'std':
            lines.append('Attribute VB_Name = "%s"' % name)
        else:
            lines.extend([
                'Attribute VB_Name = "%s"' % name,
                'Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"',
                'Attribute VB_GlobalNameSpace = False',
                'Attribute VB_Creatable = False',
                'Attribute VB_PredeclaredId = True',
                'Attribute VB_Exposed = True',
                'Attribute VB_TemplateDerived = False',
                'Attribute VB_Customizable = True',
            ])
        if text and not text.endswith('\n'):
            text += '\n'
        lines.append(text.rstrip('\n'))
        source = '\r\n'.join(lines) + '\r\n'
        data = source.encode('cp1252', errors='replace')
        streams[name] = compress_stream(data)
        modules.append({'name': name, 'type': kind})

    dir_plain = build_dir_stream(cp, 'VBAProject', modules, _STD_REFS)
    dir_comp = compress_stream(dir_plain)

    # PROJECT stream
    proj = []
    proj.append('ID="{9F1B6C52-3F1A-4E2B-9C7D-1A2B3C4D5E6F}"')
    for name, kind, _ in module_sources:
        if kind == 'doc':
            proj.append('Document=%s/&H00000000' % name)
    for name, kind, _ in module_sources:
        if kind == 'std':
            proj.append('Module=%s' % name)
    proj.append('HelpFile=""')
    proj.append('Name="VBAProject"')
    proj.append('HelpContextID="0"')
    proj.append('VersionCompatible32="393222000"')
    proj.append('CMG="F4F1F2F5F4F1F2F5F4F1F2F5"')
    proj.append('DPB="9492939496929394969293949692939496"')
    proj.append('GC="1618171A1918171A19"')
    proj.append('')
    proj.append('[Host Extender Info]')
    proj.append('&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000')
    proj.append('')
    proj.append('[Workspace]')
    for name, kind, _ in module_sources:
        if kind == 'std':
            proj.append('%s=0, 0, 0, 0, C' % name)
    proj_bytes = ('\r\n'.join(proj) + '\r\n').encode('cp1252')

    # PROJECTwm
    wm = bytearray()
    for name, kind, _ in module_sources:
        wm.extend(name.encode('cp1252'))
        wm.extend(b'\x00')
        wm.extend(name.encode('utf-16-le'))
        wm.extend(b'\x00\x00')
    wm.extend(b'\x00\x00')
    wm_bytes = bytes(wm)

    vba_project = b'\xCC\x61\xFF\xFF\x00\x00\x00'

    root = Entry('Root Entry', 5)
    vba = Entry('VBA', 1)
    root.children.append(vba)
    vba.children.append(Entry('_VBA_PROJECT', 2, vba_project))
    vba.children.append(Entry('dir', 2, dir_comp))
    for name, kind, _ in module_sources:
        vba.children.append(Entry(name, 2, streams[name]))
    root.children.append(Entry('PROJECT', 2, proj_bytes))
    root.children.append(Entry('PROJECTwm', 2, wm_bytes))

    return build_cfb(root)
