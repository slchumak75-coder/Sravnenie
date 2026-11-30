"""Extract pictures from the Obreg .xls by decoding the BIFF8 drawing layer.
Produces images + mapping (sheet, row, col) -> image file."""
import olefile, struct, json, os, sys, collections

path = sys.argv[1] if len(sys.argv) > 1 else 'Оберег Торг октябрь 1 (1).xls'
out_dir = sys.argv[2] if len(sys.argv) > 2 else '/tmp/obreg_img'
os.makedirs(out_dir, exist_ok=True)
wb = olefile.OleFileIO(path).openstream('Workbook').read()

recs = []
pos = 0
while pos + 4 <= len(wb):
    t, l = struct.unpack_from('<HH', wb, pos)
    recs.append([pos, t, l])
    pos += 4 + l

def payload(rec):
    return wb[rec[0]+4:rec[0]+4+rec[2]]

# --- merge MSODRAWING + CONTINUE into drawing streams ---
blocks = []          # (start_record_index, bytes)
i = 0
while i < len(recs):
    if recs[i][1] == 0x00EC:
        data = bytearray(payload(recs[i])); j = i+1
        while j < len(recs) and recs[j][1] == 0x003C:
            data += payload(recs[j]); j += 1
        blocks.append((i, bytes(data))); i = j
    else:
        i += 1
print('drawing blocks', len(blocks), 'bytes', sum(len(b[1]) for b in blocks))

def esch(buf, a, b):
    p = a
    while p + 8 <= b:
        vi, typ, ln = struct.unpack_from('<HHI', buf, p)
        yield (p, vi & 0xF, (vi >> 4) & 0xFFF, typ, ln, p+8, min(p+8+ln, b))
        p += 8 + ln

# --- group container: MSODRAWINGGROUP payload + following CONTINUE records ---
gi = next(k for k, r in enumerate(recs) if r[1] == 0x00EB)
group = bytearray(payload(recs[gi])); j = gi+1
while j < len(recs) and recs[j][1] == 0x003C:
    group += payload(recs[j]); j += 1
group = bytes(group)
print('group container bytes', len(group))

def walk_escher(buf, a, b):
    for (p, ver, inst, typ, ln, s, e) in esch(buf, a, b):
        yield (p, ver, inst, typ, ln, s, e)

bse = []
uid_to_img = {}
uid_to_size = {}
# BStoreContainer = F001, children are FBSE = F007
def find_bstore(buf):
    st = [(0, len(buf))]
    while st:
        a, b = st.pop(0)
        for (p, ver, inst, typ, ln, s, e) in walk_escher(buf, a, b):
            if typ == 0xF001:
                return (s, e)
            if typ == 0xF000:
                st.append((s, e))
    return None
bs = find_bstore(group)
print('bstore', bs)
if bs:
    for (p, ver, inst, typ, ln, s, e) in walk_escher(group, bs[0], bs[1]):
        if typ != 0xF007:
            continue
        pay2 = group[s:e]
        uid = pay2[2:18]
        size = struct.unpack_from('<I', pay2, 18)[0]
        cbName = pay2[32]
        rest = pay2[33 + cbName + (1 if cbName % 2 else 0):]
        rvi, rtyp, rlen = struct.unpack_from('<HHI', rest, 0)
        blip = rest[8:8+rlen]
        ext = {0x46A: 'emf', 0x3D4: 'wmf', 0x216: 'wmf', 0x7A8: 'jpg', 0x7A9: 'png', 0x6E2: 'jpg', 0x6E3: 'png'}.get(rtyp)
        if not ext:
            ext = 'jpg' if blip[:3] == b'\xff\xd8\xff' else ('png' if blip[:4] == b'\x89PNG' else 'bin')
        fn = f'{out_dir}/{len(uid_to_img):04d}.{ext}'
        open(fn, 'wb').write(blip)
        uid_to_img[uid.hex()] = fn
        uid_to_size[uid.hex()] = size
        bse.append((uid.hex(), size, rtyp, ext))
print('BSE count', len(bse), 'exts', collections.Counter(b[3] for b in bse))
json.dump({'uid_to_img': uid_to_img, 'bse': bse}, open(out_dir+'/bse.json', 'w'))

# --- MSODRAWING blocks: associate records range [start_rec, end_rec) with BLIP ids ---
msd_blocks = []  # (first_rec_index, last_rec_index_exclusive, bytes)
i = 0
while i < len(recs):
    if recs[i][1] == 0x00EC:
        data = bytearray(payload(recs[i])); j = i+1
        while j < len(recs) and recs[j][1] == 0x003C:
            data += payload(recs[j]); j += 1
        msd_blocks.append((i, j, bytes(data))); i = j
    else:
        i += 1

# collect client anchors per block and BSE refs per block (ordered)
def iter_all(buf, a, b):
    for (p, ver, inst, typ, ln, s, e) in esch(buf, a, b):
        yield (p, ver, inst, typ, ln, s, e)
        if (ver & 0xF) == 0xF and typ in (0xF000, 0xF001, 0xF002, 0xF003, 0xF004, 0xF005, 0xF006):
            yield from iter_all(buf, s, e)

blocks_info = []
for (ri, rj, data) in msd_blocks:
    anchors = []   # (spid, x1,y1,x2,y2)
    sp_children = []
    allrecs = list(iter_all(data, 0, len(data)))
    # ClientAnchor belongs to the sp; walk in order tracking current spContainer
    cur = None
    for (p, ver, inst, typ, ln, s, e) in allrecs:
        if typ == 0xF003:
            cur = {'anchor': None, 'spid': None, 'fopts': {}, 'fbse': None}
            sp_children.append(cur)
        elif typ == 0xF010 and cur is not None and ln >= 8:
            cur['spid'] = struct.unpack_from('<I', data, s+4)[0]
        elif typ == 0xF00B and cur is not None and ln >= 6:
            n = ln // 6
            for k in range(n):
                opid, oval = struct.unpack_from('<HI', data, s + k*6)
                if opid == 0x0104: cur['fopts']['blip'] = oval
        elif typ == 0xF00A and cur is not None and ln >= 16:
            cur['anchor'] = struct.unpack_from('<8h', data, s)
        elif typ == 0xF007 and cur is not None:
            cur['fbse'] = data[s+2:s+18].hex()
    blocks_info.append((ri, rj, sp_children))

total_img_shapes = sum(1 for b in blocks_info for s in b[2] if s.get('fopts', {}).get('blip') is not None)
print('image shapes across blocks', total_img_shapes)
print('sample', blocks_info[0][2][:2] if blocks_info else None)
json.dump([[ri, rj, s] for ri, rj, sp in blocks_info for s in sp], open(out_dir+'/shapes.json','w'), default=str)
