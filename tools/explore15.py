import olefile, struct
wb = olefile.OleFileIO('Оберег Торг октябрь 1 (1).xls').openstream('Workbook').read()
recs = []
pos = 0
while pos + 4 <= len(wb):
    t, l = struct.unpack_from('<HH', wb, pos)
    recs.append((pos, t, l)); pos += 4 + l
# find first few 0xEC records and dump
n = 0
for k, (off, t, l) in enumerate(recs):
    if t == 0x00EC:
        data = wb[off+4:off+4+l]
        print('--- MSODRAWING rec', k, 'at', off, 'len', l, 'head', data[:32].hex(' '))
        n += 1
        if n >= 3: break
# for the first block parse top-level with ver/inst
off, t, l = next((o,t,l) for o,t,l in recs if t == 0xEC)
data = wb[off+4:off+4+l]
p = 0
while p + 8 <= len(data):
    vi, typ, ln = struct.unpack_from('<HHI', data, p)
    print('  rec type', hex(typ), 'ver', vi & 0xF, 'inst', (vi>>4)&0xFFF, 'len', ln)
    p += 8 + ln
