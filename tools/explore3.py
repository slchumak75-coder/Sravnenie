import olefile, struct, zlib, collections, hashlib
wb = olefile.OleFileIO('Оберег Торг октябрь 1 (1).xls').openstream('Workbook').read()
recs = []
pos = 0
while pos + 4 <= len(wb):
    t, l = struct.unpack_from('<HH', wb, pos)
    recs.append((pos, t, l))
    pos += 4 + l

# DggContainer Escher scan across whole workbook
def esch(buf, start=0):
    p = start
    while p + 8 <= len(buf):
        vi, typ, ln = struct.unpack_from('<HHI', buf, p)
        yield (p, vi & 0xF, (vi>>4)&0xFFF, typ, ln, buf[p+8:p+8+ln])
        p += 8 + ln

dgg = None
for off,t,l in recs:
    if t == 0x00EB: dgg = (off, l)
group = wb[dgg[0]+4:dgg[0]+4+dgg[1]]
for p, ver, inst, typ, ln, pay in esch(group):
    print('DGG rec at', p, 'type', hex(typ), 'len', ln)
    if typ == 0xF001:
        for p2, ver2, inst2, typ2, ln2, pay2 in esch(pay):
            uid = pay2[4:20]; size = struct.unpack_from('<I', pay2, 20)[0]
            cbName = pay2[33]
            print(' BSE', hex(typ2), 'size', size, 'cbName', cbName, 'uid', uid.hex()[:16])
            rest = pay2[36 + (cbName*2 if cbName else 0):]
            print('  rest head', rest[:16].hex())

# PIL? Try to find image streams by scanning Escher Container Type in MSODRAWING records
# Actually: check if F007 appears anywhere else
for off,t,l in recs:
    if t in (0x00EC, 0x00EB):
        buf = wb[off+4:off+4+l]
        i = buf.find(struct.pack('<HHI', 0x0000, 0xF007, 0)[:2])
        # scan for F007
        j = 0
        while True:
            k = buf.find(b'\x07\xf0', j)
            if k < 0 or k < 6: break
            ver_inst = struct.unpack_from('<H', buf, k-8)[0]
            ln = struct.unpack_from('<I', buf, k-4)[0]
            print('CANDIDATE F007 at rec', hex(t), 'off', k, 'ver', ver_inst&0xF, 'len', ln)
            j = k + 2
