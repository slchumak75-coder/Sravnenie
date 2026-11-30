import olefile, struct
wb = olefile.OleFileIO('Оберег Торг октябрь 1 (1).xls').openstream('Workbook').read()
recs = []
pos = 0
while pos + 4 <= len(wb):
    t, l = struct.unpack_from('<HH', wb, pos)
    recs.append([pos, t, l]); pos += 4 + l
gi = next(k for k, r in enumerate(recs) if r[1] == 0x00EB)
def pay(r): return wb[r[0]+4:r[0]+4+r[2]]
group = bytearray(pay(recs[gi])); j = gi+1
while j < len(recs) and recs[j][1] == 0x003C:
    group += pay(recs[j]); j += 1
group = bytes(group)
print('group len', len(group))
# read DggContainer header
def rd(p):
    vi, typ, ln = struct.unpack_from('<HHI', group, p)
    return vi & 0xF, (vi>>4)&0xFFF, typ, ln
p = 0
ver, inst, typ, ln = rd(p)
print('root', hex(typ), 'ver', ver, 'inst', inst, 'len', ln)
q = p + 8
while q < p + 8 + ln:
    ver, inst, typ, ln2 = rd(q)
    print(' child', hex(typ), 'ver', ver, 'inst', inst, 'len', ln2, 'at', q)
    if typ == 0xF001:
        r = q + 8
        while r < q + 8 + ln2:
            ver2, inst2, typ2, ln3 = rd(r)
            pay2 = group[r+8:r+8+ln3]
            print('   BSE', hex(typ2), 'len', ln3, 'uid', pay2[4:20].hex()[:12], 'size', struct.unpack_from('<I', pay2, 20)[0] if len(pay2)>24 else '?')
            if typ2 == 0xF007:
                cbName = pay2[33] if len(pay2) > 33 else 0
                rest = pay2[36 + (cbName*2 if cbName else 0):]
                if len(rest) >= 8:
                    rver, rinst, rtyp, rlen = struct.unpack_from('<HHI', rest, 0)
                    print('      blip type', hex(rtyp), 'len', rlen, 'sig', rest[8:11])
            r += 8 + ln3
    q += 8 + ln2
