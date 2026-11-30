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
print('bytes at 19128:', group[19128:19180].hex())
# walk F001 children
q = 19136
count = 0
while q + 8 <= len(group) and count < 5:
    vi, typ, ln = struct.unpack_from('<HHI', group, q)
    print('rec at', q, 'type', hex(typ), 'ver', vi & 0xf, 'inst', (vi>>4)&0xfff, 'len', ln)
    if typ != 0xF007: break
    pay2 = group[q+8:q+8+ln]
    print('  bse btWin32', pay2[0], 'btMac', pay2[1], 'uid', pay2[2:18].hex(), 'size', struct.unpack_from('<I', pay2, 18)[0], 'cref', struct.unpack_from('<I', pay2, 22)[0], 'foDelay', struct.unpack_from('<I', pay2, 26)[0], 'unused', pay2[30:32].hex(), 'cbName', pay2[32], 'name', pay2[33:33+pay2[32]])
    hdr = 33 + pay2[32] + (1 if pay2[32] % 2 else 0)
    rest = pay2[hdr:]
    rvi, rtyp, rln = struct.unpack_from('<HHI', rest, 0)
    print('  blip type', hex(rtyp), 'len', rln, 'sig', rest[8:11], 'rest hdr len', hdr)
    q += 8 + ln
    count += 1
