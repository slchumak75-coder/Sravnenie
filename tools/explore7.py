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
p = group.find(b'\x07\xf0') - 6
vi, typ, ln = struct.unpack_from('<HHI', group, p)
print('BSE at', p, hex(typ), ln)
pay2 = group[p+8:p+8+ln]
print('first 40 bytes of BSE:', pay2[:40].hex())
print('btWin32, btMacOS, uid, tag', pay2[0], pay2[1], pay2[2:18].hex())
print('size', struct.unpack_from('<I', pay2, 18)[0])
print('cref', struct.unpack_from('<I', pay2, 22)[0])
print('fodelay', struct.unpack_from('<I', pay2, 26)[0])
cb = pay2[32]; print('cbname', cb, 'name', pay2[33:33+cb] if cb else b'')
rest = pay2[33 + cb + (1 if cb else 0):]
print('rest head', rest[:16].hex(), 'len', len(rest))
rvi, rtyp, rln = struct.unpack_from('<HHI', rest, 0)
print('blip rec type', hex(rtyp), 'inst', (rvi>>4)&0xFFF, 'ver', rvi & 0xF, 'len', rln, 'sig', rest[8:11])
