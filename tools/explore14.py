import olefile, struct, re
wb = olefile.OleFileIO('Оберег Торг октябрь 1 (1).xls').openstream('Workbook').read()
recs = []
pos = 0
while pos + 4 <= len(wb):
    t, l = struct.unpack_from('<HH', wb, pos)
    recs.append((pos, t, l)); pos += 4 + l
i0 = next(k for k,r in enumerate(recs) if r[1]==0xeb)
stream = bytearray(); k = i0
while k < len(recs) and recs[k][1] in (0xeb, 0x3c):
    off,t,l = recs[k]; stream += wb[off+4:off+4+l]; k += 1
stream = bytes(stream)
p = stream.find(b'\xff\xd8\xff\xe0')
print('jpeg at', p)
print('context -80..+16:', stream[p-80:p+16].hex(' '))
# and a png
q = stream.find(b'\x89PNG\r\n\x1a\n')
print('png at', q)
print('context -80..+16:', stream[q-80:q+16].hex(' '))
