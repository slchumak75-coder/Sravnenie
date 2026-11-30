import olefile, struct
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
# find all JFIF and PNG SOI positions
import re
pos_j = [m.start() for m in re.finditer(b'\xff\xd8\xff\xe0', stream.to_bytes() if hasattr(stream,'to_bytes') else bytes(stream))]
pos_p = [m.start() for m in re.finditer(b'\x89PNG\r\n\x1a\n', bytes(stream))]
print('jpeg starts', len(pos_j), 'png starts', len(pos_p))
print('first jpeg', pos_j[:3], 'first png', pos_p[:3])
# reverse-engineer the per-image header by peeking before each jpeg start
for p in pos_j[:3]:
    print('before jpeg', p, bytes(stream[p-24:p]).hex())
# Try LibreOffice's "raw" JPEG headers: 
# Office 97 stores JPEG as: BSE header + [1byte?]. Let's see the distance between consecutive jpeg starts to detect a fixed prefix
