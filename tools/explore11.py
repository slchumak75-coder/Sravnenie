import olefile, struct
wb = olefile.OleFileIO('Оберег Торг октябрь 1 (1).xls').openstream('Workbook').read()
recs = []
pos = 0
while pos + 4 <= len(wb):
    t, l = struct.unpack_from('<HH', wb, pos)
    recs.append((pos, t, l)); pos += 4 + l
# find record containing first JFIF
import bisect
first = wb.find(b'\xff\xd8\xff')
starts=[r[0] for r in recs]
i = bisect.bisect_right(starts, first)-1
print('first image record idx', i, recs[i], 'rel', first-recs[i][0])
for k in range(i-10, i+4):
    off,t,l = recs[k]
    print(k, 'type', hex(t), 'len', l, 'head', wb[off+4:off+12].hex())
