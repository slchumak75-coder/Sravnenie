import olefile, struct
wb = olefile.OleFileIO('Оберег Торг октябрь 1 (1).xls').openstream('Workbook').read()
recs = []
pos = 0
while pos + 4 <= len(wb):
    t, l = struct.unpack_from('<HH', wb, pos)
    recs.append((pos, t, l)); pos += 4 + l
# find record containing 234763
import bisect
starts=[r[0] for r in recs]
i = bisect.bisect_right(starts, 234763)-1
print('record', recs[i], 'rel', 234763-recs[i][0])
# where in that record does the anchor data end / where does drawing data start? Check record start bytes
off,t,l = recs[i]
print('record header bytes', wb[off:off+8].hex(), 'len', l)
