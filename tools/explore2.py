import olefile, struct
wb = olefile.OleFileIO('Оберег Торг октябрь 1 (1).xls').openstream('Workbook').read()
# build record index
recs = []
pos = 0
while pos + 4 <= len(wb):
    t, l = struct.unpack_from('<HH', wb, pos)
    recs.append((pos, t, l))
    pos += 4 + l
import bisect
starts = [r[0] for r in recs]
def rec_at(off):
    i = bisect.bisect_right(starts, off) - 1
    return recs[i], off - recs[i][0]
first = wb.find(b'\xff\xd8\xff')
print('first JFIF at', first, 'record', rec_at(first))
# how many JFIF inside MSODRAWING?
import collections
cnt = collections.Counter()
i = 0
while True:
    j = wb.find(b'\xff\xd8\xff', i)
    if j < 0: break
    r, rel = rec_at(j)
    cnt[(hex(r[1]),)] += 1
    i = j + 3
print(cnt.most_common(10))
# check a MSODRAWING record content around a JFIF
r, rel = rec_at(first)
buf = wb[r[0]:r[0]+4+r[2]]
print('rec type', hex(r[1]), 'len', r[2], 'rel', rel)
print('head', buf[:64].hex())
