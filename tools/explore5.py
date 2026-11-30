import olefile, struct
wb = olefile.OleFileIO('Оберег Торг октябрь 1 (1).xls').openstream('Workbook').read()
recs = []
pos = 0
while pos + 4 <= len(wb):
    t, l = struct.unpack_from('<HH', wb, pos)
    recs.append((pos, t, l))
    pos += 4 + l
first = wb.find(b'\xff\xd8\xff')
import bisect
starts = [r[0] for r in recs]
i = bisect.bisect_right(starts, first) - 1
for k in range(max(0,i-8), min(len(recs), i+4)):
    off,t,l = recs[k]
    print(k, 'off', off, 'type', hex(t), 'len', l)
print('target', first)
# Are those 0x3C records part of a run after some big type? print type histogram of blocks of contiguous 0x3C
from collections import Counter
print(Counter(hex(t) for o,t,l in recs).most_common(15))
