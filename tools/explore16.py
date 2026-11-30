import olefile, struct
wb = olefile.OleFileIO('Оберег Торг октябрь 1 (1).xls').openstream('Workbook').read()
recs = []
pos = 0
while pos + 4 <= len(wb):
    t, l = struct.unpack_from('<HH', wb, pos)
    recs.append((pos, t, l)); pos += 4 + l
# print records 5760..5790 to see context
for k in range(5758, 5790):
    off,t,l = recs[k]
    print(k, 'type', hex(t), 'len', l, wb[off+4:off+28].hex(' '))
