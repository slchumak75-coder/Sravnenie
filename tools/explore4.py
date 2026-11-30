import olefile, struct, collections
wb = olefile.OleFileIO('Оберег Торг октябрь 1 (1).xls').openstream('Workbook').read()
recs = []
pos = 0
while pos + 4 <= len(wb):
    t, l = struct.unpack_from('<HH', wb, pos)
    recs.append((pos, t, l))
    pos += 4 + l
groups = [(o,l) for o,t,l in recs if t == 0x00EB]
print('MSODRAWINGGROUP recs', groups)
group = wb[groups[0][0]+4:groups[0][0]+4+groups[0][1]]

def esch(buf, start=0, end=None):
    p = start
    end = len(buf) if end is None else end
    while p + 8 <= end:
        vi, typ, ln = struct.unpack_from('<HHI', buf, p)
        yield (p, vi & 0xF, (vi>>4)&0xFFF, typ, ln, p+8, p+8+ln)
        p += 8 + ln

def walk(a, b, depth=0):
    for (p, ver, inst, typ, ln, s, e) in esch(group, a, b):
        print('  '*depth, 'rec', hex(typ), 'ver', ver, 'inst', inst, 'len', ln, 'at', p)
        if typ in (0xF000, 0xF001, 0xF002, 0xF003, 0xF004, 0xF005):
            walk(s, e, depth+1)
walk(0, len(group))
