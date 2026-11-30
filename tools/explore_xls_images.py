import olefile, struct, sys, collections

f = 'Оберег Торг октябрь 1 (1).xls'
ole = olefile.OleFileIO(f)
print('streams:', [s for s in ole.listdir()])
wb = ole.openstream('Workbook').read()
print('workbook size', len(wb))

# iterate BIFF records
recs = collections.Counter()
pos = 0
containers = {}
while pos + 4 <= len(wb):
    t, l = struct.unpack_from('<HH', wb, pos)
    recs[t] += 1
    if t in (0x00EB, 0x00EC):  # MSODRAWINGGROUP / MSODRAWING
        containers.setdefault(t, []).append((pos, l))
    pos += 4 + l
print('total records', sum(recs.values()))
print('MSG', containers.get(0x00EB), 'MSD count', len(containers.get(0x00EC, [])))
print('BOUNDSHEET count', recs[0x0085])

# parse Escher in MSODRAWINGGROUP
def esch_records(buf):
    pos = 0
    while pos + 8 <= len(buf):
        ver_inst, typ, ln = struct.unpack_from('<HHI', buf, pos)
        payload = buf[pos+8:pos+8+ln]
        yield ver_inst & 0x0F, (ver_inst >> 4) & 0xFFF, typ, payload
        pos += 8 + ln

start, ln = containers[0x00EB][0]
group = wb[start+4:start+4+ln]
print('group len', ln)
types = collections.Counter()
blips = []
def walk(buf, depth=0):
    for ver, inst, typ, payload in esch_records(buf):
        types[typ] += 1
        if typ == 0xF000:  # DggContainer
            walk(payload, depth+1)
        elif typ == 0xF001:  # BstoreContainer
            walk(payload, depth+1)
        elif typ == 0xF007:  # BSE
            uid = payload[4:20]
            btWin32, btMacOS = payload[0], payload[1]
            size = struct.unpack_from('<I', payload, 20)[0]
            cRef = struct.unpack_from('<I', payload, 24)[0]
            foDelay = struct.unpack_from('<I', payload, 28)[0]
            cbName = payload[33]
            hdr = 36 + (cbName*2 if cbName else 0)
            rest = payload[hdr:]
            # rest contains BLIP record
            rver, rinst, rtyp, rlen = struct.unpack_from('<HHI', rest, 0)
            blips.append((btWin32, size, cRef, rtyp, rlen, rest[8:8+8]))
walk(group)
print('escher types', dict(types))
print('blips found', len(blips))
print('sample', blips[:5])
print('signatures', collections.Counter(b[5][:3] for b in blips))
