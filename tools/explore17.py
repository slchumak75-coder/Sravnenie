import olefile, struct
wb = olefile.OleFileIO('Оберег Торг октябрь 1 (1).xls').openstream('Workbook').read()
recs=[]; pos=0
while pos+4<=len(wb):
    t,l=struct.unpack_from('<HH',wb,pos); recs.append((pos,t,l)); pos+=4+l
gi=next(k for k,r in enumerate(recs) if r[1]==0xeb)
def pay(r): return wb[r[0]+4:r[0]+4+r[2]]
group=bytearray(pay(recs[gi])); j=gi+1
while j<len(recs) and recs[j][1]==0x3c:
    group+=pay(recs[j]); j+=1
group=bytes(group)
Q=19136
for q in (Q, Q+15498+8):
    vi,typ,ln=struct.unpack_from('<HHI',group,q)
    p2=group[q+8:q+8+ln]
    print('--- BSE',q,'len',ln,'inst',(vi>>4)&0xfff)
    print('  bt',p2[0],'uid',p2[2:18].hex(),'size',struct.unpack_from('<I',p2,18)[0],'cref',struct.unpack_from('<I',p2,22)[0],'delay',struct.unpack_from('<I',p2,26)[0])
    cb=p2[32]; print('  cbName',cb)
    rest=p2[33+cb+(1 if cb%2 else 0):]
    print('  rest head', rest[:20].hex(' '), 'len', len(rest))
    if len(rest)>=8:
        rvi,rtyp,rln=struct.unpack_from('<HHI',rest,0)
        print('  blip typ',hex(rtyp),'ver',rvi&0xf,'inst',(rvi>>4)&0xfff,'len',rln, 'sig', rest[8:14])
