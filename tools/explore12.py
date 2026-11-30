import olefile, struct
wb = olefile.OleFileIO('Оберег Торг октябрь 1 (1).xls').openstream('Workbook').read()
M = 0x36363636
import zlib
# find a 0x3c record whose payload contains what looks like zlib at start
# unpack each record type 0x3c payload (8224) into 8224-byte blocks
recs = []
pos = 0
while pos + 4 <= len(wb):
    t, l = struct.unpack_from('<HH', wb, pos)
    recs.append((pos, t, l)); pos += 4 + l
cont = [r for r in recs if r[1]==0x3c or r[1]==0xeb]
i0 = next(k for k,r in enumerate(recs) if r[1]==0xeb)
# Build stream: concat all payloads of 0xeb and following 0x3c until another record type
stream = bytearray()
k = i0
while k < len(recs) and recs[k][1] in (0xeb, 0x3c):
    off,t,l = recs[k]; stream += wb[off+4:off+4+l]; k += 1
print('stream len', len(stream))
# Try to reverse-engineer: find JFIF offset within stream; then check bytes before it for zlib header
jf = stream.find(b'\xff\xd8\xff')
print('jfif at', jf, 'prev 16:', stream[jf-16:jf].hex())
print('around start', stream[:32].hex())
# Check if stream looks zlib-compressed: try decompress from 0
try:
    print('zlib from 2:', len(zlib.decompress(stream[2:5*1024*1024])))
except Exception as e:
    print('no zlib', e)
# maybe RC4 with key = some bytes. Let's check MS Office RC4 encryption of drawings: 
# Actually BIFF8 supports "pictures stored in ObProj"? Let's test if the stream is encrypted with the standard
# Office binary document RC4 CryptoAPI header - search for EncryptionInfo? Not present.
# Try XOR with fixed masks
for mask in (0x00,):
    pass
