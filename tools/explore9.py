import olefile, struct
wb = olefile.OleFileIO('Оберег Торг октябрь 1 (1).xls').openstream('Workbook').read()
i = wb.find(b'\xff\xd8\xff')
print('jfif at', i)
for k in range(i-30, i+8, 1):
    print(k, hex(wb[k]))
# check PNG positions and their preceding bytes
j = wb.find(b'\x89PNG')
print('png at', j, 'prev', wb[j-40:j].hex())
