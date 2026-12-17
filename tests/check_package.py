"""Inspect the shipped .xlsm using openpyxl, olefile and oletools (no macros run)."""
import csv
import io
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile
import olefile
from oletools.olevba import VBA_Parser
from openpyxl import load_workbook

root = Path(__file__).resolve().parents[1]
path = root / 'Clinic-Desk.xlsm'
W = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
with ZipFile(path) as z:
    assert z.testzip() is None
    names = z.namelist()
    assert not any('externallink' in f.lower() or 'connections' in f.lower() for f in names)
    assert b'application/vnd.ms-excel.sheet.macroEnabled.main+xml' in z.read('[Content_Types].xml')
    assert b'relationships/vbaProject' in z.read('xl/_rels/workbook.xml.rels')
    assert ET.fromstring(z.read('xl/workbook.xml')).find(W+'workbookPr').get('codeName') == 'ThisWorkbook'
    for i in range(1, 11):
        xml = ET.fromstring(z.read(f'xl/worksheets/sheet{i}.xml'))
        assert xml.find(W+'sheetPr').get('codeName') == f'Sheet{i}'
        assert b'TargetMode="External"' not in z.read(f'xl/worksheets/sheet{i}.xml')
    with olefile.OleFileIO(io.BytesIO(z.read('xl/vbaProject.bin'))) as ole:
        assert ole.exists(['frmDesk', 'f']) and ole.exists(['frmDesk', 'o']) and ole.exists(['VBA', 'frmDesk'])
        persisted = ole.openstream(['frmDesk','f']).read()
        with (root/'src/form-layout.csv').open(newline='') as layout:
            rows = list(csv.DictReader(layout))
        for row in rows:
            name = row['Name']
            assert name.encode('ascii') in persisted or name.encode('utf-16le') in persisted, name
        print(f'PASS: XLSM relationship, 10 worksheet host identities and {len(rows)} embedded form controls')

parser = VBA_Parser(str(path))
try:
    sources = {module.lower(): code for _, _, module, code in parser.extract_macros()}
finally:
    parser.close()
normalize = lambda s: '\n'.join(x.rstrip() for x in s.splitlines() if not x.startswith('Attribute ')).strip()
for module, disk in [('clinicstore.bas','src/ClinicStore.bas'),('frmdesk.frm','src/frmDesk.code.txt')]:
    assert normalize(sources[module]) == normalize((root/disk).read_text()), module
assert len(sources) == 13, list(sources)
print('PASS: both embedded VBA code modules match the source; no test module shipped')

seed = load_workbook(root/'Clinic-Desk-Preview.xlsx', read_only=True)
packed = load_workbook(path, read_only=True)
try:
    assert seed.sheetnames == packed.sheetnames
    for name in seed.sheetnames:
        a, b = seed[name], packed[name]
        assert list(a.values) == list(b.values), name
    assert len(list(packed['Patients'].values)) == 25
    assert len(list(packed['Appointments'].values)) == 20
finally:
    seed.close()
    packed.close()
print('PASS: workbook values and formulas match the macro-free seed')
