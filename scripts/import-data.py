"""Extract only the two card fields from the registration workbook."""
import json
import pathlib
import xml.etree.ElementTree as ET
import zipfile

ROOT = pathlib.Path(__file__).resolve().parents[1]
source = ROOT / 'data_santri_20260926_085522.xlsx'
ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
with zipfile.ZipFile(source) as archive:
    strings = []
    if 'xl/sharedStrings.xml' in archive.namelist():
        strings = [''.join(t.text or '' for t in s.findall('.//m:t', ns)) for s in ET.fromstring(archive.read('xl/sharedStrings.xml')).findall('m:si', ns)]
    rows = ET.fromstring(archive.read('xl/worksheets/sheet1.xml')).findall('m:sheetData/m:row', ns)
    participants = []
    for row in rows[1:]:
        fields = {}
        for cell in row:
            column = ''.join(c for c in cell.get('r', '') if c.isalpha())
            if column not in ('A', 'B'):
                continue
            value = cell.find('m:v', ns)
            text = value.text if value is not None else ''.join(t.text or '' for t in cell.findall('.//m:t', ns))
            if cell.get('t') == 's':
                text = strings[int(text)]
            fields[column] = ' '.join((text or '').split())
        if not fields.get('A') and not fields.get('B'):
            continue
        if not fields.get('A') or not fields.get('B'):
            raise ValueError(f'Incomplete participant at row {row.get("r")}')
        participants.append({'number': fields['A'], 'name': fields['B']})
    if len({p['number'] for p in participants}) != len(participants):
        raise ValueError('Duplicate registration number')
    (ROOT / 'assets/participants.json').write_text(json.dumps(participants, ensure_ascii=False, indent=2) + '\n')
    print(f'Imported {len(participants)} participants')
