# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Validate the saved chart, slide and embedded worksheet in both editions."""
from collections import Counter
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import sys
from zipfile import ZipFile
from lxml import etree as xml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from schema_archives import Schemas

out, installed, alternate = map(Path, sys.argv[1:])
schemas = Schemas(installed, alternate, 'T')

# For the supplemental ISO worksheet check only, resolve the missing xml
# import and the two Boolean defaults on unsigned fields in memory.
iso = schemas.profiles['I'][1]
sheet = iso['sml.xsd']
assert b'ref="xml:space"' in sheet
assert b'namespace="http://www.w3.org/XML/1998/namespace"' not in sheet
for name, kind, old, new in [('numFmtId', 'ST_NumFmtId', 'true', '1'),
                             ('readingOrder', 'xsd:unsignedInt', 'false', '0')]:
    prefix = f'name="{name}" type="{kind}" use="optional" default="'.encode()
    assert sheet.count(prefix + old.encode()) == 1
    sheet = sheet.replace(prefix + old.encode(), prefix + new.encode())
iso['sml.xsd'] = sheet.replace(
    b'<xsd:import ', b'<xsd:import namespace="http://www.w3.org/XML/1998/namespace" schemaLocation="xml.xsd"/>\n  <xsd:import ', 1)
validators = {(e, key): schemas.compile(e, key + '.xsd')[1] for e in 'EI' for key in ('dml-chart','pml','sml')}
report = json.loads((out/'charts.json').read_text())
copies = [row for row in report['dispatch'] if 'file' in row]
copies.extend(row[stage] for row in report['cases'] for stage in ('firstSave','reedited'))
assert len(copies) == len({row['file'] for row in copies}) == 34
counts = Counter()
for row in copies:
    raw = (out/row['file']).read_bytes()
    assert sha256(raw).hexdigest() == row['sha256']
    with ZipFile(BytesIO(raw)) as pkg, ZipFile(BytesIO(pkg.read(row['workbook']))) as book:
        parts = {'dml-chart':pkg.read(row['chart']), 'pml':pkg.read(row['slide']),
                 'sml':book.read('xl/worksheets/sheet1.xml')}
    assert sha256(parts['dml-chart']).hexdigest() == row['chartSHA256']
    assert sha256(parts['sml']).hexdigest() == row['sheetSHA256']
    for (edition,key), validator in validators.items():
        validator.assertValid(xml.fromstring(parts[key],xml.XMLParser(no_network=True, resolve_entities=False)))
        counts['IT-supplemental-worksheet' if (edition,key)==('I','sml') else edition+'T'] += 1

result = dict(archives=schemas.archives, checks=counts, files=len(copies))
(out/'chart-schemas.json').write_text(json.dumps(result, indent=2)+'\n')
print('Validated',len(copies),'chart copies',counts)
