# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check the insertable catalog and each on-disk shape against both schema editions."""
from hashlib import sha256
from json import dumps, loads
from pathlib import Path
import sys
from zipfile import ZipFile
from lxml import etree as xml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from schema_archives import Schemas

out, installed, alternate = map(Path, sys.argv[1:])
profiles = Schemas(installed, alternate, 'T')
report = loads((out / 'geometry.json').read_text())
results = report['results']
names = [results[f'GP-{i:03d}']['preset'] for i in range(1, 188)]
checks = {}
for edition, (_, docs) in profiles.profiles.items():
    drawing = xml.fromstring(docs['dml-main.xsd'])
    [shape] = drawing.findall('{*}simpleType[@name="ST_ShapeType"]')
    enums = [node.get('value') for node in shape.findall('{*}restriction/{*}enumeration')]
    assert len(enums) == len(names) == len(set(names)) == 187
    assert enums == names if edition == 'E' else set(enums) == set(names)
    checks[edition] = profiles.compile(edition, 'pml.xsd')[1]

checked = 0
for key, record in results.items():
    known = key != 'GE-04'
    for phase in (['source', 'preserved', 'created'] if known else ['source', 'preserved']):
        path = out / f'{key}-{phase}.pptx'
        assert sha256(path.read_bytes()).hexdigest() == record[phase]['sha256']
        with ZipFile(path) as pkg:
            data = pkg.read(report['part'])
        assert sha256(data).hexdigest() == record[phase]['slideSHA256']
        root = xml.fromstring(data)
        [shape] = [item for item in root.iterfind('.//{*}sp')
                   if item.find('{*}nvSpPr/{*}cNvPr').get('id') == '9001']
        assert shape.find('{*}spPr/{*}prstGeom').get('prst') == record['preset']
        assert [node.text for node in shape.iterfind('{*}txBody/{*}p/{*}r/{*}t')] == ['P052']
        for schema in checks.values():
            if known:
                schema.assertValid(root)
            else:
                assert not schema.validate(root)
                assert 'mokrewUnknown' in str(schema.error_log)
        checked += int(known)
assert checked == 561
(out / 'validation.json').write_text(dumps(dict(checkedPerEdition=checked, archives=profiles.archives), indent=2))
print('Checked 187 source, preserved and newly created shapes in each edition, plus two unknown-preset packages')
