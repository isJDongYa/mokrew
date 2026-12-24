# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent declaration, import and payload checks for IS-10 and IS-11."""
from hashlib import sha256
import json
from pathlib import Path
import sys
from zipfile import ZipFile
from lxml import etree as xml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from schema_archives import Schemas

legacy = 'http://schemas.openxmlformats.org/drawingml/2006/compatibility'
headers = {
    'colorsDefHdr': 'CT_ColorTransformHeader',
    'layoutDefHdr': 'CT_DiagramDefinitionHeader',
    'styleDefHdr': 'CT_StyleDefinitionHeader',
}
editions = {'E': 'ecma-2016', 'I': 'iso-2026'}


def annex(profiles, profile):
    schemas = profiles[profile[1]]
    edition = profile[0]
    _, docs = schemas.profiles[edition]
    def schema(name):
        return xml.ElementTree(xml.fromstring(docs[name + '.xsd']))
    base = schema('pml')
    ref = schema('dml-main')
    dgm = schema('dml-diagram')
    compat = 'dml-compatibility.xsd' in docs
    wildcard = ref.xpath('/*/*[@name="CT_GraphicalObjectData"]/*/*/@processContents')
    assert wildcard == (['strict'] if profile[0] == 'E' else ['lax'])
    for tag, owner in headers.items():
        for suffix in ('', 'Lst'):
            elements = dgm.xpath('/*/*[@name=$tag]/@type', tag=tag + suffix)
            assert elements == ([owner + suffix] if profile[0] == 'E' else [])
            assert len(dgm.xpath('/*/*[@name=$name]', name=owner + suffix)) == int(profile[0] == 'E')
    assert bool(ref.xpath('/*/*[@name="themeManager"]')) == (profile[0] == 'E')
    assert bool(base.xpath('/*/*[@name="CT_HtmlPublishProperties"]')) == (profile != 'IS')
    assert bool(base.xpath('//*[@type="CT_HtmlPublishProperties"]')) == (profile[1] == 'T')
    assert compat == (profile == 'IT')
    supplemental = None
    if compat:
        spec = schema('dml-compatibility')
        assert spec.getroot().get('targetNamespace') == legacy
        assert spec.xpath('/*/*[@name="legacyDrawing"]/@type') == ['CT_Compat']
        assert spec.xpath('/*/*[@name="CT_Compat"]/*[@name="spid"]/@use') == ['optional']
        assert not ref.xpath('/*/*[@namespace=$ns]', ns=legacy)
        supplemental = schemas.compile(edition, 'dml-compatibility.xsd')[1]
    return schemas.compile(edition, 'pml.xsd')[1], supplemental


def check(directory, installed, alternate):
    schemas = {family: Schemas(installed, alternate, family) for family in 'ST'}
    validators = {e + f: annex(schemas, e + f) for e in 'EI' for f in 'ST'}
    records = []
    counts = {'inputs': 0, 'outputs': 0, 'hosts': 0, 'legacyPayloads': 0}
    for path in sorted(directory.glob('P*.json')):
        record = json.loads(path.read_text())
        family = 'S' if record['source'] in ('P225', 'P084') else 'T'
        expected = {row['edition']: row['valid'] for row in record['reports']}
        items = [{'file': record['label'] + '.pptx', 'sha256': record['input']}, *record['writes']]
        original = None
        for position, item in enumerate(items):
            file = directory / item['file']
            assert sha256(file.read_bytes()).hexdigest() == item['sha256']
            with ZipFile(file) as archive:
                root = xml.fromstring(archive.read(record['part']), xml.XMLParser(resolve_entities=False, no_network=True))
            selector = 'graphicData' if 'namespace' in record else 'htmlPubPr'
            payload = root.xpath('//*[local-name()=$name]', name=selector)[0]
            canonical = xml.tostring(payload, method='c14n', exclusive=True)
            if not position:
                counts['inputs'] += 1
                original = canonical
            else:
                counts['outputs'] += 1
                assert canonical == original
                if selector == 'graphicData':
                    name = root.xpath('//*[local-name()="cNvPr"][@id=$id]/@name', id=record['id'])
                    assert name == [record['label']]
            item['payload'] = sha256(canonical).hexdigest()
            item['checks'] = {}
            for profile, edition in editions.items():
                key = profile + family
                validator, compat = validators[key]
                valid = validator.validate(root)
                counts['hosts'] += 1
                result = {'host': valid}
                if compat is not None and record.get('namespace') == legacy:
                    assert len(payload) == 1 and payload[0].tag == '{' + legacy + '}legacyDrawing'
                    result['legacyDrawing'] = compat.validate(payload[0])
                    counts['legacyPayloads'] += 1
                assert all(result.values()) == expected[edition], (key, item['file'], result, validator.error_log)
                item['checks'][key] = result
        record['control'] = items[0]
        records.append(record)
    assert counts == {'inputs': 44, 'outputs': 50, 'hosts': 188, 'legacyPayloads': 7}, counts
    (directory / 'standard-graphic-data.json').write_text(json.dumps(dict(counts=counts, records=records),
        ensure_ascii=False, separators=(',', ':')) + '\n')
    print(counts)


if __name__ == '__main__':
    check(*map(Path, sys.argv[1:]))
