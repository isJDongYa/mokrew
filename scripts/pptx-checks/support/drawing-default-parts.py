#!/usr/bin/env python3
# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check IS-06 defaults against the two official annexes and physical ZIP parts."""
from hashlib import sha256
import json
from pathlib import Path
import sys
from zipfile import ZipFile
from lxml import etree as xml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from schema_archives import Schemas


owners = {
    'graphicFrame': ('pml', 'CT_GraphicalObjectFrame'),
    'lin': ('dml-main', 'CT_LinearShadeProperties'),
    'path': ('dml-main', 'CT_PathShadeProperties'),
    'headEnd': ('dml-main', 'CT_LineEndProperties'),
    'tailEnd': ('dml-main', 'CT_LineEndProperties'),
    'ln': ('dml-main', 'CT_LineProperties'),
    'rPr': ('dml-main', 'CT_TextCharacterProperties'),
    'bodyPr': ('dml-main', 'CT_TextBodyProperties'),
    'prSet': ('dml-diagram', 'CT_ElemPropSet'),
}


def annotations(profile):
    parser, entries = profile
    result = {}
    for filename, name in set(owners.values()):
        tree = xml.fromstring(entries[filename+'.xsd'], parser)
        [element] = tree.xpath('/*/*[@name=$name]', name=name)
        result.update({(name, attr.get('name')): attr.get('default') for attr in element
                       if attr.get('default') is not None})
    return result


def locate(root, name):
    if name in ('prSet', 'graphicFrame'):
        return root.xpath('//*[local-name()=$name]', name=name)[0]
    [shape] = root.xpath('//*[local-name()="sp"][./*/*[local-name()="cNvPr" and @id=$id]]',
                         id='3' if name == 'path' else '2')
    return shape.xpath('.//*[local-name()=$name]', name=name)[0]


def verify(directory, installed, alternate):
    result = {}
    for family, sources in [('S', ['P225', 'P192']), ('T', ['P227', 'P193'])]:
        schemas = Schemas(installed, alternate, family)
        old, new = [annotations(schemas.profiles[edition]) for edition in 'EI']
        changes = {pair: value for pair, value in new.items() if old.get(pair) != value}
        seen = set()
        for source in sources:
            data = json.loads((directory / (source + '.json')).read_text())
            assert data['family'] == ('strict' if family == 'S' else 'transitional')
            assert [sample['key'] for sample in data['records']] == ['absent', 'explicit', 'alternate']
            schema = 'dml-diagram.xsd' if 'diagrams/' in data['part'] else 'pml.xsd'
            validators = {p + family: schemas.compile(p,schema)[1] for p in 'EI'}
            data['archives'] = schemas.archives
            for sample in data['records']:
                assert len(sample['writes']) == 4
                for output in sample['writes']:
                    path = directory / output['file']
                    assert sha256(path.read_bytes()).hexdigest() == output['sha256']
                    with ZipFile(path) as package:
                        root = xml.fromstring(package.read(data['part']), xml.XMLParser(resolve_entities=False, no_network=True))
                    for validator in validators.values():
                        validator.assertValid(root)
                    output['checked'] = list(validators)
                    output['paths'] = {}
                    for key, raw in sample['raw'].items():
                        name, attribute = key.split('.')
                        element = locate(root, name)
                        output['paths'][name] = element.getroottree().getpath(element)
                        assert element.get(attribute) == raw
                        pair = (owners[name][1], attribute)
                        expected = changes[pair]
                        seen.add(pair)
                        if sample['key'] == 'absent':
                            assert raw is None
                        elif sample['key'] == 'explicit':
                            assert raw == expected
                        else:
                            assert raw is not None and raw != expected
            result[source] = data
        assert seen == set(changes), (family, set(changes) - seen)
        print(family, 'distinct changed defaults', len(changes))
    (directory / 'standard-drawing-defaults.json').write_text(json.dumps(result, ensure_ascii=False, separators=(',', ':')) + '\n')
    print('files', sum(len(s['writes']) for d in result.values() for s in d['records']),
          'fields', sum(len(s['raw']) * len(s['writes']) for d in result.values() for s in d['records']))


if __name__ == '__main__':
    verify(*map(Path, sys.argv[1:]))
