# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Read immutable case definitions and locate their active declarations on the original parts."""
from pathlib import Path
from lxml import etree as xml

from declaration_cases import DECLARATIONS
from typed_hosts import read, digest, resolve
from typed_probes import Document, parse

MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'


def cases(assets, out):
    entry = read(out / 'reference.json')
    path = Path(entry['path'])
    assert digest(path.read_bytes()) == entry['sha256']
    records = read(path)
    assert not records['issues']
    return records['records'], read(assets / DECLARATIONS)


def projected(data):
    # Three source slides carry formula alternatives. The base PML consumer
    # uses the single fallback shape, while preservation checks keep both branches.
    root = parse(data)
    for alt in list(root.iter(MC + 'AlternateContent')):
        choice, fallback = alt
        assert choice.tag == MC + 'Choice' and choice.get('Requires') == 'a14'
        assert choice.nsmap['a14'] == 'http://schemas.microsoft.com/office/drawing/2010/main'
        assert fallback.tag == MC + 'Fallback' and len(fallback) == 1
        assert xml.QName(fallback[0]).localname == 'sp'
        alt.getparent().replace(alt, fallback[0])
    return root


def document(data, annexes, family):
    return Document(projected(data), annexes, family)


def source(fixtures, row):
    file = fixtures / row['file']['name']
    assert digest(file.read_bytes()) == row['file']['sha256']
    return file


def identity(declarations, item):
    decl = declarations[item.get('parent', item['declaration'])]
    model = decl['model'][item['family']]
    assert item['kind'] == model['tag']
    assert item['name'] == declarations[item['declaration']]['name']
    return item['kind'], '{' + model['target'] + '}' + decl['name']


def host(doc, declarations, item):
    node = resolve(doc.root, item['path'])
    assert doc.root.tag == item['root'] and node.tag == item['tag']
    assert node.getroottree().getpath(node) == item['xpath']
    kind, name = identity(declarations, item)
    actual = doc.active[kind, name]
    assert len(actual) == item['count']
    assert (node, item['attribute']) in actual
    if 'parent' in item:
        union = doc.schema.maps.types[name]
        member = declarations[item['declaration']]['model'][item['family']]
        expected = '{' + member['target'] + '}' + item['name']
        assert expected in {child.name for child in union.member_types}
    return node
