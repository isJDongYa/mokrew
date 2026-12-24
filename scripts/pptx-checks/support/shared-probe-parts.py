# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check both editions on all shared declarations, plus two closed copies per preservation case."""
from collections import Counter
from pathlib import Path
import sys
from copy import deepcopy
from lxml import etree as xml
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parent))
from catalog_parts import run
from declaration_cases import assign
from shared_declarations import cases, document, source, host
from typed_hosts import read, digest, resolve, write
from typed_probes import stable


def invalid_container(root, item, probe):
    # XSD constrains the attributes and their children independently.
    # Here the declared bounds/base type must describe the actual items.
    tree = deepcopy(root)
    assign(resolve(tree, item['path']), *probe[:3])
    for vector in tree.findall('./*/{*}vector'):
        name = xml.QName(vector.getparent()).localname
        if name in ('HeadingPairs', 'HLinks', 'TitlesOfParts'):
            required = 'lpstr' if name == 'TitlesOfParts' else 'variant'
            if vector.get('baseType') != required:
                return ['baseType', 'Extended property vector does not match its owner']
    for node in tree.iter():
        name = xml.QName(node).localname
        if name not in ('vector', 'array'):
            continue
        if {child.tag for child in node} - {'{' + xml.QName(node).namespace + '}' + node.get('baseType')}:
            return ['baseType', 'Property baseType does not match its items']
        if name == 'vector':
            if int(node.get('size')) != len(node):
                return ['size', 'Property dimensions do not match its items']
        elif int(node.get('uBounds')) - int(node.get('lBounds')) + 1 != len(node):
            return ['uBounds', 'Property dimensions do not match its items']


def plan(assets, annexes, fixtures, out):
    records, declarations = cases(assets, out)
    totals = Counter()
    results = {}
    for key, row in records.items():
        docs = {}
        results[key] = {}
        with ZipFile(source(fixtures, row)) as package:
            for id_, item in row['witnesses'].items():
                part = item['part']
                assert id_ == item['declaration'] and row['family'] == item['family']
                if part not in docs:
                    docs[part] = document(package.read(part), annexes, row['family'])
                doc = docs[part]
                node = host(doc, declarations, item)
                iso, semantic = [], {}
                for op, field, value, accepted in item['probes']:
                    e, i = doc.evaluate(node, op, field, value)
                    assert e == accepted, (key, id_, op, field, value)
                    if e and part.startswith('docProps/'):
                        error = invalid_container(doc.root, item, (op, field, value))
                        if error:
                            assert i
                            semantic[len(iso)] = error
                            totals['semantic'] += 1
                    iso.append(i)
                    totals['E_positive' if e else 'E_negative'] += 1
                    totals['I_positive' if i else 'I_negative'] += 1
                    if e != i:
                        totals['E_only' if e else 'I_only'] += 1
                results[key][id_] = dict(iso=iso, semantic=semantic)
                totals['bindings'] += 1
            totals['parts'] += len(docs)
    assert totals['bindings'] == 1342 and totals['parts'] == 213
    assert (totals['E_positive'], totals['E_negative']) == (20487, 9153)
    assert totals['semantic'] == 320
    write(out / 'iso.json', dict(counts=totals, cases=results))
    print('Shared declaration checks', dict(totals))


def verify(assets, annexes, fixtures, out):
    records, declarations = cases(assets, out)
    totals = Counter()
    for key, row in records.items():
        result = read(out / (key.replace('/', '-') + '.json'))
        assert result['source'] == row['file']
        assert result['probes'].keys() == row['witnesses'].keys()
        if 'members' in row:
            assert not result['copies']
            continue
        parts = {item['part'] for item in row['witnesses'].values()}
        family = row['family']
        with ZipFile(source(fixtures, row)) as package:
            base = {part: document(package.read(part), annexes, family) for part in parts}
            originals = {part: package.read(part) for part in package.namelist()}
        assert len(result['copies']) == 2
        for saved in result['copies']:
            path = out / saved['file']
            assert digest(path.read_bytes()) == saved['sha256']
            [prior] = [r for r in row['preserve'] if r['file'].endswith('-' + saved['archiveMode'] + '.pptx')]
            assert saved['action'] == prior['action'] and [saved['target']] == prior['changed']
            assert set(prior['verified']) == parts
            assert all(checks == {edition + family: True for edition in 'EI'} for checks in prior['verified'].values())
            with ZipFile(path) as package:
                current = {p: package.read(p) for p in package.namelist()}
            assert originals.keys() == current.keys()
            assert [p for p in originals if current[p] != originals[p]] == [saved['target']]
            for part, original in base.items():
                doc = document(current[part], annexes, family)
                if part == saved['target']:
                    assert (doc.root.get('show') in ('0', 'false')) == saved['action']['hidden']
                    if original.root.get('show') is None:
                        doc.root.attrib.pop('show', None)
                    else:
                        doc.root.set('show', original.root.get('show'))
                assert stable(original.root) == stable(doc.root)
                for item in row['witnesses'].values():
                    if item['part'] == part:
                        assert stable(host(doc, declarations, item)) == stable(host(original, declarations, item))
                        totals['bindings'] += 1
                totals['parts'] += 1
            totals['copies'] += 1
            totals['sameBytes'] += saved['sha256'] == prior['sha256']
    assert totals['copies'] == 170 and totals['bindings'] == 2588
    write(out / 'independent.json', totals)
    print('Preserved declarations', dict(totals))


run(plan, verify)
