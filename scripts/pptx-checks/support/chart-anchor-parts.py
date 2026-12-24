# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Create related chart drawing witnesses and independently inspect physical writes."""
from collections import Counter
from copy import deepcopy
from pathlib import Path, PurePosixPath
from posixpath import normpath
from zipfile import ZipFile, ZIP_DEFLATED
import sys

from lxml import etree as X

sys.path.insert(0, str(Path(__file__).resolve().parent))
import xmlschema
import drawing_hosts as drawing
from declaration_cases import DECLARATIONS, SOURCES
from graphic_payloads import hosts
from catalog_parts import run
from typed_hosts import digest, position, read, resolve, write

sources = {'P192': 'S', 'P193': 'T'}
part = 'ppt/charts/relationship/chart-drawings.xml'


def anchor_set(root, revision):
    ns = '{' + X.QName(root).namespace + 'Drawing}'
    for index, v in enumerate((revision, 1)):
        base = 100 * (index + 1)
        node = X.SubElement(root, ns + 'absSizeAnchor')
        marker = X.SubElement(node, ns + 'from')
        X.SubElement(marker, ns + 'x').text = '1' if v else '0'
        X.SubElement(marker, ns + 'y').text = '0' if v else '1'
        X.SubElement(node, ns + 'ext', cx=str(350000 + 50000 * v), cy=str(450000 - 50000 * v))
        def group(parent, identifier):
            group_node = X.SubElement(parent, ns + 'grpSp')
            nv = X.SubElement(group_node, ns + 'nvGrpSpPr')
            X.SubElement(nv, ns + 'cNvPr', id=str(identifier), name='Anchor ' + str(identifier + v))
            X.SubElement(nv, ns + 'cNvGrpSpPr')
            X.SubElement(group_node, ns + 'grpSpPr')
            return group_node
        direct = group(node, base)
        for i in range(4):
            obj = deepcopy(root[i][2])
            obj.find('.//' + ns + 'cNvPr').set('id', str(base + i + 1))
            direct.append(obj)
        nested = group(direct, base + 5)
        obj = deepcopy(root[0][2])
        obj.find('.//' + ns + 'cNvPr').set('id', str(base + 6))
        nested.append(obj)
    return root


def probes(root, validators, model, index, family):
    ns = X.QName(root).namespace + 'Drawing'
    active = hosts(model, root)
    checks, cases = {}, {}
    for num, label in [(9, 'CT_GroupShapeNonVisual'), (10, 'CT_GroupShape'), (11, 'CT_AbsSizeAnchor'),
                       (12, 'CT_Marker'), (15, 'CT_AbsSizeAnchor'), (16, 'CT_Drawing')]:
        key = 'GA-%03d' % num
        decl = index[key]
        assert decl['model'][family]['target'] == ns
        carrier = '{' + ns + '}' + label
        choices = [(el, obj) for el, obj in active[carrier] if el is root or root[4] is el or root[4] in el.iterancestors()]
        node, component = min(choices, key=lambda pair: len(position(pair[0])))
        if num in (11, 16):
            def uses_group(item):
                return isinstance(item, xmlschema.validators.XsdGroup) and (
                    item.local_name == decl['name'] or any(uses_group(sub) for sub in item))
            assert uses_group(component.content)
        elif num == 12:
            assert {field.type.name for field in component.content.iter_elements()} == {'{' + ns + '}' + decl['name']}
        else:
            assert component.local_name == decl['name']
        checks[key] = dict(carrier=label, route=position(node))
        if carrier in cases:
            continue
        tests = []
        def append(test):
            valid = [check.validate(test) for check in validators]
            tests.append(dict(xml=X.tostring(test, encoding='unicode'), valid=valid))
        if node is root:
            for mutation in ('badElement', 'wrongParent', 'unknownAttribute', 'empty', 'onlyRelative', 'onlyAbsolute'):
                probe = deepcopy(root)
                if mutation == 'unknownAttribute':
                    probe.set('foo', '1')
                elif mutation == 'badElement':
                    probe[4].tag = '{' + ns + '}anchor'
                elif mutation == 'wrongParent':
                    probe.append(deepcopy(probe[4][2]))
                elif mutation == 'empty':
                    probe[:] = []
                elif mutation == 'onlyRelative':
                    probe[:] = probe[:4]
                else:
                    probe[:] = probe[4:]
                append(probe)
        else:
            tests.extend(drawing.params(node, component, validators, root))
        if num == 12:
            for axis in range(2):
                for raw in ('0', '1', '0.5', '1E-3', '1.0001', '-1E-3', 'NaN', 'INF', '-INF', 'xyz', '0x1'):
                    probe = deepcopy(root)
                    probe[4][0][axis].text = raw
                    append(probe)
        if num == 11:
            for i in range(4):
                probe = deepcopy(root)
                probe[4][2] = deepcopy(probe[4][2][i+2])
                append(probe)
            for raw in ('0', '1', '27273042316900', '-1', '27273042316901', '2pt'):
                probe = deepcopy(root)
                probe[4][1].set('cy', raw)
                append(probe)
        assert {flag for probe in tests for flag in probe['valid']} == {True, False}
        cases[carrier] = tests
    return checks, cases


def plan(assets, annexes, fixtures, out):
    index = read(assets / DECLARATIONS)
    records = {r['id']: r for r in read(assets / SOURCES)['records']}
    out.mkdir(parents=True, exist_ok=True)
    for sample, family in sources.items():
        record = records[sample]
        source = fixtures / record['name']
        assert digest(source.read_bytes()) == record['hash']
        with ZipFile(source) as pkg:
            roots = [anchor_set(X.fromstring(pkg.read(part)), v) for v in (0, 1)]
            uri = X.QName(roots[0]).namespace
            validators = [annexes.validator(edition + family, uri) for edition in 'EI']
            for root in roots:
                for validator in validators:
                    validator.assertValid(root)
            checks, cases = probes(roots[1], validators, annexes.model('E' + family, uri), index, family)
            for key, entry in checks.items():
                hashes = [drawing.identity(resolve(root, entry['route'])) for root in roots]
                assert hashes[0] != hashes[1], key
                entry.update(before=hashes[0], after=hashes[1])
            donors = []
            for v, root in enumerate(roots):
                name = sample + '-' + str(v) + '.pptx'
                with ZipFile(out / name, 'w', compression=ZIP_DEFLATED) as target:
                    for name_in_zip in pkg.namelist():
                        target.writestr(name_in_zip, X.tostring(root, encoding='utf-8') if name_in_zip == part else pkg.read(name_in_zip))
                donors.append(dict(file=name, sha256=digest((out / name).read_bytes())))
            write(out / (sample + '-plan.json'), dict(id=sample, family=family, name=record['name'],
                  original=record['hash'], donors=donors, part=part, checks=checks))
            write(out / (sample + '-probes.json'), cases)
            print(sample, list(checks), sum(len(tests) for tests in cases.values()))


def verify_rel(pkg, owner, rid, reltype):
    parent = PurePosixPath(owner).parent
    path = parent / '_rels' / (PurePosixPath(owner).name + '.rels')
    rels = X.fromstring(pkg.read(str(path)))
    [rel] = [item for item in rels if item.get('Id') == rid]
    assert rel.get('Type') == reltype and rel.get('TargetMode', 'Internal') == 'Internal'
    target = normpath(str(parent / rel.get('Target')))
    assert target in pkg.namelist()
    return target


def verify(assets, annexes, fixtures, out):
    counts, results = Counter(), []
    for sample, family in sources.items():
        record = read(out / (sample + '-plan.json'))
        data = read(out / (sample + '-result.json'))
        cases = read(out / (sample + '-probes.json'))
        assert set(cases) == set(data['probes'])
        for key, tests in cases.items():
            answers = data['probes'][key]
            assert len(answers) == len(tests)
            for probe, answer in zip(tests, answers):
                assert answer['hash'] == digest(probe['xml'].encode())
                assert [not value for value in answer['diagnostics']] == probe['valid']
                for edition, flag in zip('EI', probe['valid']):
                    counts[edition + ('-accepted' if flag else '-rejected')] += 1
        assert digest((fixtures / record['name']).read_bytes()) == record['original']
        for mode in ('adjacent', 'imports'):
            assert len(data[mode]) == 2
            for output in data[mode]:
                assert output['sha256'] == digest((out / output['file']).read_bytes())
                with ZipFile(out / output['file']) as pkg:
                    assert [t['variant'] for t in output['targets']] == ([1] if mode == 'adjacent' else [0, 1])
                    for entry in output['targets']:
                        donor = record['donors'][entry['variant']]
                        assert digest((out / donor['file']).read_bytes()) == donor['sha256']
                        raw = pkg.read(entry['part'])
                        root = X.fromstring(raw)
                        uri = X.QName(root).namespace
                        for edition in 'EI':
                            annexes.validator(edition + family, uri).assertValid(root)
                            counts['output-xsd'] += 1
                        rel = root.nsmap['r']
                        slide = X.fromstring(pkg.read(entry['owner']))
                        [chart] = slide.findall('.//{' + uri + '}chart')
                        chart_path = verify_rel(pkg, entry['owner'], chart.get('{' + rel + '}id'), rel + '/chart')
                        assert chart_path == entry['chart']
                        anchor_ref = X.fromstring(pkg.read(chart_path)).find('{' + uri + '}userShapes')
                        drawing_path = verify_rel(pkg, chart_path, anchor_ref.get('{' + rel + '}id'), rel + '/chartUserShapes')
                        assert drawing_path == entry['part']
                        with ZipFile(out / donor['file']) as original:
                            assert raw == original.read(part)
                            for blip in root.findall('.//{*}blip'):
                                rid = blip.get('{' + rel + '}embed')
                                expected = verify_rel(original, part, rid, rel + '/image')
                                target = verify_rel(pkg, entry['part'], rid, rel + '/image')
                                assert pkg.read(target) == original.read(expected)
                                counts['image'] += 1
                            for item in record['checks'].values():
                                node = resolve(root, item['route'])
                                assert drawing.identity(node) == item['after' if entry['variant'] else 'before']
                                counts['bindings'] += 1
                            assert drawing.identity(root[5]) == drawing.identity(X.fromstring(original.read(part))[5])
                        counts['chart-chain'] += 1
                    counts['files'] += 1
        results.append(dict(**record, result=data))
    print(counts)
    write(out / 'standard-chart-anchors.json', dict(counts=counts, results=results))


if __name__ == '__main__':
    run(plan, verify)
