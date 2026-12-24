# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check real PML type bindings, raw output packages and authored timing properties."""
from collections import Counter
from pathlib import Path
import sys
from zipfile import ZipFile

from lxml import etree as xml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from catalog_parts import run
from declaration_cases import DECLARATIONS
from typed_hosts import digest, read, write, position, resolve
from typed_probes import Document, parse, stable

TARGETS = {f'PM-{n:03d}' for n in (
    15, 16, 17, 18, 19, 23, 26, 27, 28, 35, 39, 44, 45, 46, 47, 50, 54, 58,
    60, 61, 64, 67, 72, 76, 77, 79, 80, 83, 84, 87, 89, 92, 95, 98, 104, 110,
    116, 118, 120, 122, 123, 124, 128, 130, 131, 132, 137, 141, 145, 148, 152, 153, 158, 161)}


def source(record, fixtures, out):
    original = fixtures / record['original']
    assert digest(original.read_bytes()) == record['originalHash']
    path = original if record['locked'] else out.parent / 'pptx-pml-declarations' / record['file']
    assert digest(path.read_bytes()) == record['hash']
    return path


def plan(assets, annexes, fixtures, out):
    folder = out.parent / 'pptx-pml-declarations'
    catalog = read(assets / DECLARATIONS)
    cases = []
    for path in sorted(folder.glob('[XY][0-9]*.json')):
        row = read(path)
        key = row['id']
        if key not in TARGETS:
            continue
        accepted = row['accepted'][0]
        locked = bool(accepted.get('lockedPreview'))
        assert locked == (key == 'PM-058')
        record = dict(case=row['case'], declaration=key, original=row['source'], originalHash=row['sourceSha256'],
                      part=row['part'], family='S' if row['family'] == 'strict' else 'T', locked=locked,
                      file=None if locked else accepted['label'] + '.pptx',
                      hash=row['sourceSha256'] if locked else accepted['sha256'])
        with ZipFile(source(record, fixtures, out)) as package:
            root = parse(package.read(row['part']))
        family = record['family']
        document = Document(root, annexes, family)
        declaration = catalog[key]
        model = declaration['model'][family]
        assert model['tag'] == 'complexType'
        owner = '{' + model['target'] + '}' + declaration['name']
        matches = document.active['complexType', owner]
        [node] = [n for n, attr in matches if attr is None and n.getroottree().getpath(n) == row['context']]
        record.update(owner=owner, path=position(node), xpath=row['context'], references=len(matches),
                      tag=node.tag, root=root.tag)
        if not locked:
            record['probes'] = document.probes(node, 'complexType', owner)
        cases.append(record)
    assert {item['declaration'] for item in cases} == TARGETS
    assert len(cases) == len({(item['declaration'], item['family']) for item in cases}) == 107
    assert len({item['case'] for item in cases}) == 107
    assert {item['case'] for item in cases if item['locked']} == {'X324', 'X325'}
    write(out / 'cases.json', cases)
    print('PML typed hosts', len(cases), 'probes', sum(len(item.get('probes', [])) for item in cases))


def timing(annexes, fixtures, out):
    directory = out.parent / 'pptx-timing-defaults'
    comparisons = []
    for label, family in [('P095', 'T'), ('P233', 'S')]:
        data = read(directory / (label + '-defaults.json'))
        assert digest((fixtures / data['name']).read_bytes()) == data['sourceSha256']
        assert data['build'] == read(out / 'catalogs.json')['build']
        schemas, attributes = [], {}
        for edition in 'EI':
            files = annexes.schema_files[edition + family]
            [ns] = [uri for uri, path in files.items() if path.name == 'pml.xsd']
            schemas.append(annexes.validator(edition + family, ns))
            attributes[edition] = {(node.get('name'), field.get('name')): field.get('default')
                                   for node in parse(files[ns].read_bytes())
                                   if node.get('name', '').startswith('CT_TL')
                                   for field in node if field.get('default') is not None}
        changed = {key: value for key, value in attributes['I'].items() if attributes['E'].get(key) != value}
        assert len(changed) == 20
        assert [r['key'] for r in data['records']] == ['absent', 'explicit', 'alternate']
        for sample in data['records']:
            observed = sample['initial']['observed']
            assert len(observed) == 20 and len(sample['writes']) == 4
            assert {(v['type'], k.split('.')[1]) for k, v in observed.items()} == set(changed)
            for record in sample['writes']:
                file = directory / record['file']
                assert digest(file.read_bytes()) == record['sha256']
                with ZipFile(file) as package:
                    root = parse(package.read(data['part']))
                for validator in schemas:
                    validator.assertValid(root)
                values = {}
                for key, item in observed.items():
                    tag, attribute = key.split('.')
                    [node] = root.xpath(item['path'], namespaces={k: v for k, v in root.nsmap.items() if k})
                    assert xml.QName(node).localname == tag
                    value = node.get(attribute)
                    default = changed[item['type'], attribute]
                    if sample['key'] == 'absent':
                        assert value is None and item['source'] == 'iso-2026-default' and item['value'] == default
                    else:
                        assert value == item['value'] and item['source'] == 'explicit'
                        assert (value == default) == (sample['key'] == 'explicit')
                    values[key] = value
                comparisons.append(dict(file=file.name, sha256=record['sha256'], family=family, values=values))
    assert len(comparisons) == 24
    write(out / 'timing.json', comparisons)
    print('Timing packages 24, schema checks 48, authored attribute checks 480')


def adjacent_slide(payload, original):
    # The only supported MC branch here is a transition duration on the
    # adjacent slide. Check the entire XML first, including the extension.
    previous, root = parse(original), parse(payload)
    assert previous.get('show') != root.get('show')
    previous.attrib.pop('show', None)
    authored = root.attrib.pop('show', None)
    assert stable(previous) == stable(root)
    if authored is not None:
        root.set('show', authored)
    mc = '{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable'
    for transition in root.findall('{*}transition'):
        if mc not in transition.attrib:
            continue
        prefix = transition.attrib.pop(mc)
        assert prefix == 'p14'
        duration = '{' + transition.nsmap[prefix] + '}dur'
        assert transition.attrib.pop(duration) == '750'
    return root


def verify(assets, annexes, fixtures, out):
    cases = read(out / 'cases.json')
    assert len(cases) == 107 and {item['declaration'] for item in cases} == TARGETS
    totals, results = Counter(), []
    for item in cases:
        case, family, part = item['case'], item['family'], item['part']
        row = read(out / (case + '.json'))
        assert row['hash'] == item['hash']
        with ZipFile(source(item, fixtures, out)) as original:
            initial = Document(parse(original.read(part)), annexes, family)
            node = resolve(initial.root, item['path'])
            assert node.tag == item['tag'] and node.getroottree().getpath(node) == item['xpath']
            binding = 'complexType', item['owner']
            fields = initial.fields(*binding)
            assert len(fields) == item['references']
            digest_before = fields[item['xpath'], None]
            if item['locked']:
                assert row['refused'] and not row['writes'] and not row['preserved']
                totals['readOnly'] += 1
                results.append(dict(case=case, locked=True, hash=row['hash']))
                continue
            baseline = dict(fields) if row['target'] == part else {}
            if row['target'] != part and row['target'] in original.namelist():
                target_root = parse(original.read(row['target']))
                baseline = Document(target_root, annexes, family).fields(*binding)
        assert row.get('before') != row['after']
        assert len(row['probes']) == len(item['probes']) > 0
        for report, probe in zip(row['probes'], item['probes']):
            assert len(report) == 2
            for index, actual in enumerate(report):
                assert actual['valid'] is probe[3 + index]
                if not actual['valid']:
                    assert actual['xpath']
                totals['EI'[index] + ('_positive' if actual['valid'] else '_negative')] += 1
            totals['editionDifferences'] += int(probe[3] != probe[4])
        changes = []
        retained = []
        for category in ('preserved', 'writes'):
            entries = row[category]
            assert len(entries) == 2 and {x['archiveMode'] for x in entries} == {'full', 'incremental'}
            for entry in entries:
                path = out / entry['file']
                assert digest(path.read_bytes()) == entry['sha256']
                keep = category == 'preserved'
                totals['copies'] += 1
                assert set(entry['parts']) == {part, entry['target']}
                with ZipFile(path) as package, ZipFile(source(item, fixtures, out)) as initial_package:
                    for name in entry['parts']:
                        payload = package.read(name)
                        if keep and name == entry['target'] and name != part:
                            root = adjacent_slide(payload, initial_package.read(name))
                        else:
                            root = parse(payload)
                        doc = Document(root, annexes, family)
                        totals['parts'] += 1
                        current = doc.fields(*binding)
                        if name == part and (keep or row['scope'] in ('same-part', 'preserve')):
                            assert current[item['xpath'], None] == digest_before, (case, category)
                            retained.append(path.name)
                        if not keep and name == row['target']:
                            delta = [(key[0], baseline.get(key), value) for key, value in current.items()
                                     if baseline.get(key) != value]
                            if row['scope'] == 'direct':
                                assert delta, (case, row['action'])
                            elif row['scope'] == 'timing' and not delta:
                                assert current[item['xpath'], None] == digest_before
                                retained.append(path.name)
                            changes.append(delta)
        assert len(changes) == 2 and changes[0] == changes[1]
        totals['changed'] += bool(changes[0])
        totals['edited'] += 1
        results.append(dict(case=case, scope=row['scope'], changedHosts=changes[0], preserved=retained))
    assert totals['readOnly'] == 2 and totals['edited'] == 105 and totals['copies'] == 420
    assert (totals['E_positive'], totals['E_negative']) == (2236, 1398)
    write(out / 'independent.json', dict(counts=totals, results=results))
    print('PML package checks', dict(totals))
    timing(annexes, fixtures, out)


run(plan, verify)
