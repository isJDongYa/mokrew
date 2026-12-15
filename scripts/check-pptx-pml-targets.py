#!/usr/bin/env python3
"""Independent package checks after check-pptx-pml-targets.mjs and timing-defaults.mjs."""
from collections import Counter
from hashlib import sha256
from importlib.util import module_from_spec, spec_from_file_location
import json
from pathlib import Path
import sys
from zipfile import ZipFile

from lxml import etree as xml

spec = spec_from_file_location('pptx_shared', Path(__file__).with_name('check-pptx-shared-declarations.py'))
shared = module_from_spec(spec)
spec.loader.exec_module(shared)
read = shared.read
digest = shared.digest


def timing_defaults(directory, schemas, evidence):
    output = []
    for label, family in [('P095', 'T'), ('P233', 'S')]:
        data = read(directory / (label + '-defaults.json'))
        checks, annotations = {}, {}
        for edition in ('E', 'I'):
            path = schemas / (edition + family) / 'pml.xsd'
            checks[edition] = xml.XMLSchema(xml.parse(path))
            annotations[edition] = {(node.get('name'), attr.get('name')): attr.get('default')
                                    for node in xml.parse(path).getroot()
                                    if node.get('name', '').startswith('CT_TL')
                                    for attr in node if attr.get('default') is not None}
        diffs = {name: value for name, value in annotations['I'].items() if annotations['E'].get(name) != value}
        assert len(diffs) == 20
        assert {row['key'] for row in data['records']} == {'absent', 'explicit', 'alternate'}
        for sample in data['records']:
            observed = sample['initial']['observed']
            assert len(observed) == 20 and len(sample['writes']) == 4
            for record in sample['writes']:
                file = directory / record['file']
                assert sha256(file.read_bytes()).hexdigest() == record['sha256']
                with ZipFile(file) as package:
                    root = shared.bridge_module.read_xml(package.read(data['part']))
                for validator in checks.values():
                    validator.assertValid(root)
                measured = {}
                for key, item in observed.items():
                    element, attribute = key.split('.')
                    nodes = root.xpath(item['path'], namespaces={k: v for k, v in root.nsmap.items() if k})
                    assert len(nodes) == 1 and xml.QName(nodes[0]).localname == element
                    current = nodes[0].get(attribute)
                    default = diffs[item['type'], attribute]
                    if sample['key'] == 'absent':
                        assert current is None and item['source'] == 'iso-2026-default' and item['value'] == default
                    else:
                        assert current == item['value'] and item['source'] == 'explicit'
                        assert (current == default) == (sample['key'] == 'explicit')
                    measured[key] = current
                record['independent'] = {'E' + family: True, 'I' + family: True, 'raw': measured}
        output.append(data)
    shared.write(evidence, output)
    print('24 written packages, 48 independent schema checks, 480 authored attribute checks')


def targets(directory, schemas, evidence):
    root = directory / 'pml-shared'
    annexes = shared.Annexes(schemas)
    records = []
    issues = []
    totals = Counter()
    names = set()
    with shared.bridge_module.Bridge() as bridge:
        for path in sorted((root / 'plans').glob('P*.json')):
            plan = read(path)
            source = plan['source']
            [item] = plan['witnesses']
            family, key = item['family'], item['declaration']
            case = plan['file']['case']
            part = item['part']
            original = root / 'input' / plan['file']['name']
            assert digest(original.read_bytes()) == plan['file']['sha256']
            [report] = read(root / 'results' / (source + '-probes.json'))
            assert report['id'] == key and not report['mismatches'] and not item['omitted']
            assert report['passed'] == sum(p[3] for p in item['probes'])
            assert report['rejected'] == len(item['probes']) - report['passed']
            names.add(key)
            totals['positive'] += report['passed']
            totals['negative'] += report['rejected']

            def table(element):
                return shared.typed_fields(element, annexes, family, {('complexType', item['owner']): key})[key]

            def parse(archive, name):
                return annexes.project(bridge, archive.read(name), 'E' + family, name)

            preserved = [] if plan['file']['locked'] else read(root / 'results' / (source + '-preserve.json'))
            action = read(root / 'targets' / (case + '.json'))
            assert len(action['writes']) == 2
            assert action.get('before') != action['after']
            assert len(preserved) == (0 if plan['file']['locked'] else 2)
            target = action['target']
            with ZipFile(original) as archive:
                initial = parse(archive, part)
                initial_target = table(parse(archive, target)) if target in archive.namelist() else {}
            old = shared.resolve(initial, item['path'])
            assert old.tag == item['tag'] and old.getroottree().getpath(old) == item['xpath']
            initial_digest = table(initial)[item['xpath'], None]

            def verify(entry, keep):
                subdir = 'results' if keep else 'targets'
                file = root / subdir / entry['file']
                assert digest(file.read_bytes()) == entry['sha256']
                totals['files'] += 1
                entry['checks'] = {}
                with ZipFile(file) as archive:
                    parts = [part] if keep else entry['parts']
                    for name in parts:
                        element = parse(archive, name)
                        totals['parts'] += 1
                        for edition in ('E', 'I'):
                            profile = edition + family
                            validator = annexes.validator(profile, xml.QName(element).namespace)
                            valid = validator.validate(element)
                            if not valid:
                                issues.append([file.name, name, profile, str(validator.error_log[0])[:210]])
                            totals[profile + ('_valid' if valid else '_invalid')] += 1
                            entry['checks'].setdefault(name, {})[profile] = valid
                        if name == part:
                            current = table(element)
                            if keep or action['scope'] in ('same-part', 'preserve'):
                                if case == 'X325' and not keep:
                                    # The writable fixture uses the known portable
                                    # verifier. The legacy input was separately refused.
                                    with ZipFile(root / 'input/X324.pptx') as locked:
                                        control = shared.bridge_module.read_xml(locked.read(part))
                                    verifier = control.find('.//{*}modifyVerifier')
                                    portable = element.find('.//{*}modifyVerifier')
                                    assert verifier.attrib == portable.attrib
                                    entry['portableVerifier'] = True
                                else:
                                    assert current[item['xpath'], None] == initial_digest, (case, key, item['xpath'])
                                    entry['retained'] = True
                        if not keep and name == target:
                            after = table(element)
                            changed = [[name, initial_target.get((name, attr)), value]
                                       for (name, attr), value in after.items() if value != initial_target.get((name, attr))]
                            entry['changedHosts'] = changed
                            if action['scope'] == 'direct':
                                assert changed, (case, key, action['action'])
                            if action['scope'] == 'timing' and not changed:
                                assert after.get((item['xpath'], None)) == initial_digest
                                entry['retained'] = True
            for entry in preserved:
                verify(entry, True)
            for entry in action['writes']:
                verify(entry, False)
            assert action['writes'][0]['changedHosts'] == action['writes'][1]['changedHosts']
            totals['changed'] += bool(action['writes'][0]['changedHosts'])
            records.append(dict(file=plan['file'], witness=item, report=report, preserve=preserved, target=action))
    assert names == shared.PML_COMPLEX and len(records) == 107
    shared.write(evidence, dict(counts=totals, issues=issues, records=records))
    print('complex models', len(names), 'hosts', len(records), totals)
    assert not issues, issues[:3]


if __name__ == '__main__':
    directory, schemas = map(Path, sys.argv[1:3])
    targets(directory, schemas, directory / 'standard-pml-targets.json')
    timing_defaults(directory / 'timing-defaults', schemas, directory / 'standard-defaults.json')
