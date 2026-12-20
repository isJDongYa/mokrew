#!/usr/bin/env python3
"""Check Office Math and its unextended fallback independently on disk."""
from collections import Counter
from copy import deepcopy
from hashlib import sha256
import json
from pathlib import Path
import sys
from zipfile import ZipFile

from lxml import etree as xml

MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
A14 = 'http://schemas.microsoft.com/office/drawing/2010/main'
URI = '{4599F94E-CEE6-441E-89CC-EB005ECD8F06}'
SLIDE = 'ppt/slides/slide1.xml'
EDITIONS = {'E': 'ecma-2016', 'I': 'iso-2026'}

# Local helper modules are loaded from the verified scripts, never the test output.
sys.path.insert(0, str(Path(__file__).resolve().parent))
from schema_archives import Schemas

def host_projection(root):
    result = deepcopy(root)
    for wrapper in result.iter(MC + 'AlternateContent'):
        main = wrapper.find(MC + 'Choice')
        assert main.nsmap[main.get('Requires')] == A14
        fallback = wrapper.find(MC + 'Fallback')
        if fallback is None:
            wrapper.getparent().remove(wrapper)
        else:
            assert len(fallback) == 1 and fallback[0].tag == main[0].tag
            wrapper.getparent().replace(wrapper, fallback[0])
    return result

def read_math(root, label, compiled, counts):
    (p, host), (m, math), (a, drawing) = compiled
    projected = host_projection(root)
    host_ok = host.validate(projected)
    counts['hosts'] += 1
    assert host_ok == (label not in ['P132', 'P133', 'other-a14']), (label, host.error_log)
    records = []
    for box in root.iter('{%s}m' % A14):
        node = box.getparent()
        branch = next(box.iterancestors(MC + 'Choice'), None)
        statuses = []
        if root.tag == p + 'presentationPr':
            assert node.tag == p + 'ext' and node.getparent().getparent() == root
            if node.get('uri') != URI:
                statuses.append('wrong-extension')
            if any(k.tag not in (m + 'brkBin', m + 'brkBinSub') for k in box[0]):
                statuses.append('wrong-setting')
        else:
            assert node.tag == a + 'p' and node.getparent().tag in (p + 'txBody', a + 'txBody')
            if branch is not None and branch.getparent().find(MC + 'Fallback') is None:
                statuses.append('no-fallback')
            if label.startswith(('P132', 'P133')):
                assert node[node.index(box) - 1].tag == box.getnext().tag == a + 'r'
                assert list(box.itertext()) == ['x', '2']
        if len(box) != 1:
            statuses.append('two-roots')
        formula = deepcopy(box[0])
        if xml.QName(formula).namespace != m[1:-1]:
            statuses.append('wrong-namespace')
        for run in formula.iter(m + 'r'):
            if run.find(m + 't') is None:
                statuses.append('missing-text')
            if any(k.tag not in (m + 'rPr', m + 't', a + 'rPr') for k in run):
                statuses.append('foreign-run-content')
            for style in run.findall(a + 'rPr'):
                table = xml.fromstring(('<a:tbl xmlns:a="' + a[1:-1] + '"><a:tblGrid><a:gridCol w="1"/></a:tblGrid>'
                    '<a:tr h="1"><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>x</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl>').encode())
                table.find('.//' + a + 'r').insert(0, style)
                if not drawing.validate(table):
                    statuses.append('bad-run-style')
                counts['drawingStyles'] += 1
        if not math.validate(formula):
            statuses.append('shared-math')
        counts['mathRoots'] += 1
        assert bool(statuses) == (label in {'missing-text', 'missing-denominator', 'word-run', 'spacing', 'bad-run-style',
                'wrong-namespace', 'two-roots', 'no-fallback', 'wrong-extension', 'wrong-setting'}), (label, statuses, math.error_log)
        if label in {'missing-denominator', 'wrong-namespace'}:
            assert 'shared-math' in statuses
        records.append({'tag': formula.tag, 'issues': statuses})
    return {'host': host_ok, 'equations': records}

def verify(directory, fixtures, installed, alternate, node, catalog=None):
    records = []
    counts = Counter()
    catalogs = {family: Schemas(installed, alternate, family) for family in 'ST'}
    validators = {e + f: [catalogs[f].compile(e, n + '.xsd') for n in ('pml', 'shared-math', 'dml-main')]
                  for e in EDITIONS for f in catalogs}
    archives = {k: v for catalog in catalogs.values() for k, v in catalog.archives.items()}
    for path in sorted(directory.glob('*.json')):
        if path.name == 'standard-math.json':
            continue
        record = json.loads(path.read_text())
        label = record['label']
        family = 'S' if record['id'] == 'P084' else 'T'
        first = record.get('source', label + '.pptx')
        initial = (directory if label.endswith('-guard') or 'writes' not in record else fixtures) / first
        items = [(initial, record['sha256'], record.get('initial', record.get('reports')))]
        items.extend((directory / w['file'], w['sha256'], w['reports']) for w in record.get('writes', []))
        evidence = []
        for index, (file, digest, reports) in enumerate(items):
            assert sha256(file.read_bytes()).hexdigest() == digest
            counts['outputs' if index else 'inputs'] += 1
            targets = [(record.get('part', SLIDE), reports)]
            if 'second' in record:
                targets.append(('ppt/slides/slide2.xml', record['second']))
            with ZipFile(file) as archive:
                for part, native in targets:
                    root = xml.fromstring(archive.read(part), xml.XMLParser(resolve_entities=False, no_network=True))
                    if index and part == SLIDE:
                        if label in ('P084', 'P096'):
                            assert list(root.findall('.//' + MC + 'Fallback')[-1].itertext()) == ['(√(y))/9']
                        else:
                            box = next(root.iter('{%s}m' % A14))
                            for sibling in (box.getprevious(), box.getnext()):
                                assert ''.join(sibling.itertext()).startswith('核')
                            if label.endswith('-guard'):
                                text = ''.join(root.find('.//' + MC + 'Fallback').itertext())
                                assert 'x²' in text and '核' not in text
                    for edition, version in EDITIONS.items():
                        result = read_math(root, label, validators[edition + family], counts)
                        report = next(item for item in native if item['edition'] == version)
                        assert len(result['equations']) == report['math']['inspected']
                        valid = result['host'] and not any(eq['issues'] for eq in result['equations'])
                        assert int(not valid) == report['invalidParts']
                        evidence.append(dict(file=file.name, part=part, profile=edition + family, **result))
        records.append(dict(**record, independent=evidence))
    assert len(records) == 18 and counts['outputs'] == 12
    print(counts)
    (directory / 'standard-math.json').write_text(json.dumps({'archives': archives, 'counts': counts, 'records': records}, ensure_ascii=False) + '\n')

    if catalog:
        verify_declarations(directory, fixtures, catalogs, node, catalog)


def verify_declarations(root, fixtures, catalogs, node, catalog):
    import subprocess
    from tempfile import TemporaryDirectory
    import equations
    import equation_properties
    import equation_types

    digest = sha256(catalog.read_bytes()).hexdigest()
    support = Path(__file__).resolve().parent
    equations_dir = root / 'math-declarations'
    settings_dir = root / 'math-properties'
    with TemporaryDirectory() as directory:
        # xmlschema resolves cross-schema type references from a local directory.
        # Only materialize the named XSD members, never a complete ZIP extraction.
        schemas = Path(directory)
        for family, profile in catalogs.items():
            for edition, (_, files) in profile.profiles.items():
                where = schemas / (edition + family)
                where.mkdir()
                for filename, data in files.items():
                    (where / filename).write_bytes(data)

        equations.prepare(catalog, schemas, root, equations_dir)
        subprocess.run([node, support / 'math-declarations.mjs', equations_dir], check=True)
        equations.verify(catalog, schemas, root, equations_dir)
        subprocess.run([node, support / 'math-properties.mjs', equations_dir, settings_dir, fixtures], check=True)
        equation_properties.verify(schemas, equations_dir, settings_dir, catalog, fixtures)
        equation_types.verify(schemas, root)
        declared = set(json.loads(catalog.read_text()))
        expected = {key for key in declared if key.startswith('OM-')}
        active = set(json.loads((equations_dir / 'standard-omml.json').read_text())['accepted'])
        properties = json.loads((settings_dir / 'standard-math-properties.json').read_text())
        assert set(properties['bindings']) == {'ES', 'ET', 'IS', 'IT'}
        for bindings in properties['bindings'].values():
            assert not active.intersection(bindings)
            assert active.union(bindings) == expected
        print('Verified', len(expected), 'distinct math declarations across both families and editions')
    assert sha256(catalog.read_bytes()).hexdigest() == digest
    (root / 'catalog.sha256').write_text(digest + '\n')


if __name__ == '__main__':
    verify(*map(Path, sys.argv[1:]))
