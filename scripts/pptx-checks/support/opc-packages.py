# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Verify logical ZIP members, relationships and content types against the ECMA annex."""
from collections import Counter
from hashlib import sha256
from json import dumps, loads
from pathlib import Path
from posixpath import basename, dirname, join, normpath
from subprocess import check_output
from urllib.parse import unquote, urljoin, urlsplit
from zipfile import ZipFile
import re
import sys

from lxml import etree as xml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from schema_archives import Schemas

if not __debug__:
    raise RuntimeError('Run Python with assertions enabled.')
out, catalog, annex, iri, custom, preview, regression, installed, alternate = map(Path, sys.argv[1:])
sources = loads((catalog / '来源与版本.json').read_text())
parser = xml.XMLParser(resolve_entities=False, no_network=True, remove_comments=True, remove_pis=True)


def sha(data):
    return sha256(data).hexdigest()


def document(data):
    return xml.fromstring(data, parser)


# The original annex is supplied offline, independently of the validator
# embedded in the application. Pin the archive and each individual member.
annex_hash = sha(annex.read_bytes())
assert annex_hash == 'e5a0a7c1f43ac8b8f66d850f48545c2ead09f6d632bb8539fab79962c7fd55df'
with ZipFile(annex) as package:
    assert package.testzip() is None
    assert sorted(package.namelist()) == sorted(sources['PK'])
    for name, digest in sources['PK'].items():
        assert sha(package.read(name)) == digest
    validators = {model: xml.XMLSchema(document(package.read('opc-' + model + '.xsd')))
                  for model in ('contentTypes', 'relationships')}


ascii_fold = str.maketrans('ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz')


def key(path):
    return re.sub('(?:%[8-9a-fA-F][a-fA-F0-9])+', lambda m: unquote(m[0], errors='strict'), path).translate(ascii_fold)


def checked(path, digest):
    assert sha(path.read_bytes()) == digest
    return path


def logical(file):
    parts = {}
    pieces = {}
    with ZipFile(file) as package:
        assert package.testzip() is None
        assert len(package.namelist()) == len(set(package.namelist()))
        for path in package.namelist():
            if path.endswith('/'):
                continue
            item = re.fullmatch('(.+)/\\[(\\d+)\\](\\.last)?\\.piece', path, re.I | re.ASCII)
            if item:
                pieces.setdefault(key(item[1]), []).append((int(item[2]), bool(item[3]), item[1], package.read(path)))
            else:
                parts[path] = package.read(path)
    for sequence in pieces.values():
        sequence.sort()
        assert all((n == i and last == (i == len(sequence) - 1) for i, (n, last, _, _) in enumerate(sequence)))
        assert sequence[0][2] not in parts
        parts[sequence[0][2]] = b''.join((item[3] for item in sequence))
    assert len({key(path) for path in parts}) == len(parts)
    return parts


def inspect_package(parts, counts):
    validators['contentTypes'].assertValid(document(parts['[Content_Types].xml']))
    counts['contentTypes'] += 1
    issues = {}
    for part, data in parts.items():
        if not part.endswith('.rels'):
            continue
        counts['relationships'] += 1
        model = validators['relationships']
        root = document(data)
        if model.validate(root):
            continue
        # The source catalog deliberately includes an invalid external URI.
        # No other validation failure is expected in these relationship files.
        diagnostics = []
        for error in model.error_log:
            namespaces = {n: uri for node in root.iter() for n, uri in node.nsmap.items() if n}
            node, = root.xpath(error.path, namespaces=namespaces)
            assert node.get('Id') == 'invalidExampleUri'
            assert node.get('Target') == 'https://example.com/a%Q0'
            assert 'xs:anyURI' in error.message
            diagnostics.append(dict(xpath=error.path, reason=error.message, id=node.get('Id'), target=node.get('Target')))
        issues[part] = diagnostics
        counts['invalidTargets'] += len(diagnostics)
    return issues


def pack_iris():
    counts = Counter()
    report = loads((iri / 'pack-iri-trace.json').read_text())
    protocol = report['positive']
    initial = logical(checked(iri / 'source.pptx', protocol['source']))
    assert initial['Evidence/SPLIT.bin'] == b'segment1segment2'
    assert initial['evidence/a!b.bin'] != initial['evidence/a%21b.bin']
    assert initial['Evidence/%C3%89.bin'] != initial['Evidence/%C3%A9.bin']
    assert len(report['cases']) == 30
    for row in report['cases']:
        checked(iri / ('invalid-' + row['kind'] + '.pptx'), row['sha256'])
        assert row['message']
        counts['rejected'] += 1
    assert inspect_package(initial, counts) == {}
    assert len(protocol['saved']) == 2
    assert {row['archiveMode'] for row in protocol['saved']} == {'full', 'incremental'}
    checked(iri / 'protected.pptx', protocol['protectedHash'])
    for row in protocol['saved']:
        data = logical(checked(iri / (row['archiveMode'] + '.pptx'), row['hash']))
        slide = 'ppt/slides/slide1.xml'
        assert set(initial) == set(data)
        assert [name for name in data if data[name] != initial[name]] == [slide]
        assert document(data[slide]).get('show') in ('0', 'false')
        assert inspect_package(data, counts) == {}
        links = {}
        for part in ['_rels/.rels', 'ppt/slides/_rels/slide1.xml.rels']:
            doc = document(data[part])
            for node in doc:
                if node.get('Id').startswith('rPack-'):
                    links[part, node.get('Id')] = (node.get('Target'), node.get('TargetMode', 'Internal'))
        assert len(links) == len(protocol['cases']) == 13
        mapping = {key(path): path for path in data}
        for case in protocol['cases']:
            part = case['part']
            target, mode = links[part, case['id']]
            assert target == case['target'] and mode == case['mode']
            counts['links'] += 1
            if mode == 'External':
                assert target.startswith('pack://')
                assert unquote(urlsplit(target).netloc.replace(',', '/')) == 'https://example.org/samples/morning.pptx'
                continue
            base = 'https://package.invalid/' + (slide if part != '_rels/.rels' else '')
            resolved = urlsplit(urljoin(base, target))
            assert mapping[key(resolved.path[1:])] == case['path']
            suffix = ('?' + resolved.query if resolved.query else '') + ('#' + resolved.fragment if resolved.fragment else '')
            assert suffix == case['suffix']
            counts['internal'] += 1
        counts['outputs'] += 1
    for family in ('strict', 'transitional'):
        detail = loads((custom / (family + '-custom-xml.json')).read_text())
        profiles = Schemas(installed, alternate, family[0].upper())
        for profile, digest in profiles.archives.items():
            assert sources['zipSha256'][profile] == digest
        assert len(detail['saved']) == 2
        for saved in detail['saved']:
            content = logical(checked(custom / saved['name'], saved['sha256']))['customXml/relationship-properties.xml']
            original = document(content)
            assert original.tag == '{' + detail['prose'] + '}datastoreItem'
            assert original[0][0].get('{' + detail['prose'] + '}uri') == 'urn:changed'
            normalized = document(content.replace(detail['prose'].encode(), detail['schema'].encode()))
            for edition in 'EI':
                namespace, schema = profiles.compile(edition, 'shared-customXmlDataProperties.xsd')
                assert namespace == '{' + detail['schema'] + '}'
                assert not schema.validate(original)
                schema.assertValid(normalized)
                counts['checkedNamespaceProjections'] += 1
    assert counts['checkedNamespaceProjections'] == 8
    assert counts['links'] == 26 and counts['internal'] == 24
    assert counts['contentTypes'] == 3 and counts['relationships'] == 54
    print('PK-07', dict(counts))
    return counts
root = '_rels/.rels'
types = '[Content_Types].xml'
rel = 'http://schemas.openxmlformats.org/package/2006/relationships'
opc = rel + '/metadata/thumbnail'
strict = 'http://purl.oclc.org/ooxml/officeDocument/relationships/metadata/thumbnail'


def relationships(part):
    return join(dirname(part), '_rels', basename(part) + '.rels')


def links(parts, part):
    return [node for node in document(parts[relationships(part)]) if node.get('Type') in (opc, strict)]


def slide(parts):
    ref = next((r for r in document(parts[root]) if r.get('Type').endswith('/officeDocument')))
    presentation = ref.get('Target').lstrip('/')
    active = document(parts[presentation]).find('{*}sldIdLst')[0]
    target = next((v for k, v in active.attrib.items() if k.endswith('}id')))
    link = next((node for node in document(parts[relationships(presentation)]) if node.get('Id') == target))
    return normpath(join(dirname(presentation), link.get('Target'))).lstrip('/')


def thumbnails():
    counts = Counter()
    reports = loads((preview / 'thumbnails.json').read_text())['results']
    by_tag = {r['tag']: r for r in reports}
    plan = loads((preview / 'plan.json').read_text())
    assert len(plan) == len(reports) == len(by_tag) == 22
    images = {}
    results = []
    for row in plan:
        tag = row['tag']
        report = by_tag[tag]
        data = logical(checked(preview / (tag + '.pptx'), report['sha256']))
        expected = inspect_package(data, counts)
        assert report['base'] == row['base']
        if row.get('error'):
            assert not report['saved']
            for check in report['checks']:
                assert [issue['code'] for issue in check['issues']] == [row['error']]
            counts['adverse'] += 1
        else:
            initial = slide(data)
            targets = {}
            for part in ('', initial):
                for link in links(data, part):
                    dest = normpath(join(dirname(part), link.get('Target'))).lstrip('/')
                    assert dest in data and link.get('TargetMode', 'Internal') == 'Internal'
                    assert len(links(data, part)) == 1
                    image = data[dest]
                    digest = sha(image)
                    if digest not in images:
                        temp = out / (digest + Path(dest).suffix)
                        temp.write_bytes(image)
                        detail = check_output(['sips', '-g', 'format', '-g', 'pixelWidth', '-g', 'pixelHeight', str(temp)], text=True)
                        mime = 'image/' + re.search('format: (\\w+)', detail)[1]
                        width, height = [int(re.search('pixel' + key + ': (\\d+)', detail)[1]) for key in ['Width', 'Height']]
                        assert min(width, height) > 0
                        images[digest] = (mime, width, height)
                    mime, width, height = images[digest]
                    manifest = document(data[types])
                    assert any(item.get('ContentType') == mime and (
                        item.get('PartName') == '/' + dest or item.get('Extension') == dest.rsplit('.', 1)[1]
                    ) for item in manifest)
                    targets[part or '/'] = dict(path=dest, kind=link.get('Type'), id=link.get('Id'),
                                                sha256=digest, mime=mime, width=width, height=height)
            assert len(targets) == report['packageLinks'] + report['partLinks']
            report['targets'] = targets
            assert len(report['saved']) == 2
            for saved in report['saved']:
                path = preview / (saved['file'] + '.pptx')
                assert sha(path.read_bytes()) == saved['sha256']
                after = logical(path)
                counts['saved'] += 1
                assert slide(after) == saved['cover'] != initial
                assert after[root] == data[root]
                assert inspect_package(after, counts) == expected
                for part in ('', initial):
                    assert [dict(r.attrib) for r in links(data, part)] == [dict(r.attrib) for r in links(after, part)]
                for ref in targets.values():
                    assert sha(after[ref['path']]) == ref['sha256']
                for part in data:
                    if part.startswith('docProps/') and 'thumbnail' in part:
                        assert data[part] == after[part]
        results.append(report)
    assert counts['saved'] == 20 and counts['adverse'] == 12
    assert counts['contentTypes'] == 42 and counts['relationships'] == 701
    assert counts['invalidTargets'] == 18 and len(images) == 2
    print('PK-11', dict(counts))
    return dict(counts=counts, images=images, results=results)


def diagnostic_pairs():
    """Recheck all OPC parts in the existing DV-04 packets against the full annex."""
    counts = Counter()
    entries = loads((regression / 'parent-checks.json').read_text())['files']
    previous = loads((regression / 'independent.json').read_text())['results']
    assert len(entries) == len(previous) == 60
    pairs = []
    for entry, record in zip(entries, previous):
        assert entry['path'] == record['path']
        folder = regression / entry['group']
        before = folder / 'parents' / (entry['parent'] + '.pptx')
        if entry.get('opening'):
            before = folder / entry['file']
        saved = folder / 'pptx-source-inspection' if entry['group'] == 'source-inspection' else folder
        after = checked(saved / Path(entry['path']).name, entry['sha256'])
        if 'plain' in entry:
            after = checked(folder / 'parents' / (entry['plain'] + '.pptx'), entry['plain'])
        checked(before, entry['parent'])
        original = inspect_package(logical(before), counts)
        current = inspect_package(logical(after), counts)
        for edition in ('ecma-2016', 'iso-2026'):
            expected = [r for r in record['checks'] if r['part'].endswith('.rels') and r['edition'] == edition]
            assert original == {r['part']: r['before'] for r in expected if r['before']}
            assert current == {r['part']: r['after'] for r in expected if r['after']}
        if 'prior' in entry:
            prior = entry['prior']['parent']
            earlier = checked(folder / 'parents' / (prior + '.pptx'), prior)
            assert inspect_package(logical(earlier), counts) == original
            counts['intermediates'] += 1
        pairs.append(dict(path=entry['path'], parent=entry['parent'], saved=entry['sha256'],
                          before=original, after=current))
    assert counts['contentTypes'] == 122 and counts['relationships'] == 2145
    assert counts['intermediates'] == 2
    assert counts['invalidTargets'] == 42
    print('DV-04 full OPC checks on affected cases', dict(counts))
    return dict(counts=counts, pairs=pairs)


report = dict(annex=annex_hash, schemas=sources['PK'], iri=pack_iris(),
              thumbnails=thumbnails(), parents=diagnostic_pairs())
(out / 'opc.json').write_text(dumps(report, ensure_ascii=False) + '\n')
