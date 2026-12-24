# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Replay catalogued differences on real donors and verify their imported declarations."""
from collections import Counter, defaultdict
from pathlib import Path
from posixpath import dirname, basename, normpath, join
import re
import sys
from zipfile import ZipFile, ZIP_DEFLATED

from lxml import etree as xml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from catalog_parts import run
from declaration_cases import DECLARATIONS, SOURCES
from typed_hosts import digest, read, write, resolve
from typed_probes import Document, parse


def references(out):
    index = read(out / 'references.json')
    references = []
    for file in index:
        path = Path(file)
        assert digest(path.read_bytes()) == index[file]
        references.append(read(path))
    cases, prior = references
    assert len(cases['records']) == 53
    assert len(cases['accepted']) == 141
    return cases, prior


def link_file(part):
    return join(dirname(part), '_rels', basename(part) + '.rels')


def read_link(package, part, key):
    links = parse(package.read(link_file(part)))
    [match] = [node for node in links if node.get('Id') == key]
    return dict(match.attrib)


def shifted_relationships(package, changed, root, part, edits):
    if not edits:
        return
    path = link_file(part)
    links = parse(package.read(path))
    for before, after in edits.items():
        [link] = [node for node in links if node.get('Id') == before]
        assert not link.get('Type').endswith('/slide')
        assert after == 'rVerify' + digest((part + '#' + before).encode())[:16]
        assert not any(node.get('Id') == after for node in links)
        link.set('Id', after)
    changed[path] = links
    for node in root.iter():
        for name, old in node.attrib.items():
            if '/relationships}' in name and old in edits:
                node.set(name, edits[old])


def child(tag, family):
    drawing = ('http://purl.oclc.org/ooxml/drawingml/main' if family == 'S'
               else 'http://schemas.openxmlformats.org/drawingml/2006/main')
    diagram = drawing.replace('/main', '/diagram')
    chart = drawing.replace('/main', '/chart')
    examples = {
        'cxnSpLocks': '<a:cxnSpLocks noMove="1"/>',
        'grpSpLocks': '<a:grpSpLocks noResize="1"/>',
        'graphicFrameLocks': '<a:graphicFrameLocks noMove="1"/>',
        'solidFill': '<a:solidFill><a:srgbClr val="147C39"/></a:solidFill>',
        'ln': '<a:ln w="25400"><a:solidFill><a:srgbClr val="621759"/></a:solidFill></a:ln>',
        'fillRect': '<a:fillRect l="2%"/>',
        'blur': '<a:blur rad="12500"/>',
        'lvl1pPr': '<a:lvl1pPr algn="ctr"/>',
        'rule': '<dgm:rule type="w" val="180"/>',
        'sp3d': '<a:sp3d z="12700"/>',
        'spPr': '<c:spPr><a:ln w="19050"/></c:spPr>',
        'manualLayout': '<c:manualLayout><c:x val="0.25"/><c:y val="0.2"/></c:manualLayout>',
    }
    item = examples[xml.QName(tag).localname]
    wrapper = f'<root xmlns:a="{drawing}" xmlns:dgm="{diagram}" xmlns:c="{chart}">{item}</root>'
    result = parse(wrapper.encode())[0]
    assert result.tag == tag
    return result


def value(node, key):
    if key == '#child':
        return [n.tag for n in node]
    return node.get(key) if key else node.text


def independent_item(source, donor, separate, previous, new):
    # The source has exactly one use of this datastore identity, on the
    # properties element. Retain the conflicting donor as a negative case.
    with ZipFile(source) as original, ZipFile(donor) as incoming:
        part = 'customXml/relationship-properties.xml'
        data = incoming.read(part)
        assert original.read(part) == data
        for value in (previous, new):
            occurrences = sum(incoming.read(name).lower().count(value.lower().encode())
                              for name in incoming.namelist())
            assert occurrences == int(value == previous)
        root = parse(data)
        key = '{' + xml.QName(root).namespace + '}itemID'
        assert root.get(key) == previous
        updated = data.replace(previous.encode(), new.encode())
        assert parse(updated).get(key) == new
        with ZipFile(separate, 'w', compression=ZIP_DEFLATED) as package:
            for name in incoming.namelist():
                package.writestr(name, updated if name == part else incoming.read(name))


def plan(assets, annexes, fixtures, out):
    records, _ = references(out)
    sources = {i['id']: i for i in read(assets / SOURCES)['records']}
    plans = []
    for code, trial in records['records'].items():
        assert re.fullmatch('P[0-9]{3}', code)
        family, original = trial['family'], trial['input']
        assert sources[code]['name'] == original['name']
        source = fixtures / original['name']
        assert digest(source.read_bytes()) == sources[code]['hash'] == original['sha256']
        donor = out / (code + '-donor.pptx')
        changes = defaultdict(dict)
        # Several declarations can describe the same field. Apply each change
        # once, and fail if overlapping descriptions request different values.
        for field in trial['fields']:
            for edit in field['changes']:
                index = tuple(edit['route']), edit['attribute']
                assert changes[field['part']].setdefault(index, edit) == edit
        with ZipFile(source) as package:
            altered = {}
            for part, edits in changes.items():
                root = parse(package.read(part))
                relationships = {}
                for (path, key), edit in edits.items():
                    node = resolve(root, path)
                    assert value(node, key) == edit['before'] != edit['after']
                    new = edit['after']
                    if key == '#child':
                        assert not len(node) and len(new) == 1
                        node.append(child(new[0], family))
                    elif '/relationships}' in (key or ''):
                        assert relationships.setdefault(edit['before'], new) == new
                    elif key:
                        node.set(key, new)
                    else:
                        node.text = new
                shifted_relationships(package, altered, root, part, relationships)
                Document(root, annexes, family)
                altered[part] = root
            binding = trial['binding']
            if binding:
                owner = link_file(binding['owner'])
                links = parse(package.read(owner))
                [link] = [r for r in links if r.get('Type').endswith('/theme')]
                assert link.get('Target') == binding['old'] and binding['target'] in altered
                link.set('Target', '/' + binding['target'])
                altered[owner] = links
            assert set(altered) <= set(package.namelist())
            with ZipFile(donor, 'w', compression=ZIP_DEFLATED) as destination:
                for file in package.namelist():
                    data = (xml.tostring(altered[file], encoding='utf-8', xml_declaration=True)
                            if file in altered else package.read(file))
                    destination.writestr(file, data)
        conflict = None
        if code == 'P222':
            previous = '{81F880BB-BB6F-4981-ACF0-1B8EE711B9CF}'
            new = '{020F4FC9-8ABD-4A50-97B3-84BDDE425558}'
            conflict = dict(file=donor.name, hash=digest(donor.read_bytes()), previous=previous, new=new)
            separate = out / (code + '-independent.pptx')
            independent_item(source, donor, separate, previous, new)
            donor = separate
        plans.append(dict(id=code, family=family, original=original, donor=donor.name,
                          hash=digest(donor.read_bytes()), conflict=conflict,
                          fields=trial['fields'], expected=trial['operation']))
    write(out / 'plans.json', plans)
    print('Import donors', len(plans), 'declaration bindings', sum(len(r['fields']) for r in plans))


def relation(package, part, target, edit):
    first = read_link(package, part, edit['before'])
    copied = read_link(package, target, edit['after'])
    assert edit['relationship'] == dict(original=first, copied=copied)
    assert first['Type'] == copied['Type']
    mode = first.get('TargetMode', 'Internal')
    assert mode == copied.get('TargetMode', 'Internal')
    if mode == 'External':
        assert first['Target'] == copied['Target']
    else:
        start, end = (normpath(join(dirname(owner), link['Target'])).lstrip('/')
                      for owner, link in ((part, first), (target, copied)))
        assert start in package.namelist() and end in package.namelist()
        assert re.sub(r'-import[0-9]+(?=\.[^/.]+$)', '', end) == start


def coverage(prior, links):
    accepted = {}
    for key, state in prior['coverage'].items():
        gaps = {err for row in state['families'].values() for err in row['missing']}
        if state['covered'] or gaps != {'no directed write with a second reference'}:
            continue
        done = {}
        for family, current in state['families'].items():
            code = current['source']
            witness = prior['records'][code]['witnesses'][key]
            assert not witness['omitted'] and witness['report']['rejected']
            if not current['missing']:
                assert current['paths']
                done[family] = dict(prior=code, paths=current['paths'])
            elif links[key, family]:
                done[family] = dict(prior=code, imports=links[key, family])
        if done.keys() == state['families'].keys():
            accepted[key] = done
    return accepted


def verify(assets, annexes, fixtures, out):
    records, prior = references(out)
    declarations = read(assets / DECLARATIONS)
    stats, links, observed = Counter(), defaultdict(list), []
    plans = read(out / 'plans.json')
    assert [r['id'] for r in plans] == list(records['records'])
    for trial in plans:
        code, family = trial['id'], trial['family']
        result = read(out / (code + '.json'))
        baseline = records['records'][code]
        source = fixtures / trial['original']['name']
        donor = out / trial['donor']
        assert digest(source.read_bytes()) == baseline['input']['sha256']
        assert digest(donor.read_bytes()) == trial['hash']
        for key in ('command', 'imported', 'targets', 'unreachable'):
            assert result[key] == baseline['operation'][key], (code, key)
        assert not result['unreachable']
        assert len(result['writes']) == 2
        assert {entry['archiveMode'] for entry in result['writes']} == {'incremental', 'full'}
        stats['operations'] += 1
        stats['slides'] += len(result['imported'])
        selected = defaultdict(list)
        for i, item in enumerate(baseline['fields']):
            selected[item['part']].append(item)
            links[item['id'], family].append([code, i])
            stats['bindings'] += 1
        assert selected.keys() == result['targets'].keys()
        with ZipFile(source) as original, ZipFile(donor) as altered:
            controls = {part: [Document(parse(archive.read(part)), annexes, family)
                               for archive in (original, altered)] for part in selected}
            for write_record in result['writes']:
                copy = out / write_record['file']
                assert digest(copy.read_bytes()) == write_record['sha256']
                stats['files'] += 1
                with ZipFile(copy) as archive:
                    if trial['conflict']:
                        assert result['conflictRefused']
                        original_path = 'customXml/relationship-properties.xml'
                        incoming_path = 'customXml/relationship-properties-import1.xml'
                        assert archive.read(original_path) == original.read(original_path)
                        assert archive.read(incoming_path) == altered.read(original_path)
                    for part, target in result['targets'].items():
                        assert part != target and archive.read(part) == original.read(part)
                        base, incoming = controls[part]
                        final = Document(parse(archive.read(target)), annexes, family)
                        stats['parts'] += 2
                        for edition in 'EI':
                            stats[edition + family] += 2
                        for item in selected[part]:
                            name = declarations[item['id']]
                            model = name['model'][family]
                            owner = '{' + model['target'] + '}' + name['name']
                            anchor = item['xpath'], item['attribute']
                            a, b, c = [doc.fields(model['tag'], owner)[anchor] for doc in (base, incoming, final)]
                            assert a != b and b == c, (code, item['id'], anchor)
                            assert dict(before=a, donor=b, after=c) == item['typed'], (code, item['id'], anchor)
                            if item['id'] in ('DS-090', 'DS-096'):
                                node = resolve(final.root, item['path'])
                                attr = item['attribute']
                                valid = node.get(attr)
                                assert len(valid.split()) == 2 and item['badTokenRejected']
                                node.set(attr, valid + ' @unknown')
                                assert all(not validator.validate(final.root) for validator in final.validators)
                                node.set(attr, valid)
                            for edit in item['changes']:
                                key, path = edit['attribute'], edit['route']
                                old, changed, written = [value(resolve(doc.root, path), key)
                                                         for doc in (base, incoming, final)]
                                assert old == edit['before'] != edit['after'] == changed == written
                                if '/relationships}' in (key or ''):
                                    relation(archive, part, target, edit)
                            observed.append([code, write_record['archiveMode'], target, item['id'], item['xpath'], a, b, c])
    accepted = coverage(prior, links)
    assert accepted == records['accepted']
    stats['new_declarations'] = len(accepted)
    assert stats == records['counts'], stats
    assert len(observed) == 1148
    write(out / 'independent.json', dict(counts=stats, accepted=accepted, bindings=observed))
    print('Import checks', dict(stats))


run(plan, verify)
