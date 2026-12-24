# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Rebind copied fields to their XSD types and verify distinct source and pasted owners."""
from collections import Counter, defaultdict
from pathlib import Path
import re
import sys
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parent))
from catalog_parts import run
from shared_declarations import cases, document, identity, source
from shared_writes import closed
from typed_hosts import read, resolve, write


def plan(assets, annexes, fixtures, out):
    records, _ = cases(assets, out)
    assert sum(len(row.get('members', [])) for row in records.values()) == 97
    assert sum(len(row.get('transfers', [])) for row in records.values()) == 108


def owner(node):
    while node.getparent() is not None:
        parent = node.getparent()
        if parent.tag.endswith('}spTree'):
            return node.find('./*/{*}cNvPr').get('id')
        node = parent
    raise AssertionError('Missing top-level drawing')


def prior_position(node, previous):
    # Only the drawing ordinal can move. The declaration path below it,
    # the node type, original drawing IDs and insertion order stay fixed.
    shape = node
    while not shape.getparent().tag.endswith('}spTree'):
        shape = shape.getparent()
    drawings = [item for item in shape.getparent() if item.find('./*/{*}cNvPr') is not None]
    assert drawings[-1] is shape
    copies = drawings[-len(previous) - 1:-1]
    assert [owner(item) for item in copies] == previous
    offset = sum(item.tag == shape.tag for item in copies)
    actual = node.getroottree().getpath(node)
    if not offset:
        return actual
    route = shape.getroottree().getpath(shape)
    match = re.search(r'\[([0-9]+)\]$', route)
    assert match and actual.startswith(route)
    original = int(match[1]) - offset
    assert original > 1
    return route[:match.start()] + f'[{original}]' + actual[len(route):]


def member(doc, declarations, node, item, value):
    parent = identity(declarations, item)
    assert (node, item['attribute']) in doc.active[parent]
    if item.get('parameter'):
        assert node.get('type') == item['parameter']
    union = doc.schema.maps.types[parent[1]]
    target = declarations[item['declaration']]['model'][item['family']]['target']
    valid = {kind.name for kind in union.member_types if kind.is_valid(value)}
    assert '{' + target + '}' + item['name'] in valid
    assert len(valid) == 1 or 'parameter' in item


def transferred(base, first, second, field, item, witnesses, declarations, edits, previous):
    for code, context in witnesses.items():
        if context['part'] != field['part']:
            continue
        route = context['path']
        if item['path'][:len(route)] != route:
            continue
        attr = context['attribute']
        if context['kind'] in ('simpleType', 'attribute') and (route != item['path'] or field['key'] != attr):
            continue
        new_route = field['path'][:len(field['path']) - len(item['path']) + len(route)]
        if field['part'] == field['target'] and route == new_route:
            continue
        control, copy = resolve(first.root, route), resolve(second.root, new_route)
        assert control.tag == copy.tag == context['tag']
        left = (control.getroottree().getpath(control), attr)
        right = (copy.getroottree().getpath(copy), attr)
        kind = identity(declarations, context)
        before = base.fields(*kind)[context['xpath'], attr]
        assert first.fields(*kind)[left] == before
        after = second.fields(*kind)[right]
        assert after != before
        target = [prior_position(copy, previous), attr] if first is second else list(right)
        edits.setdefault(code, dict(changedBy=field['id'], control=list(left), target=target,
                                    part=field['target'], before=before, after=after))
    assert field['id'] in edits


def verify(assets, annexes, fixtures, out):
    records, declarations = cases(assets, out)
    counts = Counter()
    isolated = out.name == 'pptx-shared-isolated'
    for key, row in records.items():
        actions = row.get('members', row.get('transfers'))
        if not actions:
            continue
        family = row['family']
        results = read(out / (key.replace('/', '-') + '.json'))
        assert len(actions) == len(results)
        with ZipFile(source(fixtures, row)) as package:
            bases = {part: document(package.read(part), annexes, family)
                     for part in {f['part'] for item in actions for f in item['fields']}}
        seen = defaultdict(set)
        previous = defaultdict(list)
        for action, result in zip(actions, results):
            assert all(action[k] == result[k] for k in ('shapeId', 'copyId', 'slideId'))
            assert len(action['writes']) == len(result['writes']) == 2
            preceding = previous[action['slideId']]
            assert preceding == result['priorCopies']
            assert len(action['fields']) == len(result['paths'])
            fields = []
            for field, path in zip(action['fields'], result['paths']):
                route = list(field['path'])
                if field['part'] == field['target']:
                    item = row['witnesses'][field['id']]
                    [depth] = [i for i, n in enumerate(route) if item['path'][i] != n]
                    route[depth] += len(preceding)
                    if preceding:
                        counts['movedRoutes'] += 1
                assert route == path
                fields.append(dict(field, path=path))
            parts = {field[key_] for field in fields for key_ in ('part', 'target')}
            for saved in result['writes']:
                [prior] = [r for r in action['writes'] if r['file'].endswith('-' + saved['mode'] + '.pptx')]
                docs = closed(out / saved['file'], saved, prior, family, annexes, parts)
                edits = {}
                for field in fields:
                    item = row['witnesses'][field['id']]
                    first, second = docs[field['part']], docs[field['target']]
                    primary = resolve(first.root, item['path'])
                    pasted = resolve(second.root, field['path'])
                    assert primary.tag == pasted.tag == item['tag'] and primary is not pasted
                    assert field['before'] != field['value']
                    if first is second:
                        assert (owner(primary), owner(pasted)) == (action['shapeId'], action['copyId'])
                    else:
                        assert field['path'] == item['path']
                    for doc, node, value in ((first, primary, field['before']), (second, pasted, field['value'])):
                        actual = node.get(field['key']) if field['key'] else node.text or ''
                        assert actual == value
                        if node is pasted or 'members' in row:
                            assert ['field', field['key'], value, True] in item['probes']
                        if 'members' in row:
                            member(doc, declarations, node, item, value)
                            seen[field['id']].add(value)
                    if 'members' not in row:
                        transferred(bases[field['part']], first, second, field, item, row['witnesses'], declarations, edits, preceding)
                        counts['copiedFields'] += 1
                assert action.get('edited', {}) == edits
                counts['typedDeltas'] += len(edits)
                counts['parts'] += len(docs)
                counts['copies'] += 1
                counts['sameBytes'] += prior['sha256'] == saved['sha256']
            if 'members' not in row and not isolated:
                preceding.append(action['copyId'])
        if 'members' in row:
            for code, item in row['witnesses'].items():
                assert seen[code] == set(item['values'])
                counts['memberValues'] += len(seen[code])
    assert (counts['copies'], counts['parts'], counts['typedDeltas']) == (410, 638, 1508)
    assert counts['copiedFields'] == 938 and counts['memberValues'] == 264
    assert counts['movedRoutes'] == (0 if isolated else 69)
    write(out / 'independent.json', counts)
    print('Shared declaration copies', dict(counts))


run(plan, verify)
