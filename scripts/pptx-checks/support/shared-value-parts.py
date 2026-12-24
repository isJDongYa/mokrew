# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Validate the lexical corpus, all saved fields, and the guide and grid controls."""
from collections import Counter, defaultdict
from pathlib import Path
import sys
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parent))
from catalog_parts import run
from shared_declarations import cases, document, identity, source
from shared_writes import closed, edited_fields
from typed_hosts import read, resolve, write


def plan(assets, annexes, fixtures, out):
    records, _ = cases(assets, out)
    counts = Counter()
    for key, row in records.items():
        if 'members' in row:
            continue
        source(fixtures, row)
        actual = defaultdict(list)
        for entry in row['values']:
            assert 'error' not in entry
            for code, value in entry['values']:
                actual[code].append(value)
        for code, item in row['witnesses'].items():
            if item['kind'] != 'simpleType' or item['name'] == 'ST_RelationshipId':
                assert code not in actual
                continue
            expected = [v for op, k, v, valid in item['probes'] if op == 'field' and valid and k == item['attribute']]
            assert actual[code] == expected, (key, code)
            counts['values'] += len(expected)
        counts['files'] += sum('saved' in entry for entry in row['values'])
    assert counts == dict(values=4140, files=1418)
    print('Archived lexical cases', dict(counts))


def verify(assets, annexes, fixtures, out):
    records, declarations = cases(assets, out)
    counts = Counter()
    for key, row in records.items():
        if not row.get('values') and 'grid' not in row:
            continue
        original = source(fixtures, row)
        family = row['family']
        result = read(out / (key.replace('/', '-') + '.json'))
        assert len(row['values']) == len(result['values'])
        for expected, actual in zip(row['values'], result['values']):
            assert actual['values'] == expected['values']
            if 'rejectedReference' in expected:
                assert expected == actual
                counts['rejected'] += 1
                continue
            saved, prior = actual['saved'], expected['saved']
            assert saved['action'] == prior['action'] and [saved['target']] == prior['changed']
            parts = {row['witnesses'][code]['part'] for code, _ in actual['values']}
            docs = closed(out / saved['file'], saved, prior, family, annexes, parts)
            assert len(docs) == prior['checked']
            for code, value in actual['values']:
                item = row['witnesses'][code]
                doc = docs[item['part']]
                node = resolve(doc.root, item['path'])
                assert node.tag == item['tag'] and node.getroottree().getpath(node) == item['xpath']
                attr = item['attribute']
                observed = node.get(attr) if attr else node.text or ''
                assert observed == value, (key, code, observed, value)
                active = doc.active.get(identity(declarations, item), [])
                assert ((node, attr) in active) == (value is not None)
                counts['fields'] += 1
            if actual['inherited']:
                assert len(actual['inherited']) == 2
                counts['inherited'] += 1
            counts['saved'] += 1
            counts['parts'] += len(docs)
            counts['sameBytes'] += prior['sha256'] == saved['sha256']
        assert len(result['grids']) == len(row.get('grid', []))
        for saved in result['grids']:
            [prior] = [s for s in row['grid'] if s.get('pos') == saved['pos']
                       and s['file'].endswith('-' + saved['mode'] + '.pptx')]
            part = saved['part']
            doc = closed(out / saved['file'], saved, prior, family, annexes, {part})[part]
            assert saved['action'] == prior['action'] and part == prior['part']
            if saved['pos']:
                assert saved['emu'] == prior['emu']
                guide = row['witnesses']['DG-027']
                node = resolve(doc.root, guide['path'])
                assert node.tag == guide['tag'] and node.get('pos') == saved['pos']
                grid = doc.root.find('{*}gridSpacing')
                assert [int(grid.get(k)) for k in ('cx', 'cy')] == [0, 27273042316900]
            else:
                with ZipFile(original) as package:
                    base = document(package.read(part), annexes, family)
                assert edited_fields(base, doc, declarations, row, part) == prior['edited']
            counts['grid'] += 1
            counts['sameGrid'] += prior['sha256'] == saved['sha256']
    assert (counts['saved'], counts['parts'], counts['fields'], counts['rejected']) == (1418, 2318, 4134, 6)
    assert counts['grid'] == 16 and counts['inherited'] == 54
    write(out / 'independent.json', counts)
    print('Shared lexical copies', dict(counts))


run(plan, verify)
