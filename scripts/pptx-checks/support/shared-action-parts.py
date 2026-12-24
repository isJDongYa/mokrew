# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Recompute directed field changes and unchanged siblings from saved packages."""
from collections import Counter
from pathlib import Path
import sys
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parent))
from catalog_parts import run
from shared_declarations import cases, document, source
from shared_writes import closed, edited_fields
from typed_hosts import read, write


def plan(assets, annexes, fixtures, out):
    records, _ = cases(assets, out)
    actions = [item for row in records.values() for item in row.get('directed', [])]
    assert len(actions) == 336 and sum('unavailable' in r for r in actions) == 27


def verify(assets, annexes, fixtures, out):
    records, declarations = cases(assets, out)
    counts = Counter()
    for key, row in records.items():
        if not row.get('directed'):
            continue
        actions = read(out / (key.replace('/', '-') + '.json'))
        assert len(actions) == len(row['directed'])
        family = row['family']
        with ZipFile(source(fixtures, row)) as package:
            initial = {name: package.read(name) for name in package.namelist() if not name.endswith('/')}
        base = {}
        for prior, step in zip(row['directed'], actions):
            assert step['action'] == prior['action']
            if 'unavailable' in prior:
                assert step['unavailable'] == prior['unavailable'] and 'writes' not in step
                counts['rejected'] += 1
                continue
            counts['actions'] += 1
            origin, target = step['part'], step['actualPart']
            assert (origin, target) == (prior['part'], prior['actualPart'])
            if origin not in base:
                base[origin] = document(initial[origin], annexes, family)
            assert len(step['writes']) == len(prior['writes']) == 2
            for saved in step['writes']:
                [earlier] = [r for r in prior['writes'] if r['file'].endswith('-' + saved['mode'] + '.pptx')]
                path = out / saved['file']
                actual = closed(path, saved, earlier, family, annexes, {target})[target]
                edits = edited_fields(base[origin], actual, declarations, row, origin, origin != target)
                assert edits == prior['edited'], (key, saved['file'], edits.keys(), prior['edited'].keys())
                with ZipFile(path) as package:
                    final = {name: package.read(name) for name in package.namelist() if not name.endswith('/')}
                changed = sorted(n for n in initial.keys() | final.keys() if initial.get(n) != final.get(n))
                assert changed == saved['changed'] == sorted(earlier['changed'])
                if origin != target:
                    assert initial[origin] == final[origin] and target not in initial
                    counts['split'] += 1
                counts['typedDeltas'] += len(edits)
                counts['controls'] += sum(edit['retained'] for edit in edits.values())
                counts['copies'] += 1
                counts['sameBytes'] += earlier['sha256'] == saved['sha256']
    assert (counts['actions'], counts['rejected'], counts['copies'], counts['split']) == (309, 27, 618, 6)
    assert counts['typedDeltas'] == 176
    write(out / 'independent.json', counts)
    print('Shared declaration writes', dict(counts))


run(plan, verify)
