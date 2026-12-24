# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Verify actual mixed-style PDF output independently of the editor."""
import hashlib
import json
from pathlib import Path
import sys
import pikepdf


def digest(data):
    return hashlib.sha256(data).hexdigest()


def inspect(file):
    rows, images = [], []
    with pikepdf.open(file) as doc:
        assert len(doc.pages) == 1 and not doc.check_pdf_syntax()
        page = doc.pages[0]
        state = {}
        for operands, operator in pikepdf.parse_content_stream(page):
            op = str(operator)
            if op == 'Tf':
                font = page.Resources.Font[operands[0]]
                state['face'] = str(font.BaseFont)
                state['size'] = float(operands[1])
            elif op == 'rg':
                state['color'] = list(map(float, operands))
            elif op == 'Tm':
                state['matrix'] = list(map(float, operands))
            elif op == 'cm':
                state['placement'] = list(map(float, operands))
            elif op == 'Tj':
                rows.append({'text': str(operands[0]), **state})
            elif op == 'Do':
                resource = page.Resources.XObject[operands[0]]
                images.append({'name': str(operands[0]), 'sha': digest(resource.read_raw_bytes()),
                               'placement': state['placement']})
    return rows, images


original, first, final = map(Path, sys.argv[1:])
before, images = inspect(original)
single, original_images = inspect(first)
multiple, persisted_images = inspect(final)
assert images == original_images == persisted_images and len(images) == 1
assert [x['text'] for x in single[1:4]] == ['Plai', 'LZ-X ', 'Italic']
assert [x['text'] for x in multiple[1:5]] == ['Plai', 'LZFirst', 'SecondX ', 'Italic']
assert multiple[:1] + multiple[5:] == before[:1] + before[4:] == single[:1] + single[4:]
for row, index, y in zip(multiple[1:5],[1,2,2,3],[264.,264.,236.4,208.8]):
    for k in ['face','size','color']:
        assert row[k] == single[index][k] == before[index][k]
    assert row['matrix'][:4] == before[index]['matrix'][:4]
    assert abs(row['matrix'][5] - y) < .01 and row['matrix'][4] > 262
print(json.dumps({'inputs': {p.name:digest(p.read_bytes()) for p in [original,first,final]},
                  'runs':multiple, 'images':images}, indent=2))
