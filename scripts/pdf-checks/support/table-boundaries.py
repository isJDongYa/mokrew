# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent cold checks for the localized, single-cell desktop edits."""
import hashlib
import json
from pathlib import Path
import sys

import numpy as np
import pikepdf
import pymupdf

folder = Path(sys.argv[1])
def pixel_array(page):
    pixmap = page.get_pixmap(matrix=pymupdf.Matrix(2, 2))
    return np.frombuffer(pixmap.samples, np.uint8).reshape(pixmap.height, pixmap.width, 3)


def program(page):
    return [([str(a) for a in args], str(op)) for args, op in pikepdf.parse_content_stream(page)]


def inspect(first, second):
    with pikepdf.open(first, attempt_recovery=False) as before, pikepdf.open(second, attempt_recovery=False) as after:
        assert not after.check_pdf_syntax()
        assert len(before.pages) == len(after.pages)
        a, b = program(before.pages[0]), program(after.pages[0])
        assert len(a) == len(b)
        delta = [(x, y) for x, y in zip(a, b) if x != y]
        assert delta in [ [((['940 kg'], 'Tj'), (['960 kg'], 'Tj'))], [((['24'], 'Tj'), (['28'], 'Tj'))] ]
        for i in range(1, len(before.pages)):
            assert program(before.pages[i]) == program(after.pages[i])
    with pymupdf.open(first) as before, pymupdf.open(second) as after:
        a, b = pixel_array(before[0]), pixel_array(after[0])
        y, x = np.where((a != b).any(axis=2))
        assert len(x)
        bounds = [float(x.min()/2), float((len(a)-y.max()-1)/2), float((x.max()+1)/2), float((len(a)-y.min())/2)]
        target = [164, 144, 198, 157] if delta[0][0][0][0] == '940 kg' else [180, 384, 193, 397]
        assert all(v >= t for v, t in zip(bounds[:2], target[:2]))
        assert all(v <= t for v, t in zip(bounds[2:], target[2:]))
        for i in range(1, len(before)):
            assert np.array_equal(pixel_array(before[i]), pixel_array(after[i]))
    return dict(source=hashlib.sha256(first.read_bytes()).hexdigest(), saved=hashlib.sha256(second.read_bytes()).hexdigest(),
                operation=delta, pixel_count=len(x), changed_bounds=bounds, target=target)


if (folder / 'revised.pdf').exists():
    result = inspect(folder / 'original.pdf', folder / 'revised.pdf')
else:
    result = {}
    for path in sorted(folder.glob('amount-*.pdf')):
        label = path.stem.split('-', 1)[1]
        sample = json.loads((folder / ('cell-' + label + '.json')).read_text())['name']
        result[sample] = inspect(Path(sys.argv[2]) / sample, path)
    assert len(result) == 3
(folder / 'independent.json').write_text(json.dumps(result, indent=2) + '\n')
print(folder.parent.name, 'OK')
