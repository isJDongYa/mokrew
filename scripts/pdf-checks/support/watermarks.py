# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check actual desktop outputs independently from the editor's own rasterizer."""
import hashlib
import json
import sys
from pathlib import Path

import numpy as np
import pikepdf
import pymupdf
from PIL import Image

folder = Path(sys.argv[1])
def digest(data):
    return hashlib.sha256(data).hexdigest()


def red_ink(pixels):
    r, g, b = np.asarray(pixels).astype('int16').transpose(2, 0, 1)
    mask = (r-g > 23) & (r-b > 20)
    y, x = np.nonzero(mask)
    assert len(x) > 2500
    return dict(count=len(x), bbox=list(map(int, [min(x), min(y), max(x), max(y)])),
                color=np.asarray(pixels)[mask].mean(axis=0).tolist())


def preset():
    path = folder / 'preset.pdf'
    report = dict(digest=digest(path.read_bytes()), pages=[])
    with pikepdf.open(path, attempt_recovery=False) as pdf, pymupdf.open(path) as doc:
        assert not pdf.check_pdf_syntax() and len(doc) == 6
        for i, page in enumerate(doc):
            assert page.get_text().count('保密') == 1
            row = dict(page=i+1, rotation=page.rotation)
            if i in (0, 5):
                preview = 'preset-3-first.png' if not i else 'preset-last.png'
                with Image.open(folder / preview) as picture:
                    scale = picture.height / page.rect.height
                    original = red_ink(picture.convert('RGB'))
                    pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale))
                actual = red_ink(np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.width, 3))
                for k in ('bbox', 'color'):
                    assert max(abs(a-b) for a, b in zip(actual[k], original[k])) <= 2
                assert abs(actual['count'] / original['count'] - 1) < .02
                row.update(preview=original, actual=actual)
            report['pages'].append(row)
    return report


def selective():
    report = []
    for name, copies in [('equal-text', 4), ('equal-removed', 3)]:
        path = folder / (name + '.pdf')
        with pikepdf.open(path, attempt_recovery=False) as pdf, pymupdf.open(path) as doc:
            assert not pdf.check_pdf_syntax() and len(doc) == 3
            items = [s for s in pdf.pages[0].Contents]
            assert b'12 12 re W n' in items[1].read_bytes()
            assert items[0].read_bytes().strip() == b'q'
            assert items[2].read_bytes().split() == [b'n', b'Q']
            streams = []
            for stream in items:
                key = stream.get('/MokrewDecoration')
                role = [str(key.Role), str(key.Group)] if key else None
                streams.append(dict(role=role, sha256=digest(stream.read_bytes())))
            text = doc[0].get_text()
            assert text.count('DRAFT') == copies and 'Canal map' in text
            assert [s['role'] for s in streams if s['role']] == [
                ['/header', '/release'], ['/watermark', '/other'],
                *([['/watermark', '/release']] if copies == 4 else [])]
            report.append(dict(digest=digest(path.read_bytes()), count=copies, streams=streams,
                               pixels=[digest(page.get_pixmap().samples) for page in doc]))
    assert report[0]['streams'][:-1] == report[1]['streams']
    assert report[0]['pixels'][0] != report[1]['pixels'][0]
    assert report[0]['pixels'][1:] == report[1]['pixels'][1:]
    return report


def batch():
    report = {}
    for sample, count in [('A', 1), ('E', 6)]:
        versions = {}
        for suffix in ('original', 'marked', 'clean'):
            path = folder / (sample + '-' + suffix + '.pdf')
            with pikepdf.open(path, attempt_recovery=False) as pdf, pymupdf.open(path) as doc:
                assert not pdf.check_pdf_syntax() and len(doc) == count
                rows = []
                for n, page in enumerate(doc, 1):
                    expected = suffix == 'marked' and n % 2 == 1
                    text = page.get_text()
                    assert text.count('保密') == int(expected)
                    tags = [a[1] for a, op in pikepdf.parse_content_stream(pdf.pages[n-1])
                            if str(op) == 'BDC' and str(a[0]) == '/Artifact'
                            and str(a[1].get('/MokrewGroup')) == '/release']
                    assert len(tags) == int(expected)
                    pixels = digest(page.get_pixmap().samples)
                    rows.append(dict(page=n, tags=len(tags), pixels=pixels,
                                     original_text=digest(text.replace('保密','').strip().encode())))
                    if suffix != 'original':
                        before = versions['original']['pages'][n-1]
                        assert (pixels != before['pixels']) == expected
                        assert rows[-1]['original_text'] == before['original_text']
                versions[suffix] = dict(file=digest(path.read_bytes()), pages=rows)
        report[sample] = versions
    return report


if (folder / 'A-clean.pdf').is_file():
    result = batch()
else:
    result = preset() if (folder / 'preset.pdf').is_file() else selective()
(folder / 'independent.json').write_text(json.dumps(result, indent=2) + '\n')
print(folder.parent.name, 'OK')
