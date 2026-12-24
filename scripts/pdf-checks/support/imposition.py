# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent print QA. Only inspect exported files and unmodified test sources."""
from hashlib import sha256
from contextlib import nullcontext
from pathlib import Path
import json
import sys

import numpy as np
from PIL import Image, ImageFilter
import pymupdf as pdf


def feature(pixmap):
    image = Image.frombytes("RGB", (pixmap.width, pixmap.height), pixmap.samples)
    low = image.resize((160, 160), Image.Resampling.LANCZOS).filter(ImageFilter.GaussianBlur(.7))
    ink = 255 - np.asarray(low, dtype=np.float32).ravel()
    assert np.linalg.norm(ink) > 0
    return ink / np.linalg.norm(ink)


def digest(path):
    return sha256(path.read_bytes()).hexdigest()


def inside(actual, expected, limit):
    assert len(actual) == len(expected)
    gap = max(abs(x-y) for x, y in zip(actual, expected))
    assert gap <= limit, (actual, expected, gap, limit)
    return round(gap, 4)


def check(saved, source, label, rows, columns, down, expected, margin=0, gap=0, extra=None):
    preview = json.loads((saved / f'{label}.json').read_text())
    output = saved / f'{label}.pdf'
    assert preview['digest'] == digest(output)
    assert preview['source'] == digest(source)
    with pdf.open(source) as original, pdf.open(output) as doc, (pdf.open(extra) if extra else nullcontext()) as second:
        pages = list(original) + (list(second) if second else [])
        references = np.stack([feature(p.get_pixmap(matrix=pdf.Matrix(2, 2), annots=False)) for p in pages])
        assert len(doc) == len(expected) == len(preview['plan'])
        assert not doc.get_toc()
        w, h = (612, 792) if label == 'custom' else (297*72/25.4, 210*72/25.4)
        if label == 'ordered-two':
            w, h = 792, 612
            assert [plan['file'] for plan in preview['plan']] == [extra.name, source.name]
        cell_w = (w-2*margin-(columns-1)*gap)/columns
        cell_h = (h-2*margin-(rows-1)*gap)/rows
        checks = []
        for sheet, (p, requested, plan) in enumerate(zip(doc, expected, preview['plan']), 1):
            inside((p.rect.width, p.rect.height), (w, h), .45)
            inside((plan['w']*.75, plan['h']*.75), (w, h), .01)
            assert not (p.get_links() or list(p.widgets()) or p.get_text().strip() or list(p.annots()))
            unplaced = p.get_image_info(xrefs=True)
            assert len(unplaced) == len(requested) == len(plan['slots'])
            for i in range(rows * columns):
                r, c = (i % rows, i // rows) if down else (i // columns, i % columns)
                left = margin + c*(cell_w+gap)
                top = margin + r*(cell_h+gap)
                check_cell = {'sheet': sheet, 'row': r+1, 'column': c+1, 'file': plan['file']}
                checks.append(check_cell)
                if i >= len(requested):
                    blank = pdf.Rect(left+1, top+1, left+cell_w-1, top+cell_h-1)
                    assert min(p.get_pixmap(clip=blank).samples) == 255
                    check_cell['blank'] = True
                    continue
                ref = requested[i]
                preview_cell = plan['slots'][i]
                assert preview_cell['position'] == f'{r+1},{c+1}'
                assert preview_cell['page'] == (i+1 if label == 'two-files' and len(requested) == 2 else
                                                 3 if label == 'two-files' else ref-len(original) if ref > len(original) else ref)
                inside([preview_cell[key]*.75 for key in ('left','top','width','height')],
                       (left, top, cell_w, cell_h), .01)
                rect = pages[ref-1].rect
                scale = min(cell_w / rect.width, cell_h / rect.height)
                width, height = rect.width*scale, rect.height*scale
                inside([v*.75 for v in preview_cell['image']], [width, height], .02)
                center = (left+cell_w/2, top+cell_h/2)
                item = next(entry for entry in unplaced if pdf.Rect(entry['bbox']).contains(pdf.Point(*center)))
                unplaced.remove(item)
                cx, cy = center
                bbox = (cx-width/2, cy-height/2, cx+width/2, cy+height/2)
                error = inside(item['bbox'], bbox, .85)
                # Inspect the composed result. A soft mask may leave black pixels in the raw image.
                sample = p.get_pixmap(clip=pdf.Rect(item['bbox']), matrix=pdf.Matrix(3, 3))
                scores = references @ feature(sample)
                assert scores.argmax()+1 == ref and scores[ref-1] > .90, (ref, scores)
                check_cell.update(source_page=ref, actual=item['bbox'], expected=bbox, max_error_pt=error,
                                  similarity=[round(float(v), 6) for v in scores])
            assert not unplaced
    (saved / f'{label}-verification.json').write_text(json.dumps({
        'sha256': digest(output), 'source': digest(source), 'paper_pt': [w, h],
        'margin_pt': margin, 'gap_pt': gap, 'rows': rows, 'columns': columns,
        'renderer': pdf.__doc__.splitlines()[0], 'cells': checks,
    }, indent=2))


if __name__ == '__main__':
    directory, path, *more = map(Path, sys.argv[1:])
    if more:
        check(directory, path, 'ordered-two', 1, 2, False, [[4], [2, 3]], 18, 0, more[0])
    elif path.name.startswith('pdf-59-'):
        check(directory, path, 'custom', 2, 3, True, [[1, 2, 3]], 24, 9)
    else:
        check(directory, path, 'two-first', 1, 2, False, [[1, 2], [3]])
        check(directory, path, 'four-across', 2, 2, False, [[1, 2, 3, 4], [5, 6]])
        check(directory, path, 'four-down', 2, 2, True, [[1, 2, 3, 4], [5, 6]])
        check(directory, path, 'two-files', 1, 2, True, [[1, 2], [4], [3, 5], [6]])
        check(directory, path, 'six-up', 3, 2, True, [[1, 2, 3, 4, 5, 6]], 18, 6)
