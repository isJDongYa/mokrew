# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent inspection of a saved three-page PDF with RED changed to bold."""
from pathlib import Path
from hashlib import sha256
import json
import sys

import pymupdf as pdf
from PIL import Image, ImageChops

def render(page):
    pix = page.get_pixmap(matrix=pdf.Matrix(2,2))
    return Image.frombytes('RGB', (pix.width,pix.height), pix.samples)

source, folder = map(Path,sys.argv[1:])
saved = folder / 'red-bold.pdf'
changes = []
with pdf.open(source) as before, pdf.open(saved) as after:
    assert len(before) == len(after) == 3
    assert before.get_toc() == after.get_toc()
    for a,b in zip(before,after):
        assert a.rect == b.rect and a.rotation == b.rotation
        assert a.get_text() == b.get_text()
        assert a.get_links() == b.get_links()
        assert len(a.get_drawings()) == len(b.get_drawings())
        assert not (b.get_images() or list(b.annots()))
        bounds = ImageChops.difference(render(a), render(b)).getbbox()
        if a.number == 0:
            target = a.search_for('RED')[0] * pdf.Matrix(2,2)
            assert bounds and target.contains(pdf.Rect(bounds))
        else:
            assert not bounds
        changes.append({'page':a.number+1, 'changed_144dpi':bounds, 'text':a.get_text(), 'links':len(a.get_links())})
(folder/'appearance.json').write_text(json.dumps({
    'before':sha256(source.read_bytes()).hexdigest(),
    'after':sha256(saved.read_bytes()).hexdigest(),
    'pages':changes,
}, indent=2))
