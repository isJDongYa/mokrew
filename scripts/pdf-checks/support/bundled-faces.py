# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent, read-only check of the desktop regression's saved files."""
from pathlib import Path
import json
import sys

import pikepdf
import pymupdf as reference
from PIL import Image, ImageChops

source, outputs = map(Path, sys.argv[1:3])
policy = json.loads((Path(__file__).resolve().parents[2]/'pdf-core-baseline.json').read_text())['pixelPolicy']
results = {}
for entry in json.loads((outputs/'reopened.json').read_text()):
    name = entry['name']
    saved = outputs/(name+'.saved.pdf')
    with pikepdf.open(saved, attempt_recovery=False, inherit_page_attributes=False) as doc:
        assert not doc.check_pdf_syntax()
        if entry['repair']:
            assert doc.Root.Pages.objgen == (2, 0) and not len(doc.Root.Pages.Resources)
    measurements = {}
    results[name] = measurements
    for label, path, expected in [('before', source/name, entry['fromText']), ('after', saved, entry['toText'])]:
        with reference.open(path) as doc:
            assert len(doc[0].search_for(expected)) == 1
            ref = doc[0].get_pixmap(matrix=reference.Matrix(2, 2), alpha=False)
            actual = Image.open(outputs/(name+'.'+label+'.png')).convert('RGBA')
            assert actual.size == (ref.width, ref.height)
            white = Image.new('RGB', actual.size, 'white')
            white.paste(actual, mask=actual.getchannel('A'))
            r, g, b = ImageChops.difference(white, Image.frombytes('RGB', actual.size, ref.samples)).split()
            mask = ImageChops.lighter(r, ImageChops.lighter(g, b)).point(lambda v: 255 if v>policy['channelDelta'] else 0)
            def fraction(area):
                return area.histogram()[255] / (area.width * area.height)
            n, w, h = policy['grid'], mask.width, mask.height
            worst = max(fraction(mask.crop((i*w//n, j*h//n, (i+1)*w//n, (j+1)*h//n)))
                        for i in range(n) for j in range(n))
            measurements[label] = dict(globalFraction=fraction(mask), worst=worst)
            print(name, label, measurements[label])
            assert fraction(mask) <= policy['maxGlobalFraction'] and worst <= policy['maxZoneFraction']
(outputs/'comparison.json').write_text(json.dumps(results, indent=2)+'\n')
