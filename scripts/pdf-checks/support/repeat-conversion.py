# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Compare real slide pictures to independently rendered PDFs and inspect split files."""
from pathlib import Path
from io import BytesIO
from hashlib import sha256
import json
import sys

import pymupdf as pdf
import numpy as np
from PIL import Image, ImageFilter
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


def vector(im):
 if im.mode in ('P','RGBA','LA'):
  fg=im.convert('RGBA');canvas=Image.new('RGB',fg.size,'white');canvas.paste(fg,mask=fg.getchannel('A'));im=canvas
 low=im.convert('RGB').resize((160,160),Image.Resampling.LANCZOS).filter(ImageFilter.GaussianBlur(.7))
 v=255-np.asarray(low,dtype=np.float32).ravel()
 return v/max(np.linalg.norm(v),1)
def reference(page):
 pix=page.get_pixmap(matrix=pdf.Matrix(1.5,1.5))
 return vector(Image.frombytes('RGB',(pix.width,pix.height),pix.samples))


def verify(deck, refs, pages):
    assert len(deck.slides) == len(pages)
    result = []
    for slide, page in zip(deck.slides, pages):
        assert len(slide.shapes) == 1
        shape = slide.shapes[0]
        assert shape.shape_type == MSO_SHAPE_TYPE.PICTURE
        assert shape.name == f'PDF · {page}.png'
        assert shape.left >= 0 and shape.top >= 0
        assert shape.left + shape.width <= deck.slide_width + 1
        assert shape.top + shape.height <= deck.slide_height + 1
        v = vector(Image.open(BytesIO(shape.image.blob)))
        scores = refs @ v
        blank = not refs[page-1].any()
        if blank:
            assert not v.any()
        else:
            assert scores.argmax()+1 == page and scores[page-1] > .97, (page, scores)
        result.append({'page': page, 'name': shape.name, 'blank': blank,
                       'sha256': sha256(shape.image.blob).hexdigest(),
                       'similarity': round(float(scores[page-1]), 6)})
    return result


A = 'pdf-ui-visual-native-backgrounds-20261210.pdf'
E = 'pdf-09-page-organization.pdf'
lease = 'pdf-core-mokrew-k222-public-lease-f65522485d4f.pdf'


def run(saved, fixtures):
    report = {}
    if (saved / 'products.json').exists():
        rows = json.loads((saved / 'products.json').read_text())
        assert [r['source'] for r in rows] == [lease, E, A]
        for row, pages in zip(rows,[range(1,22),[1,3,6],[1]]):
            with pdf.open(fixtures / row['source']) as doc:
                refs = np.stack([reference(p) for p in doc])
            artifact = saved / row['name']
            assert sha256(artifact.read_bytes()).hexdigest() == row['hash']
            report[row['name']] = verify(Presentation(artifact), refs, pages)
    elif (saved / 'repeat.json').exists():
        details = json.loads((saved / 'repeat.json').read_text())
        assert details['restart']['priorPid'] != details['restart']['currentPid']
        assert len(details['products']) == 13
        with pdf.open(fixtures / A) as doc:
            refs = np.stack([reference(p) for p in doc])
        for i, row in enumerate(details['products'],1):
            assert row['source'] == f'fresh-{i}.pdf'
            artifact = saved / row['target']
            assert sha256(artifact.read_bytes()).hexdigest() == row['hash']
            report[row['target']] = verify(Presentation(artifact), refs, [1])
        assert len({v[0]['sha256'] for v in report.values()}) == 1
    else:
        with pdf.open(fixtures / E) as original:
            for name, repeats in [('merged.pdf',2),('part-1.pdf',1),('part-2.pdf',1)]:
                report[name] = []
                with pdf.open(saved / name) as doc:
                    assert len(doc) == repeats*len(original)
                    for p in doc:
                        ref = original[p.number % len(original)]
                        assert p.rect == ref.rect and p.rotation == ref.rotation
                        assert ref.get_text() == p.get_text()
                        actual = reference(p)
                        score = float(reference(ref) @ actual)
                        assert score > .9999, score
                        if ref.number == 1:
                            assert len(p.get_links()) == 1
                            assert p.get_links()[0]['page'] == p.number+2
                        report[name].append({'page':p.number+1,'source':ref.number+1,
                                             'title':ref.get_text().splitlines()[0],
                                             'similarity':round(score,6)})
    (saved / 'verified.json').write_text(json.dumps(report, indent=2))


if __name__ == '__main__':
    run(*map(Path, sys.argv[1:]))
