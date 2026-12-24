# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check actual print PDFs independently of application state."""
import hashlib
import json
from pathlib import Path
import sys

import pikepdf as pk
from PIL import Image, ImageChops
import pymupdf as oracle

samples, root = map(Path, sys.argv[1:3])
folders = {name:Path(path) for name,path in json.load(sys.stdin).items()}
proof = {}


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def render(path, index=0):
    with oracle.open(path) as pdf:
        assert not pdf.is_repaired
        pix = pdf[index].get_pixmap(matrix=oracle.Matrix(2, 2), alpha=False)
        return Image.frombytes('RGB', (pix.width, pix.height), pix.samples)


def inspect(path):
    with pk.open(path, attempt_recovery=False) as pdf:
        assert not pdf.check_pdf_syntax()
        pages = []
        for page in pdf.pages:
            images = [obj for _, obj in page.Resources.XObject.items() if obj.Subtype == pk.Name.Image]
            shapes = [str(op) for _, op in pk.parse_content_stream(page)]
            pages.append(dict(paper=list(map(float, page.MediaBox)),
                              images=[(v.Width, v.Height) for v in images], paths=shapes.count('c'),
                              paints=shapes.count('Do')))
    proof[path.parent.parent.name+'/'+path.name] = dict(sha=digest(path), pages=pages)
    return pages


mixed = folders['pdfMixedPrint']
plan = json.loads((mixed / 'mixed.json').read_text())
source = samples / plan['name']
assert digest(source) == plan['source'] and digest(mixed / 'mixed.pdf') == plan['printed']
first, control = inspect(mixed / 'mixed.pdf')
assert first['images'] == [(312, 194)] and first['paths'] >= 20 and first['paints'] == 1
assert control['images'] == [(840, 640)] and control['paths'] == 0 and control['paints'] == 1
assert plan['sheets'][0]['region']['ops'] == [3] and plan['sheets'][1]['region'] is None
for index, page in enumerate((first, control)):
    baseline = render(source, index)
    image = render(mixed / 'mixed.pdf', index)
    image.save(root / ('actual-'+str(index+1)+'.png'))
    assert baseline.size == image.size == (840, 640)
    # Probe three interiors, both sides of each vertical edge and a white
    # strip between retained title and transparency group.
    page['pixels'] = []
    for x, y in [(235, 475), (345, 470), (453, 350), (185, 458), (505, 465), (330, 310)]:
        expected, observed = baseline.getpixel((x, y)), image.getpixel((x, y))
        assert max(abs(a-b) for a,b in zip(expected, observed)) <= 3, (index,x,y,expected,observed)
        page['pixels'].append([x, y, expected, observed])
    if index == 0:
        def bounds(im, box):
            crop = im.crop(box)
            mark = ImageChops.difference(crop, Image.new('RGB', crop.size, 'white')).convert('L').point(
                lambda p: 255 if p > 20 else 0)
            x1,y1,x2,y2 = mark.getbbox()
            return [x1+box[0],y1+box[1],x2+box[0],y2+box[1]]
        for key, box in [('title',(0,0,840,250)),('group',(0,250,840,640))]:
            a,b = bounds(baseline, box),bounds(image, box)
            assert max(abs(x-y) for x,y in zip(a,b)) <= 3, (a,b)
            page[key] = {'source':a, 'printed':b}
        assert page['title']['printed'][3] < page['group']['printed'][1]

life = folders['pdfPrintLifetime']
report = json.loads((life / 'lifetime.json').read_text())
completed, cancelled = report['steps']
assert completed['published'] == digest(life/'after-close.pdf')
assert not completed['cancelled'] and cancelled['cancelled'] and 'published' not in cancelled
assert all(job['views']==0 and not job['afterClose'] for job in [completed, cancelled])
sheet, = inspect(life / 'after-close.pdf')
assert sheet['images']==[(1200,1440)] and sheet['paper']==[0,0,600,720]
title = render(life/'after-close.pdf').crop((120,198,500,296))
assert title.convert('L').getextrema()[0] < 120
title.save(root/'title.png')
covered = folders['pdfOccludedPrint']
overlay = json.loads((covered / 'mixed.json').read_text())
original = samples / overlay['name']
path = covered / 'mixed.pdf'
assert digest(original) == overlay['source'] and digest(path) == overlay['printed']
hidden, _ = inspect(path)
assert overlay['sheets'][0]['region'] is None
assert hidden['images'] == [(840, 640)] and not hidden['paths']
bounds = (102, 60, 434, 118)
src, dst = render(original), render(path)
assert src.size == dst.size == (840, 640)
for image in (src, dst):
    assert image.crop(bounds).getextrema() == ((255, 255),) * 3
    assert image.getpixel((235, 475)) == (0, 0, 255)
dst.save(root / 'occluded-1.png')
hidden['whitePixels'] = (bounds[2] - bounds[0]) * (bounds[3] - bounds[1])
hidden['coveredTitle'] = bounds
layouts = folders['pdfPrintLayout']
portrait = inspect(layouts/'pdf-59-label-portrait-75-percent-36-pt-margins.pdf')
assert portrait[0]['paper']==[0,0,612,792]
forms = folders['pdfOutputForms']
rasters = {}
for name in ['print-form-on','print-form-off','print-form-only','print-form-restored','print-comments-only']:
    path = forms/(name+'.pdf')
    pages = inspect(path)
    assert len(pages)==2
    rasters[name] = [hashlib.sha256(render(path,i).tobytes()).hexdigest() for i in range(2)]
assert rasters['print-form-restored']==rasters['print-form-on']==rasters['print-form-only']
assert rasters['print-form-off']==rasters['print-comments-only']!=rasters['print-form-on']
proof['renderedForms']=rasters
(root / 'printed-witnesses.json').write_text(json.dumps(proof,indent=2)+'\n')
