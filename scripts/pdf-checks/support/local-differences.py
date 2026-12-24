# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Localize native edits in two independent rasterizers; raw pixel acceptance stays separate."""
from pathlib import Path
import json
import math
import sys

from PIL import Image, ImageChops, ImageFilter
import pymupdf

source, output = map(Path, sys.argv[1:])
targets = json.loads((output / "targets.json").read_text())


def render(doc, page, scale):
    pix = doc[page - 1].get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=False)
    return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)


def paper(path):
    im = Image.open(path).convert("RGBA")
    result = Image.new("RGB", im.size, "white")
    result.paste(im, mask=im.getchannel("A"))
    return result


def diff(a, b):
    assert a.size == b.size
    channels = ImageChops.difference(a, b).split()
    peak = ImageChops.lighter(ImageChops.lighter(channels[0], channels[1]), channels[2])
    return peak.point(lambda v: 255 if v > 32 else 0)


def box(rect, height, scale, pad=0):
    x0, y0, x1, y1 = rect
    return [math.floor(x0*scale-pad),math.floor(height-y1*scale-pad),
            math.ceil(x1*scale+pad),math.ceil(height-y0*scale+pad)]


def measure(a,b,expected,scale):
    mask = diff(a,b)
    roi = box(expected,a.height,scale,2)
    total = mask.histogram()[255]
    local = mask.crop(roi).histogram()[255]
    return dict(pixels=total, inside=local, outside=total-local, bounds=mask.getbbox(), roi=roi)


def lost_ink(left, right):
    # Count dark-to-white changes with no corresponding ink even one pixel away.
    # A low-level edge delta alone never establishes loss of a glyph or a rule.
    near = right.convert("L").filter(ImageFilter.MinFilter(3))
    return ImageChops.subtract(near, left.convert("L")).point(lambda v: 255 if v > 96 else 0).histogram()[255]


measured=[]
noise={}
for item in targets["cases"]:
    name, kind, page, scale = (item[k] for k in ("name", "kind", "page", "scale"))
    with pymupdf.open(source/name) as original, pymupdf.open(output/(kind+".pdf")) as saved:
        a,b = render(original,page,scale),render(saved,page,scale)
        c,d = paper(output/(kind+"-before.png")),paper(output/(kind+"-after.png"))
        assert a.size==c.size
        before=measure(c,d,item["expected"],scale)
        after=measure(a,b,item["expected"],scale)
        shared=ImageChops.darker(diff(c,d),diff(a,b)).histogram()[255]
        valid=all(m["pixels"]>0 and m["outside"]==0 for m in (before,after)) and shared>0
        measured.append(dict(kind=kind,name=name,page=page,node=item["node"],scale=scale,
                             engine=before,reference=after,intersection=shared,valid=valid,
                             rasterErrors=[diff(a,c).histogram()[255],diff(b,d).histogram()[255]]))
        diff(a,b).save(output/(kind+"-reference-diff.png"))
        diff(c,d).save(output/(kind+"-engine-diff.png"))
        if kind=="character":
            previous=pymupdf.TOOLS.show_aa_level()
            try:
                pymupdf.TOOLS.set_aa_level(4)
                aa=render(original,page,scale)
            finally:
                pymupdf.TOOLS.set_aa_level(previous["graphics"])
            noise=dict(input=name,page=page,scale=scale,parameter=[previous,4],
                       changed=diff(a,aa).histogram()[255],missing=lost_ink(a,aa),controlMissing=lost_ink(a,b))
            assert noise["controlMissing"]>0

intersections=[]
with pymupdf.open(source/targets["ledger"]) as doc:
    for scale in [1,2,4]:
        a,b=render(doc,4,scale),paper(output/("grid-"+str(scale)+".png"))
        assert a.size==b.size
        for x in [40,200,280,440]:
            for y in [490,530,570,610]:
                roi=box((x-.75,y-.75,x+.75,y+.75),a.height,scale)
                def ink(im):
                    return im.crop(roi).convert("L").getextrema()[0]<210
                intersections.append(dict(page=4,scale=scale,x=x,y=y,visible=ink(b),reference=ink(a)))
probes=[]
with pymupdf.open(source/targets["pathHitFixture"]) as doc:
    for scale in [1,2,4]:
        a,b=render(doc,1,scale),paper(output/("paths-"+str(scale)+".png"))
        assert a.size==b.size
        for p in targets["probes"]:
            xy=(p["x"]*scale,a.height-p["y"]*scale)
            colors=[a.getpixel(xy),b.getpixel(xy)]
            valid=all(max(abs(x-y) for x,y in zip(col,p["color"]))<9 for col in colors)
            probes.append(dict(page=1,scale=scale,point=xy,expected=p["color"],reference=colors[0],engine=colors[1],valid=valid))
(output/"regions.json").write_text(json.dumps(dict(measured=measured,noise=noise,probes=probes,intersections=intersections,
        reference="MuPDF "+pymupdf.VersionBind,engine=targets["engine"]),indent=2))
