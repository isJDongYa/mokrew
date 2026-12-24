# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Generate the synthetic CID-keyed CFF program for the stream-family PDF fixture."""
import json
import sys
from pathlib import Path

from fontTools.cffLib import CFFFontSet, FDArrayIndex, FDSelect, FontDict
from fontTools.fontBuilder import FontBuilder
from fontTools.pens.t2CharStringPen import T2CharStringPen

# Reuse the archived typeface names. Rebuild all outlines and font tables independently.
source = CFFFontSet()
with Path(sys.argv[1]).open('rb') as input_file:
    source.decompile(input_file, None)
    assert len(source.fontNames) == 1
    face = source.fontNames[0]
    family = source.topDictIndex[0].FamilyName
assert face == family.replace(' ', '') + '-Regular'
assert family.endswith(' Calibration CID')


def polygon(points):
    pen = T2CharStringPen(650, None)
    if points:
        pen.moveTo(points[0])
        for point in points[1:]:
            pen.lineTo(point)
        pen.closePath()
    return pen.getCharString()

glyphs = {
    ".notdef": polygon([]),
    "cid00100": polygon([(0,0),(310,0),(570,710),(0,710)]),
    "cid00101": polygon([(0,0),(570,0),(570,710),(310,710)]),
}
font = FontBuilder(1000, isTTF=False)
font.setupGlyphOrder(list(glyphs))
font.setupCFF(face,{
    "FullName":family + ' Regular',
    "FamilyName":family,
    "Weight":"Regular",
    "FontBBox":[0,0,570,710],
},glyphs,{"defaultWidthX": 650,"nominalWidthX":0})
font.font.recalcBBoxes = False
cff = font.font["CFF "].cff
top = cff.topDictIndex[0]
top.ROS = ("Adobe","Identity",0)
top.CIDCount = 102
fd = FontDict(GlobalSubrs=cff.GlobalSubrs)
fd.FontName = face
fd.Private = top.Private
del top.Private
top.FDArray = FDArrayIndex()
top.FDArray.append(fd)
top.FDSelect = FDSelect(format=0)
top.FDSelect.gidArray = [0] * len(glyphs)
top.CharStrings.fdArray = top.FDArray
top.CharStrings.fdSelect = top.FDSelect
for glyph in glyphs.values():
    glyph.fdSelectIndex = 0
path = Path(sys.argv[2])
path.parent.mkdir(parents=True, exist_ok=True)
with path.open("wb") as output:
    cff.compile(output, font.font)

print(json.dumps({'face': face, 'family': family}))
