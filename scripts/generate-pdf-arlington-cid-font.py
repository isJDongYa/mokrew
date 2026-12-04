"""Generate the synthetic CID-keyed CFF program for the stream-family PDF fixture."""
import sys
from pathlib import Path

from fontTools.cffLib import FDArrayIndex, FDSelect, FontDict
from fontTools.fontBuilder import FontBuilder
from fontTools.pens.t2CharStringPen import T2CharStringPen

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
font.setupCFF("EchoCalibrationCID-Regular",{
    "FullName":"Echo Calibration CID Regular",
    "FamilyName":"Echo Calibration CID",
    "Weight":"Regular",
    "FontBBox":[0,0,570,710],
},glyphs,{"defaultWidthX": 650,"nominalWidthX":0})
font.font.recalcBBoxes = False
cff = font.font["CFF "].cff
top = cff.topDictIndex[0]
top.ROS = ("Adobe","Identity",0)
top.CIDCount = 102
fd = FontDict(GlobalSubrs=cff.GlobalSubrs)
fd.FontName = "EchoCalibrationCID-Regular"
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
path = Path(sys.argv[1])
path.parent.mkdir(parents=True, exist_ok=True)
with path.open("wb") as output:
    cff.compile(output, font.font)
