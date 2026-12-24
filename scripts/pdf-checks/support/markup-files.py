# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check desktop PDF outputs using an independent parser and renderer."""
import hashlib
import json
import re
import subprocess
import sys
from collections import Counter
from pathlib import Path
from tempfile import TemporaryDirectory

import pikepdf
from PIL import Image

samples, evidence = map(Path, sys.argv[1:3])
build = sys.argv[3]
folders = dict(zip(['pdfModeRouting','linkedHighlight','rotatedHighlight'],map(Path,sys.argv[4:7]),strict=True))
descriptor = Path(sys.argv[7])


def digest(file):
    return hashlib.sha256(file.read_bytes()).hexdigest()


def open_file(file):
    pdf = pikepdf.open(file, attempt_recovery=False)
    assert not pdf.check_pdf_syntax(), file
    return pdf


def contents(pdf):
    def streams(value):
        return list(value) if isinstance(value, pikepdf.Array) else [value]
    return [b"\n".join(s.read_bytes() for s in streams(p.Contents)) for p in pdf.pages]


def near(actual, expected, tolerance=0.0001):
    assert len(actual) == len(expected)
    assert all(abs(float(a)-float(b)) <= tolerance for a, b in zip(actual, expected)), (actual, expected)


def routing():
    d = folders["pdfModeRouting"]
    path = samples / "pdf-ui-overlap-routing-20261210.pdf"
    events = json.loads((d/"routing.json").read_text())
    assert [e["receiver"] for e in events] == [
        "link", "text", "annotation", "design", "fill", "delete-selection-in-draft", "draft",
        "confirmed", "reopened", "transformed", "transformed-cold",
    ]
    assert [e["cursor"] for e in events] == [0,0,0,0,0,0,0,1,0,2,0]
    assert [e["focus"]["tool"] for e in events[:7]] == ["general","content","annotation","form","fill","fill","fill"]
    for i, row in enumerate(events):
        assert row["field"] == ("Original" if i < 7 else "Verified in the widget")
        assert row["text"] == ["Payment review",row["field"],"Same place"]
        assert row["annotations"] == events[0]["annotations"]
        if i < 9:
            assert row["rect"] == [64, 213, 229, 245]
        else:
            near(row["rect"], [84,227,268,271], .001)
    report = []
    with open_file(path) as source:
        raw = contents(source)
    for file, index in [(path,0),(d/"pdf-overlap-form-saved.pdf",8),(d/"pdf-overlap-form-transformed.pdf",10)]:
        with open_file(file) as pdf:
            assert contents(pdf) == raw
            widget, link, square = pdf.pages[0].Annots
            assert [str(v.Subtype) for v in (widget,link,square)] == ["/Widget","/Link","/Square"]
            assert str(widget.V) == events[index]["field"]
            near(widget.Rect,events[index]["rect"])
            near(link.Rect,events[0]["rect"])
            near(square.Rect,events[0]["rect"])
            report.append(dict(file=file.name, digest=digest(file), widget=list(map(float,widget.Rect)),
                               value=str(widget.V), unchangedPages=len(raw)))
    return report


def helvetica_quad(page, selected):
    # Widths in thousandths of an em for the two standard Helvetica strings.
    widths = dict(C=722, O=778, N=722, T=611, R=722, A=667, E=667, D=722)
    widths.update({' ':278, '3':556, '2':556, '7':556})
    font = page.Resources.Font.F1
    assert str(font.BaseFont)=='/Helvetica' and str(font.Subtype)=='/Type1'
    assert '/FontDescriptor' not in font and str(font.Encoding)=='/WinAnsiEncoding'
    for args,op in pikepdf.parse_content_stream(page):
        if str(op)=='cm':
            a,b,c,d,e,f=map(float,args)
        elif str(op)=='Tf':
            family,size=str(args[0]),float(args[1])
        elif str(op)=='Tm':
            matrix=list(map(float,args))
        elif str(op)=='Tj' and str(args[0]).startswith(selected):
            assert family=='/F1' and size==17 and matrix[:4]==[1,0,0,1]
            width=sum(widths[ch] for ch in selected)*size/1000
            def point(dx,rise):
                x,y=matrix[4]+dx,matrix[5]+size*rise
                return [a*x+c*y+e,b*x+d*y+f]
            return point(0,.8)+point(width,.8)+point(0,-.25)+point(width,-.25)
    raise AssertionError('Expected Helvetica operator missing')


def highlights(folder, rotated):
    d = folders[folder]
    record = json.loads((d/"geometry.json").read_text())
    assert record["build"] == build
    assert digest(samples/record["name"]) == record["original"]
    assert record["events"][-1]["step"] == "verified"
    events = {row["step"]:row for row in record["events"]}
    geometry = events["geometry"]
    assert geometry["selected"] == ("ROTATED 327" if rotated else "CONTRO")
    body = d/"body.pdf" if rotated else samples/record["name"]
    with open_file(body) as original:
        raw = contents(original)
        quad = helvetica_quad(original.pages[0],geometry["selected"])
        near(quad,geometry["expected"])
        assert not original.pages[0].get("/Annots", [])
    if rotated:
        with open_file(samples/record["name"]) as initial:
            unedited = contents(initial)
        assert len(raw) == 32 and raw[1:] == unedited[1:]
        assert b"1 1 1 rg" in raw[0] and b".02 .25 .3 rg" in raw[0]
        assert b"ROTATED 327" in raw[0] and b"ROTATED 27" in unedited[0]
    with open_file(d/"linked.pdf") as linked, open_file(d/"removed.pdf") as removed:
        assert raw == contents(linked) == contents(removed)
        assert not removed.pages[0].get("/Annots", [])
        mark, popup = linked.pages[0].Annots
        assert str(mark.Subtype) == "/Highlight" and str(popup.Subtype) == "/Popup"
        assert mark.Popup.objgen == popup.objgen and popup.Parent.objgen == mark.objgen
        p = list(map(float,mark.QuadPoints))
        near(p,quad)
        left,bottom,right,top = min(p[::2]),min(p[1::2]),max(p[::2]),max(p[1::2])
        near(mark.Rect,[left,bottom,right,top])
        appearance = mark.AP.N
        near(appearance.BBox,[0,0,right-left,top-bottom])
        state = appearance.Resources.ExtGState.GS0
        assert str(state.BM)=="/Multiply" and abs(float(state.ca)-.35)<1e-6
        commands = appearance.read_bytes()
        assert b"/GS0 gs" in commands and b"1 0.92 0.2 rg" in commands
        path = [(float(x)+left, float(y)+bottom) for x,y in re.findall(rb"([\d.]+) ([\d.]+) [ml]",commands)]
        assert len(path)==4
        near(path[0]+path[1]+path[3]+path[2],p)
        report = dict(name=record["name"], linked=digest(d/"linked.pdf"), removed=digest(d/"removed.pdf"),
                      parent=mark.objgen, popup=popup.objgen, points=p, appearance=path, pages=len(raw),
                      bbox=list(map(float,appearance.BBox)), rect=list(map(float,mark.Rect)),
                      blend=str(state.BM), opacity=float(state.ca), underneath=digest(body))
    if rotated:
        assert events["dark-selected"]["overlay"] != events["light-selected"]["overlay"]
        assert events["dark-selected"]["workbench"] != events["light-selected"]["workbench"]
        pixels = set()
        for theme in ["dark","light"]:
            for stage in ["clean","selected","cleared"]:
                stem = theme+"-"+stage
                pixels.add(digest(d/(stem+".png")))
                assert events[stem]["filter"]=="none"
                assert bool(events[stem]["overlay"]) == (stage=="selected")
        assert len(pixels)==1
        report["surface"]=pixels.pop()
        with TemporaryDirectory() as temp:
            target=Path(temp)/"page"
            subprocess.run(["pdftoppm","-f","1","-l","1","-singlefile","-r","90","-png",
                            str(d/"linked.pdf"),str(target)],check=True)
            for label,file in [("screen",d/"dark-selected.png"),("independent",target.with_suffix(".png"))]:
                image=Image.open(file).convert("RGB")
                assert image.size==(750,900)
                crop=image.crop((465,470,617,570))
                colors=Counter(crop.get_flattened_data() if hasattr(crop,"get_flattened_data") else crop.getdata())
                def count(rgb):
                    return sum(n for color,n in colors.items() if max(abs(a-b) for a,b in zip(rgb,color))<=2)
                observed=dict(base=count((5,64,76)), blended=count((5,61,55)), glyphs=count((255,248,184)))
                print(label,observed)
                assert observed["base"]>5000 and observed["blended"]>1400 and observed["glyphs"]>150
                report[label]=observed
    return report


with open_file(descriptor) as control:
    font = control.pages[0].Resources.Font.LocalCN.DescendantFonts[0].FontDescriptor
    assert [font.Ascent,font.Descent] == [1042,-265]
result = dict(build=build,control=[1042,-265])
result["straight"]=highlights("linkedHighlight",False)
result["rotated"]=highlights("rotatedHighlight",True)
result["routing"]=routing()
(evidence/"markup-verified.json").write_text(json.dumps(result,indent=2)+"\n")
