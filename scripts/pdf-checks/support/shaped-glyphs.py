# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Verify exported PDF content directly with independent readers."""
import hashlib
import json
import sys
from pathlib import Path

import pikepdf
import pymupdf
import uharfbuzz as hb
from PIL import Image, ImageChops

def digest(b):
    return hashlib.sha256(b).hexdigest()

def positions(font, key, text):
    # Known visual order of the annotated fixture. Derive offsets from the
    # original font rather than the advances or ranges in the PDF.
    fragments = [text]
    if key == 'arabic':
        word, digits = text.split(' ')
        fragments = [digits, word+' ']
    result = []
    x = 0
    for part in fragments:
        buf = hb.Buffer()
        buf.add_str(part)
        buf.guess_segment_properties()
        hb.shape(font, buf)
        for info, glyph in zip(buf.glyph_infos, buf.glyph_positions, strict=True):
            result.append((info.codepoint,36+(x+glyph.x_offset)*.027,145+glyph.y_offset*.027))
            x += glyph.x_advance
    return sorted(result,key=lambda g:g[1])

def validate(file, case, font_path, text):
    data=font_path.read_bytes()
    assert digest(data)==case['sha']
    font=hb.Font(hb.Face(data))
    font.scale=(1000,1000)
    expected=positions(font,case['key'],text)
    glyphs=[]
    with pikepdf.open(file,attempt_recovery=False) as d:
        page=d.pages[0]
        actual=[]
        active=False
        for args,op in pikepdf.parse_content_stream(page):
            if str(op)=='Tf':
                top=page.Resources.Font[args[0]]
                size=float(args[1])
            elif str(op)=='Tm':
                matrix=list(map(float,args))
            elif str(op)=='BDC' and str(args[0])=='/Span' and '/ActualText' in args[1]:
                assert all(key in args[1] for key in ['/Ranges','/Advance','/First'])
                assert not active
                active=True
                actual.append(str(args[1].ActualText))
                desc=top.DescendantFonts[0]
                assert str(top.Encoding)=='/Identity-H' and size==27
                assert digest(desc.FontDescriptor.FontFile2.read_bytes())==digest(data)
                mapping=desc.CIDToGIDMap.read_bytes()
            elif str(op)=='EMC':
                active=False
            elif active and str(op)=='Tj':
                cid=int.from_bytes(bytes(args[0]),'big')
                gid=int.from_bytes(mapping[2*cid:2*cid+2],'big')
                assert matrix[:4]==[1,0,0,1]
                glyphs.append((gid,matrix[4],matrix[5]))
        assert actual==[text] and not active
    assert len(glyphs)==len(expected)
    maximum=0
    for a,b in zip(sorted(glyphs,key=lambda g:g[1]),expected,strict=True):
        assert a[0]==b[0], (file.name,a,b)
        maximum=max(maximum,abs(a[1]-b[1]),abs(a[2]-b[2]))
    assert maximum<.001
    with pymupdf.open(file) as pdf:
        extracted=pdf[0].get_text().splitlines()
        assert not pdf.is_repaired and extracted==[text,'Unchanged footer'],(file.name,extracted)
        report=dict(file=file.name,sha=digest(file.read_bytes()),text=text,glyphs=len(glyphs),maxErrorPt=maximum)
        if file.with_suffix('.png').is_file():
            bitmap=pdf[0].get_pixmap(matrix=pymupdf.Matrix(2,2))
            ref=Image.frombytes('RGB',(bitmap.width,bitmap.height),bitmap.samples)
            app=Image.open(file.with_suffix('.png')).convert('RGBA')
            assert app.size==ref.size
            paper=Image.new('RGB',app.size,'white')
            paper.paste(app,mask=app.getchannel('A'))
            def ink(image):
                return image.getchannel('G').crop((0,0,image.width,200)).point(lambda v: 255 if v<144 else 0)
            one,two=ink(ref),ink(paper)
            intersection=ImageChops.darker(one,two).histogram()[255]
            union=ImageChops.lighter(one,two).histogram()[255]
            report['titleInkIoU']=round(intersection/union,5)
            assert intersection/union>.90,report
    return report

if __name__=='__main__':
    jobs=json.load(sys.stdin)
    rows=[validate(Path(job['file']),job['case'],Path(job['font']),job['text']) for job in jobs]
    print(json.dumps(dict(versions=[hb.version_string(),pikepdf.__version__,pymupdf.__version__],records=rows),ensure_ascii=False))
