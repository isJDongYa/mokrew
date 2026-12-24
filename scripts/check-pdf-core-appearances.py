# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Read each stored appearance as a Form XObject, without AcroForm regeneration."""
import hashlib
import io
import json
import sys
from pathlib import Path

import pikepdf as p
import pymupdf as m
from PIL import Image

original, saved, dest = map(Path, sys.argv[1:4])
sha = lambda data: hashlib.sha256(data).hexdigest()
report = {'original': sha(original.read_bytes()), 'saved': sha(saved.read_bytes())}
states = {'N': ((191,223,255),(0,153,0)), 'R': ((255,223,64),(230,153,0)), 'D': ((255,159,128),(230,0,0))}

def render(pdf, scale=1):
    pix = pdf[0].get_pixmap(matrix=m.Matrix(scale,scale),alpha=False,annots=False)
    return Image.frombytes('RGB',(pix.width,pix.height),pix.samples)

def match(image,xy,expected,limit=4):
    color=image.getpixel(xy)
    assert max(abs(a-b) for a,b in zip(color,expected))<=limit,(xy,color,expected)
    return color

for k,(bg,button) in states.items():
    with p.open(saved,attempt_recovery=False) as doc,p.open(original,attempt_recovery=False) as source:
        assert not doc.check_pdf_syntax() and not doc.Root.AcroForm.NeedAppearances
        page=doc.pages[0]
        fields=list(page.Annots)
        assert [str(f.V) for f in fields]==['Route 7\nBay 2','OK','Seal','/Yes']
        assert fields[3].AS==fields[3].V
        draws=[]
        forms=p.Dictionary()
        refs=[]
        for i,f in enumerate(fields):
            ap=f.AP['/'+k]
            old=source.pages[0].Annots[i].AP['/'+k]
            if i==3:
                assert set(ap.keys())=={'/Yes','/Off'}
                for state in ap.keys():
                    assert ap[state].read_raw_bytes()==old[state].read_raw_bytes()
                ap=ap[str(f.AS)]
            elif i==2:
                assert ap.objgen==old.objgen and ap.read_raw_bytes()==old.read_raw_bytes()
            else:
                assert ap.objgen!=old.objgen and ap.Resources.Font.Cour.BaseFont=='/Courier'
                assert b'2 w' in ap.read_bytes()
            refs.append((ap.objgen,sha(ap.read_bytes())))
            forms['/W'+str(i)]=ap
            draws.append(f'q 1 0 0 1 {f.Rect[0]} {f.Rect[1]} cm /W{i} Do Q')
        page.Resources=p.Dictionary(XObject=forms)
        page.Contents=doc.make_stream(('\n'.join(draws)).encode())
        del page.Annots
        del doc.Root.AcroForm
        path=dest/('stored-'+k+'.pdf')
        doc.save(path)
    with m.open(path) as rendered:
        pg=rendered[0]
        assert not list(pg.widgets())
        assert pg.get_text().splitlines()==['Route 7','Bay 2','OK','Seal'],pg.get_text()
        boxes=[list(pg.search_for(s)[0]) for s in ('Route 7','Bay 2','OK')]
        assert all(abs(a[0]-x)<.06 for a,x in zip(boxes,[195.6,210,128.8])),boxes
        assert abs(boxes[0][2]-boxes[1][2])<.06 and abs(boxes[1][1]-boxes[0][1]-14.4)<.06
        image=render(rendered)
        report[k]={'boxes':boxes,'refs':refs,'background':match(image,(52,50),bg),
                   'button':match(image,(320,66),button),'paint':sha(image.tobytes())}
        if k=='N': normal=image
assert len(set(report[k]['paint'] for k in states))==3
if len(sys.argv)>4:
    printed=Path(sys.argv[4])
    with m.open(printed) as pdf:
        assert len(pdf)==1 and not list(pdf[0].widgets())
        assert abs(pdf[0].rect.width-400)<.1 and abs(pdf[0].rect.height-280)<.1,pdf[0].rect
        output=render(pdf)
        output.save(dest/'printed.png')
        data={'page':list(pdf[0].rect),'sha':sha(printed.read_bytes()),
              'fill':match(output,(52,50),states['N'][0],12),'checked':match(output,(320,66),states['N'][1],12)}
        def ink(im,rect):
            box=im.crop(rect).convert('L')
            return {(x,y) for x in range(box.width) for y in range(box.height) if box.getpixel((x,y))<145}
        # Split frame and ink measurements. At print resolution rounding can
        # place the last antialiased row of the 2 pt top border on y=110.
        for x in (120,135,150):
            match(output,(x,109),(0,0,0),16)
            match(output,(x,112),states['N'][0],12)
        for label,rect in [('first',(185,26,246,39)),('second',(200,40,246,55)),('center',(119,112,154,129))]:
            a,b=ink(normal,rect),ink(output,rect)
            assert len(a)>12 and len(b)>12,(label,len(a),len(b))
            # Fonts can rasterize differently. Require the same ink placement per line.
            def near(a,b):
                return sum(any((x+i,y+j) in b for i in range(-2,3) for j in range(-2,3)) for x,y in a)/len(a)
            data[label]=[near(a,b),near(b,a)]
            assert min(data[label])>.9,(label,data[label])
        report['print']=data
print(json.dumps(report))
