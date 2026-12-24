# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Repaint physical files, without access to the application's page model."""
import sys,hashlib,json
from pathlib import Path
from PIL import Image,ImageChops,ImageDraw
import pymupdf as m,pikepdf as p

out=Path(sys.argv[1])
files=json.loads((out/'prints.json').read_text())['artifacts']
images={}
measure={}
for name,info in files.items():
    f=out/(name+'.pdf')
    assert hashlib.sha256(f.read_bytes()).hexdigest()==info['sha']
    with p.open(f,attempt_recovery=False) as doc:
        assert len(doc.pages)==1 and not doc.check_pdf_syntax()
    with m.open(f) as doc:
        assert not doc.is_repaired
        page=doc[0]
        measure[name]=dict(size=list(page.rect))
        img=page.get_pixmap(matrix=m.Matrix(2,2))
        images[name]=Image.frombytes('RGB',(img.width,img.height),img.samples)
        images[name].save(out/(name+'.png'))

boxes={'cropBox':[8,8,472,372],'mediaBox':[0,0,480,380],'bleedBox':[24,27,453,350],
       'trimBox':[35,40,445,340],'artBox':[52,54,431,318]}
for name,(x,y,r,t) in boxes.items():
    a=images[name]
    _,_,w,h=measure[name]['size']
    assert abs(w-(r-x))<1.1 and abs(h-(t-y))<1.1,(name,w,h)
    # First painted panel occupies [55,68,422,228] in original page units.
    mid=a.getpixel((int((155-x)*2),int((t-140)*2)))
    assert max(abs(v-k) for v,k in zip(mid,[71,163,184]))<7,(name,mid)
    run=[i for i in range(a.width) if a.getpixel((i,(t-140)*2))[0]<112]
    column=[i for i in range(a.height) if a.getpixel(((155-x)*2,i))[0]<112]
    measured=[run[0]/2,run[-1]/2,column[-1]/2]
    expected=[55-x,min(422,r)-x,t-68]
    measure[name].update(panel=measured,expected=expected)
    assert max(abs(a-b) for a,b in zip(measured,expected))<2,(name,measured,expected)
assert ImageChops.difference(images['both'],images['selected']).getbbox() is None
for name in ['both','forms','none','comments']:
    a=images[name]
    region=a.crop((132,275,450,329))
    ink=region.convert('L').histogram()
    colors=list(a.crop((120,260,465,345)).getdata())
    violet=sum(b>g+20 and r>g+20 and b>82 for r,g,b in colors)
    green=sum(g>r+24 and g>b+10 for r,g,b in colors)
    dark=sum(ink[:100])
    measure[name].update(violet=violet,green=green,ink=dark)
    outside=ImageChops.difference(a,images['none'])
    ImageDraw.Draw(outside).rectangle([118,258,469,348],fill=0)
    assert not outside.getbbox(),(name,outside.getbbox())
(out/'checked.json').write_text(json.dumps(measure,indent=2)+'\n')
for name in ['both','forms','none','comments']:
    row=measure[name]
    assert (row['violet']>100)==(name in ['both','comments']),(name,row)
    expected=measure['forms' if name in ['both','forms'] else 'none']['ink']
    assert abs(row['ink']-expected)<10,(name,row,expected)
assert measure['none']['ink']>measure['forms']['ink']*1.3,measure
