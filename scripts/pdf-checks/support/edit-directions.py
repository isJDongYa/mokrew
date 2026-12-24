# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Only stream 7, the word in operator 19, its displaced suffix and revision bookkeeping may change."""
from pathlib import Path
import sys,json,hashlib,re
from PIL import Image,ImageChops,ImageDraw
import pikepdf as p
import pymupdf as m
before,editor,out=map(Path,sys.argv[1:])
digest=lambda data:hashlib.sha256(data).hexdigest()
layers=json.loads((out/'layers.json').read_text())
def raster(page):
    pix=page.get_pixmap(matrix=m.Matrix(2,2),alpha=False)
    return Image.frombytes('RGB',(pix.width,pix.height),pix.samples)
limits=(16,168,212,194)
old='UPPER RED TIDE LOWER'
report=[]
for layer,color in zip(layers,['GREEN','MINT'],strict=True):
    name=layer['key']
    after=editor/('pdf-ast-'+name+'-reopened.pdf')
    data=after.read_bytes()
    current=layer['current']
    phrase='UPPER '+color+' TIDE LOWER'
    assert digest(data)==layer['output'] and digest(before.read_bytes())==layer['source']
    delta=data[layer['prefix']:]
    assert re.findall(rb'^(\d+ \d+) obj',delta,re.M)==[b'7 0']
    with p.open(before,attempt_recovery=False) as src,p.open(after,attempt_recovery=False) as saved:
        assert not saved.check_pdf_syntax()
        assert [o.objgen for o in saved.objects]==[o.objgen for o in src.objects]
        assert [page.obj.objgen[0] for page in saved.pages]==layer['refs']==[3,4,5]
        for x,y in zip(src.objects,saved.objects):
            if x.objgen==(7,0):
                assert x.read_bytes().count(old.encode())==1
                assert y.read_bytes()==x.read_bytes().replace(old.encode(),phrase.encode())
            else:
                assert x.unparse(resolved=True)==y.unparse(resolved=True)
                if isinstance(x,p.Stream):assert x.read_raw_bytes()==y.read_raw_bytes()
        assert saved.trailer.Prev==int(re.findall(rb'startxref\s+(\d+)',before.read_bytes())[-1])
    rows=[]
    with m.open(before) as origin,m.open(after) as doc:
        assert len(doc)==len(origin)==3 and not doc.is_repaired
        for i,(a,b) in enumerate(zip(origin,doc)):
            left,right=raster(a),raster(b)
            assert a.rect==b.rect and a.rotation==b.rotation
            diff=ImageChops.difference(left,right)
            changed=diff.getbbox()
            t,u=a.get_text(),b.get_text()
            assert u==(t.replace(old,phrase) if i==0 else t)
            if i==0:
                assert changed and t.count(old)==u.count(phrase)==1
                region=tuple(v*2 for v in limits)
                diff.save(out/(name+'-difference.png'))
                ImageDraw.Draw(diff).rectangle(region,fill=(0,0,0))
                assert diff.getbbox() is None
                x,y=a.get_texttrace(),b.get_texttrace()
                assert len(x)==len(y)==2 and x[0]==y[0]
                assert (x[1]['font'],x[1]['size'],x[1]['color'])==(y[1]['font'],y[1]['size'],y[1]['color'])==('Helvetica',14.,(0.,0.,0.))
                chars=y[1]['chars']
                assert ''.join(chr(c[0]) for c in chars)==phrase
                glyph_x=16.
                error=0.
                for (cp,gid,(px,py),box),glyph in zip(chars,current['glyphs'],strict=True):
                    assert gid and 0<=px and px<212 and py==186
                    error=max(error,abs(px-glyph_x))
                    glyph_x+=glyph['advance']
                assert error<0.002 and abs(glyph_x-current['rect'][2])<0.002
                assert x[1]['chars'][:6]==chars[:6]
                right.crop(region).save(out/(name+'-updated-region.png'))
                left.crop(region).save(out/(name+'-before-region.png'))
            else:assert not changed and a.get_texttrace()==b.get_texttrace()
            rows.append(dict(page=i+1,pixelsBefore=digest(left.tobytes()),pixelsAfter=digest(right.tobytes()),
                difference=changed,textBefore=digest(t.encode()),textAfter=digest(u.encode()),outside=0))
    report.append(dict(edit=name,objectsChanged=['7:0'],allowedPt=limits,changedArea='color word and displaced suffix',
        actual=phrase,increment=layer['increment'],glyphs=len(phrase),maxOriginError=error,pages=rows))
    before=after
    old=phrase
(out/'differences.json').write_text(json.dumps(report,indent=2)+'\n')
