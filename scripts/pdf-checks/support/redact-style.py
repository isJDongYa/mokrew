# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Verify pending annotation semantics and distinguish appearance previews from page data."""
from hashlib import sha256
from pathlib import Path
from json import dumps
import sys
import pymupdf
import pikepdf
import numpy as np
from PIL import Image

folder,src = (Path(x) for x in sys.argv[1:])
result = {}
with pymupdf.open(src) as input_pdf:
    for label in ('pending','styled'):
        filename=folder/(label+'.pdf')
        marks=[]
        with pikepdf.open(filename,attempt_recovery=False) as pdf:
            assert not pdf.check_pdf_syntax()
            for i,page in enumerate(pdf.pages,1):
                for item in page.obj.get('/Annots',[]):
                    if item.get('/Subtype')!='/Redact':continue
                    box=[float(x) for x in item.Rect]
                    assert box==[float(x) for x in page.mediabox]
                    caption=str(item.get('/OverlayText',''))
                    repeat=bool(item.get('/Repeat',False))
                    color=[float(x) for x in item.IC]
                    if label=='styled' and i==1:
                        assert caption=='REVIEW' and repeat
                        assert [round(c*255) for c in color]==[34,68,102]
                    else:
                        assert caption=='' and not repeat
                    marks.append(dict(page=i,rect=box,color=color,caption=caption,repeat=repeat))
        assert [m['page'] for m in marks]==[1,3,6]
        with pymupdf.open(filename) as pdf:
            same=[]
            for a,b in zip(input_pdf,pdf,strict=True):
                assert a.get_text()==b.get_text()
                pix=lambda p:sha256(p.get_pixmap(annots=False,dpi=96).samples).hexdigest()
                assert pix(a)==pix(b)
                same.append(pix(b))
            result[label]=dict(marks=marks,unchangedPages=same)
def scan(label):
    pic=np.array(Image.open(folder/(label+'-preview.png')).convert('RGB'),dtype='int16')
    fill=np.abs(pic-[34,68,102]).max(axis=-1)<=2
    ink=(pic[:,:,0]>160)&(pic[:,:,1]>160)&(pic[:,:,2]>160)
    assert fill.mean()>.5,(label,fill.mean())
    ys,xs=np.nonzero(ink[20:-20,20:-20])
    return dict(fill=float(fill.mean()),letters=len(xs),rows=len(np.unique(ys)),columns=len(np.unique(xs)))
a,b=scan('once'),scan('repeat')
assert a['letters']>20 and b['letters']>12*a['letters'] and b['rows']>10*a['rows']
result['once'],result['repeat']=a,b
print(a,b)
(folder/'appearance-audit.json').write_text(dumps(result,indent=2)+'\n')
