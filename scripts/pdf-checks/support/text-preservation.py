# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Inspect the bytes saved by the desktop. Run outside the document engine."""
from pathlib import Path
from hashlib import sha256
import json,sys
import pikepdf
import pymupdf
import pypdf

root,source,out,keep,flow=map(Path,sys.argv[1:6])
build=sys.argv[6]
folders={'pdfKeepText':keep, 'pdfFlowText':flow}
digest=lambda path:sha256(path.read_bytes()).hexdigest()
def check_ui(folder,leaf):
    data=json.loads((folder/leaf).read_text())
    assert data['original']==digest(source)
    assert (folder/'build.sha256').read_text().strip()==build
    return data
def check_image(path,word):
    with pikepdf.open(path,attempt_recovery=False) as f:
        assert len(f.pages)==1
        page=f.pages[0]
        objects=page.Resources.XObject
        assert len(objects)==1
        name=next(iter(objects.keys()))
        image=objects[name]
        assert image.Subtype=='/Image' and (int(image.Width),int(image.Height))==(150,42)
        ops=[(str(op),[str(v)for v in args])for args,op in pikepdf.parse_content_stream(page)]
        paint=ops.index(('Do',[name]))
        index=ops.index(('Tj',[word]))
        assert paint<index and ops[paint-1]==('cm',['230','0','0','60','32','152'])
        assert ops[index-1]==('Tm',['1','0','0','1','50','174'])
        assert next(a for k,a in reversed(ops[:index]) if k=='Tf')==['/F1','18']
        assert next(a for k,a in reversed(ops[:index]) if k=='rg')==['1','1','1']
        ops[index]=('Tj',['<edited>'])
        result=dict(dimensions=[int(image.Width),int(image.Height)],paint=paint,text=index,
                    raw=sha256(image.read_raw_bytes()).hexdigest(),decoded=sha256(image.read_bytes()).hexdigest(),
                    ops=sha256(json.dumps(ops).encode()).hexdigest())
    assert word in pypdf.PdfReader(path,strict=True).pages[0].extract_text()
    with pymupdf.open(path)as doc:
        page=doc[0]
        assert len(page.search_for(word))==1
        pix=page.get_pixmap(matrix=pymupdf.Matrix(2,2),alpha=False)
        return result,pix,round(page.rect.height)
assert (out/'exit-status.txt').read_text().strip()=='sourceRevision-image 0'
assert 'Reopened selection and second edit passed' in (out.parent/'run.log').read_text()
report=json.loads((out/'session.json').read_text())
dest=out/source.name
assert report['original']==digest(source) and report['build']==build and digest(dest)==report['steps'][-1]['output']
original,a,h=check_image(source,'Image base')
saved,b,h2=check_image(dest,'Image case')
assert original==saved and (a.width,a.height,h)==(b.width,b.height,h2)
changes=[(n//3%a.width,n//3//a.width) for n,(x,y)in enumerate(zip(a.samples,b.samples)) if x!=y]
assert changes and all(2*50<=x<2*150 and 2*(h-196)<=y<2*(h-165)for x,y in changes)
result=dict(build=build,source=digest(source),image=dict(before=original,after=saved,output=digest(dest),changedPixels=len(set(changes)),
             extent=[[min(v),max(v)] for v in zip(*changes)],resolution=[a.width,a.height]),runs=[])
for label,name,x in [('pdfKeepText','preserve-position',171.573),('pdfFlowText','inline',154.967)]:
    d=folders[label]
    assert (d/'exit-status.txt').read_text().strip()==label+' 0'
    data=check_ui(d,name+'.json')
    path=d/(name+'.pdf')
    assert digest(path)==data['output']
    assert abs(data['reopened']['x']-x)<.00001
    with pikepdf.open(path,attempt_recovery=False) as f:
        operators=list(pikepdf.parse_content_stream(f.pages[0]))
        tj=[a[0]for a,op in operators if str(op)=='TJ']
        if label=='pdfKeepText':
            assert len(tj)==1 and str(tj[0][0])=='RED' and abs(float(tj[0][1])+722)<.000001
            assert str(tj[0][2])==' '
        else:assert not tj
        result['runs'].append(dict(flow=name,digest=data['output'],x=x,adjustment=float(tj[0][1]) if tj else None))
    with pymupdf.open(path)as doc:
        assert not doc[0].search_for('BOLD')
        assert len(doc[0].search_for('RED'))==1
        assert abs(doc[0].search_for('Italic')[0].x0-x)<.001
(root/'text-preservation.json').write_text(json.dumps(result,indent=2)+'\n')
print('Verified image object, unedited operators, 2x rendering, TJ and downstream anchors')
