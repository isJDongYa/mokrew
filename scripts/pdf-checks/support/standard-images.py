# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent physical dictionaries, links, soft-mask samples and signed retention."""
import json,hashlib,sys
from pathlib import Path
from decimal import Decimal
import pikepdf as pdf
root=Path(sys.argv[1])
sha=lambda x:hashlib.sha256(x).hexdigest()
load=lambda k:json.loads((root/(k+'.json')).read_text())
def same(value,expected):
    if isinstance(expected,list):
        assert isinstance(value,pdf.Array) and len(value)==len(expected)
        for a,b in zip(value,expected):same(a,b)
    elif isinstance(expected,dict):
        t=expected['kind']
        if t=='ref':
            assert value.objgen==(expected['objectNumber'],expected['generationNumber'])
        elif t=='dict':
            assert isinstance(value,pdf.Dictionary)
            fields(value,expected['entries'])
        else:
            assert t=='name' and value==pdf.Name('/'+expected['value'])
    elif isinstance(expected,str):
        assert bytes(value)==expected.encode('latin1')
    elif isinstance(value,Decimal):
        assert float(value)==expected
    else:
        assert value==expected and type(value)==type(expected)
def fields(v,expected):
    assert set(v.keys())=={'/'+k for k in expected}, (v.keys(),expected.keys())
    for key,e in expected.items():same(v['/'+key],e)

def reopen(stem,digest):
    path=root/(stem+'.pdf')
    assert sha(path.read_bytes())==digest
    return pdf.open(path,attempt_recovery=False,inherit_page_attributes=False)
result={}
for p in sorted(root.glob('F*.json')):
    stem=p.stem
    data=load(stem)
    assert (data['input']==data['output'])==bool(data.get('signed'))
    for suffix,key in [('', 'input'),('-out','output')]:
        with reopen(stem+suffix,data[key]) as doc:
            if suffix and not data.get('signed'):assert str(doc.docinfo.Title)=='Image test '+stem
            for num,expect in data['original'].items():
                stream=doc.get_object(int(num),0)
                assert stream.Subtype==pdf.Name.Image
                assert sha(stream.read_raw_bytes())==expect['raw']
                fields(stream,expect['fields'])
            if stem=='F173':
                figure=doc.Root.StructTreeRoot.K.K
                assert figure.K.Obj.objgen==(10,0)
                assert figure.K.Obj.StructParent==doc.get_object(23,0).Nums[0]==1
                assert figure.objgen==doc.get_object(23,0).Nums[1].objgen
            if stem=='F005':
                base=doc.pages[1].Resources.XObject.Im0
                assert base.objgen==(7,0) and base.SMask.objgen==(6,0)
                assert (base.Width,base.Height)==(base.SMask.Width,base.SMask.Height)==(1475,410)
                assert len(base.SMask.read_bytes())==1475*410
            if stem=='F087':
                base=doc.get_object(7,0)
                assert base.SMask.read_bytes()==bytes([64,192]*2)
                assert base.read_bytes()==bytes([20,90,222]*4)
    result[stem]=data['output']
for p in sorted(root.glob('S13-*.json')):
    data=load(p.stem)
    checks={}
    for c in data['cases']:
        label=c['label']
        with reopen(p.stem+'-'+label,c['hash']) as doc:
            target=doc.get_object(c['n'],0)
            fields(target,c['fields'])
            if c.get('expected'):
                assert c['detail']['issues'][0]['reason']==c['expected']
            else:
                assert not c['detail']['issues']
            if p.stem in ('S13-443','S13-471') and label=='linked':
                assert doc.Root.StructTreeRoot.K.K.K.Obj.objgen==target.objgen
                assert target.StructParent==1
                assert doc.get_object(23,0).Nums[1].objgen==doc.Root.StructTreeRoot.K.K.objgen
            if label=='soft-wins':
                assert list(target.Mask)==[20,20,90,90,222,222]
                raw=target.read_bytes()
                alpha=target.SMask.read_bytes()
                expected=b''.join(raw[i*3:i*3+3]+bytes([a]) for i,a in enumerate(alpha))
                assert sha(expected)==c['new'] and alpha[0]==64
            if p.stem=='S13-418' and label=='reverse':
                red,green,blue=target.read_bytes()[:3]
                assert bytes.fromhex(c['pixel'])[:4]==bytes([255-red,green,255-blue,target.SMask.read_bytes()[0]])
            if p.stem in ('S13-485','S13-495') and label.startswith('matte'):
                assert list(target.Matte)==[0,0,0]
                assert (target['/'+data['key']]==doc.get_object(7,0)['/'+data['key']])==(label=='matte')
            checks[label]=c['hash']
    result[p.stem]=checks
assert len(result)==26
(root/'independent.json').write_text(json.dumps(result,indent=2))
print('9 image sources, 17 keys,',sum(len(c) for k,c in result.items() if k.startswith('S')),'independent cases')
