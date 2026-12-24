# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
import hashlib,json,math,sys
from pathlib import Path
import pikepdf as pdf
from pypdf import PdfReader
from pypdf.generic import IndirectObject

def digest(data):
    return hashlib.sha256(data).hexdigest()

def check(v,expected,raw,root=False):
    if isinstance(expected,dict) and 'ref' in expected:
        assert isinstance(raw,IndirectObject) and [raw.idnum,raw.generation]==expected['ref'],(raw,expected)
        if hasattr(v,'is_indirect'):assert v.is_indirect and list(v.objgen)==expected['ref'],(v,expected)
        return
    if isinstance(raw,IndirectObject):raise AssertionError(('unexpected-reference',raw,expected))
    if not root and getattr(v,'is_indirect',False):
        raise AssertionError(('unexpected-reference',v.objgen,expected))
    if isinstance(expected,dict) and 'stream' in expected:
        assert isinstance(v,pdf.Stream)
        assert digest(v.read_raw_bytes())==expected['raw']
        check(v.stream_dict,expected['stream'],raw,True)
    elif isinstance(expected,dict) and 'dict' in expected:
        e=expected['dict']
        assert isinstance(v,pdf.Dictionary)
        assert set(v.keys()).issubset({'/'+k for k in e}),(list(v.keys()),list(e))
        for k,x in e.items():
            if '/'+k not in v:
                # A missing generation resolves to null. Confirm both the
                # original edge and that its destination really is absent.
                link=raw.raw_get('/'+k)
                assert isinstance(link,IndirectObject) and x=={'ref':[link.idnum,link.generation]}
                assert link.idnum not in link.pdf.xref.get(link.generation,{})
                assert link.generation!=0 or link.idnum not in link.pdf.xref_objStm
                continue
            # StreamObject strips its direct Length after consuming it. The
            # stream dictionary value and bytes are checked independently.
            if k=='Length' and '/Length' not in raw:
                assert type(x)==int and len(raw._data)==x
                check(v['/Length'],x,x)
            else:check(v['/'+k],x,raw.raw_get('/'+k))
    elif isinstance(expected,dict) and 'name' in expected:
        assert isinstance(v,pdf.Name) and str(v)=='/'+expected['name'],(v,expected)
    elif isinstance(expected,dict) and 'hex' in expected:
        assert isinstance(v,pdf.String) and bytes(v).hex()==expected['hex'],(v,expected)
    elif isinstance(expected,list):
        assert isinstance(v,pdf.Array) and len(v)==len(expected)
        for index,(item,target) in enumerate(zip(v,expected)):check(item,target,raw[index])
    elif isinstance(expected,(float,int)) and type(expected)!=bool:
        assert type(v)!=bool and math.isclose(float(v),expected,abs_tol=1e-10), (v,expected)
    else:
        assert v==expected,(v,expected)

def verify(root):
    out={}
    for path in sorted(root.glob('S??-???*.json')):
        result=json.loads(path.read_text())
        if 'cases' not in result:continue
        print(path.stem,flush=True)
        cases={}
        for spec in result['cases']:
            file=root/(path.stem+'-'+spec['label']+'.pdf')
            assert digest(file.read_bytes())==spec['sha']
            reader=PdfReader(file,strict=True)
            with pdf.open(file,attempt_recovery=False,inherit_page_attributes=False) as d:
                for n,expected in spec['owners'].items():
                    try:check(d.get_object(int(n),0),expected,reader.get_object(int(n)),True)
                    except Exception as e:raise AssertionError((file.name,n,str(e)[:380])) from e
                cases[spec['label']]=dict(sha=spec['sha'],owners=list(spec['owners']))
        assert len(cases)==len(result['cases'])
        out[path.stem]=cases
    assert out
    (root/'independent.json').write_text(json.dumps(out,indent=2))
    print('verified',len(out),sum(map(len,out.values())))

if __name__=='__main__':verify(Path(sys.argv[1]))
