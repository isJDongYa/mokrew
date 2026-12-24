# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Compare stored annotation declarations in every branch without applying recovery."""
from pathlib import Path
import json,hashlib,sys
import pikepdf
d=Path(sys.argv[1])
sha=lambda p:hashlib.sha256(p.read_bytes()).hexdigest()

def expect(raw,expected):
    if isinstance(expected,dict):
        kind=expected['kind']
        if kind=='ref':
            assert raw.objgen==(expected['objectNumber'],expected['generationNumber'])
        elif kind=='name':
            assert isinstance(raw,pikepdf.Name) and str(raw)=='/'+expected['value']
        else:
            assert kind=='dict' and isinstance(raw,pikepdf.Dictionary)
            assert set(raw.keys())=={'/'+k for k in expected['entries']}
            for k,x in expected['entries'].items():
                expect(raw['/'+k],x)
    elif isinstance(expected,str):
        assert isinstance(raw,pikepdf.String) and bytes(raw)==expected.encode('latin1')
    elif isinstance(expected,list):
        assert len(raw)==len(expected)
        for a,b in zip(raw,expected):
            expect(a,b)
    else:
        assert raw==expected,(raw,expected)

def get(doc,k):
    return doc.get_object(*[int(x) for x in k.split(':')])
cases={}
for case in sorted(d.glob('PDF-S14-*.json')):
    t=json.loads(case.read_text())
    at=t['at']
    results=[]
    for branch in t['checks']:
        path=d/(case.stem+'-'+branch['label']+'.pdf')
        digest=sha(path)
        assert digest==branch['sha256']
        with pikepdf.open(path,attempt_recovery=False,inherit_page_attributes=False) as pdf:
            annot=get(pdf,at)
            for k,value in branch['changes'].items():
                if value is None:
                    assert '/'+k not in annot
                else:
                    expect(annot['/'+k],value)
            declared=max(float(pdf.pdf_version),float(str(pdf.Root.get('/Version','/0'))[1:]))
            assert declared==float(branch['version'])
            if branch['extension']:
                assert str(pdf.Root.Extensions.ADBE.BaseVersion)=='/1.7'
                assert pdf.Root.Extensions.ADBE.ExtensionLevel==3
            view=branch['view']
            if t['key']=='RT':
                assert ('/IRT' in annot)==('replyType' in view)
                if '/IRT' in annot:
                    assert '/'+view['replyType']==str(annot.get('/RT','/R'))
            if t['key']=='Border':
                active='/BS' in annot and declared>=({'Link':1.2,'FreeText':1.7}.get(view['subtype'],1))
                width=annot.BS.get('/W',1) if active else annot.get('/Border',[0,0,1])[2]
                assert width==view['width']
            if t['key']=='ExData' and view['externalData']['valid']:
                assert str(annot.ExData.Type)=='/ExData'
                assert str(annot.ExData.Subtype)=='/'+view['externalData']['subtype']
            assert not pdf.get_warnings()
        results.append({'file':path.name,'sha256':digest})
    if t['history']:
        for label in ['input','output']:
            filename=d/(case.stem+'-'+label+'.pdf')
            with pikepdf.open(filename,attempt_recovery=False) as doc:
                a=get(doc,at)
                if label=='input':
                    assert sha(filename)==t['source']
                else:
                    assert str(doc.trailer.Info.Title)=='Annotation state '+case.stem
                expect(a['/'+t['key']],t['original'][t['key'].lower()])
                assert not doc.get_warnings()
            results.append({'file':filename.name,'sha256':sha(filename)})
    cases[case.stem]=results
assert len(cases)==55
(d/'independent.json').write_text(json.dumps(cases,indent=2))
print('Annotations',len(cases),'physical PDF copies',sum(map(len,cases.values())))
