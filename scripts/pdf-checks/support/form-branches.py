# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check persisted call paths independently of the application parser."""
from pathlib import Path
import hashlib
import json
import sys
import pikepdf

fixtures, base, dest = map(Path,sys.argv[1:4])
folders = dict(zip(['single','nested'],map(Path,sys.argv[5:]),strict=True))
info=json.loads((base/'form-branches.json').read_bytes())
assert info['build'] == sys.argv[4]
assert sorted(v['file'] for v in info['outputs'])==['nested','single']

def digest(source):
    return hashlib.sha256(source.read_bytes()).hexdigest()
def inspect(pdf):
    assert not pdf.check_pdf_syntax() and len(pdf.pages)==2
    calls=[]
    def walk(stream,resources,path):
        for values,op in pikepdf.parse_content_stream(stream):
            if str(op)=='Do':
                name=str(values[0])
                form=resources.XObject[name]
                assert str(form.Subtype)=='/Form' and len(path)<3
                walk(form,form.Resources,[*path,(name,form.objgen[0])])
            if str(op) in ('Tj','TJ'):
                parts=values if str(op)=='Tj' else values[0]
                label=''.join(str(value)for value in parts if isinstance(value,pikepdf.String))
                assert resources.Font.F1.objgen==(5,0)
                calls.append(dict(path=path,text=label))
    for sheet in pdf.pages:
        assert sheet.Contents[1].objgen==(9,0)
        walk(sheet.Contents[0],sheet.Resources,[])
    return calls
received=[]
for v in info['outputs']:
    key=v['file']
    source=fixtures/v['name']
    ui=folders[key]/v['name']
    assert digest(source)==v['original']
    assert digest(ui)==digest(base/(key+'.pdf'))==v['saved']
    assert digest(base/(key+'-twice.pdf'))==v['twice']
    with pikepdf.open(source,attempt_recovery=False) as original:
        for label,file,expect in [('original',source,'start'),('desktop',ui,'second'),('next',base/(key+'-twice.pdf'),'next')]:
            with pikepdf.open(file,attempt_recovery=False) as saved:
                actual=inspect(saved)
                assert len(actual)==3
                for call,entry in zip(actual,v[expect],strict=True):
                    assert call['text']==entry['text']
                    assert call['path']==[('/'+name,number) for name,number in entry['path']]
                for obj in ([6,8,9,10] if key=='nested' else [6,8,9]):
                    assert original.get_object(obj,0).read_raw_bytes()==saved.get_object(obj,0).read_raw_bytes()
                assert actual[2]['path']==[('/'+name,number) for name,number in v['start'][2]['path']]
                received.append(dict(case=key,phase=label,file=file.name,sha=digest(file),calls=actual))
(dest/'form-branches.json').write_text(json.dumps(received,indent=2)+'\n')
print('Verified',len(received),'files, original stream bytes, shared fonts and 18 invocation paths')
