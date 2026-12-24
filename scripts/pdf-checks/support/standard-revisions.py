# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Independent read of the revision, compressed-object and prefix witnesses."""
from pathlib import Path
from hashlib import sha256
import json
import re
import subprocess
import sys
import pikepdf

directory=Path(sys.argv[1])
window=Path(sys.argv[2])


def checksum(b):
    return sha256(b).hexdigest()


def load(path, name):
    return json.loads((path/(name+'.json')).read_bytes())


def check(name,proof):
    src=directory/(name+'-inc.pdf')
    pair={}
    for kind in ('inc','full'):
        path=src if kind=='inc' else directory/(name+'-full.pdf')
        assert checksum(path.read_bytes())==proof[kind]['sha256']
        with pikepdf.open(path,attempt_recovery=False) as pdf:
            ids=[bytes(v).hex() for v in pdf.trailer.ID]
            assert ids==proof[kind]['ids'] and ids[0]==proof['before'][0] and ids[1]!=proof['before'][1]
            assert str(pdf.docinfo.Title)==proof['title']
            pair[kind]=dict(ids=ids,pages=len(pdf.pages))
            if name.startswith('hybrid'):
                text=pdf.Root.HarborObjStreamWitness
                font=pdf.pages[0].Resources.Font.F1
                assert str(text)=='Compressed second' and str(font.BaseFont)=='/Helvetica'
                assert '/RetiredWitness' not in pdf.Root
                if kind=='full':
                    assert not any(isinstance(o,pikepdf.Stream) and str(o.get('/Type'))=='/ObjStm' for o in pdf.objects)
                    for entry in [text,font]:
                        assert re.search(rb'(?m)^%d %d obj\b'%entry.objgen,path.read_bytes())
                pair[kind]['objects']=[text.objgen,font.objgen]
    return pair


def render(path, n):
    data=subprocess.run(['pdftoppm','-r','72','-singlefile','-f',str(n),'-l',str(n),'-png',str(path)],
                         check=True,stdout=subprocess.PIPE)
    assert data.stdout.startswith(b'\x89PNG')
    return checksum(data.stdout)


def compare(folder,names):
    pages=None
    for name in names:
        path=folder/(name+'.pdf')
        with pikepdf.open(path,attempt_recovery=False) as pdf:
            hashes=[render(path,n+1) for n in range(len(pdf.pages))]
        if pages:assert pages==hashes
        pages=hashes
    return pages


a=load(directory,'S02-011')
b=load(directory,'S02-012')
for stem,proof in [('tagged',a['first']),('hybrid',b['proof'])]:
    with pikepdf.open(directory/(stem+'-base.pdf'),attempt_recovery=False) as pdf:
        assert [bytes(i).hex()for i in pdf.trailer.ID]==proof['before']
proof={'first':check('tagged-first',a['first']),'next':check('tagged-next',a['second']),
       'hybrid':check('hybrid-expanded',b['proof'])}
proof['taggedRenders']=compare(directory,['tagged-base','tagged-first-inc','tagged-first-full','tagged-next-inc','tagged-next-full'])
proof['hybridRenders']=compare(directory,['hybrid-source','hybrid-base','hybrid-expanded-inc','hybrid-expanded-full'])
first=(window/'first-window.pdf').read_bytes()
whole=(window/'first-page.pdf').read_bytes()
assert whole.startswith(first) and len(first)==1592 and len(whole)==3127
info=load(window,'S02-015')
assert info['hash']==checksum(first)
found={}
for item in info['input']['dependencies']:
    start,end=item['start'],item['end']
    ref=item['objectRef']
    assert 0<=start<end<=len(first)
    raw=first[start:end]
    assert raw.startswith(ref.replace(':',' ').encode()+b' obj') and raw.endswith(b'endobj')
    found[ref]=checksum(raw)
with pikepdf.open(window/'first-page.pdf',attempt_recovery=False) as pdf:
    page=pdf.pages[0]
    refs=[page.obj,page.Resources,page.Resources.Font.F1,page.Contents,*page.Contents,page.MediaBox,page.CropBox]
    assert {'%d:%d'%v.objgen for v in refs}==set(found)
    assert len(pdf.pages)==3 and pdf.check_linearization()
bad=(window/'shared-offset.pdf').read_bytes()
assert bad==whole.replace(b'/S 49 ',b'/S 99 ',1)
proof['windows']=dict(refs=found,reads=info['trace'],renders=compare(window,['first-page','shared-offset']))
(directory/'comparison.json').write_text(json.dumps(proof,indent=2))
print('checked identifiers, object consumers, partial dependencies and page renders')
