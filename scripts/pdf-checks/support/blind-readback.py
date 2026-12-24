# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""No rendered or extracted customer content is copied into the acceptance record."""
import os, sys, json, hashlib, unicodedata, subprocess
from pathlib import Path
from PIL import Image, ImageChops
import pikepdf as p, pymupdf as m

root,out=map(Path,sys.argv[1:3])
qpdf=sys.argv[3]
sha=lambda d:hashlib.sha256(d).hexdigest()
raw=(root/'manifest.json').read_bytes()
manifest=json.loads(raw)
index={x['id'][:16]:x for x in manifest['samples'] if x['group']=='unseen'}
data=json.loads((out/'holdout.json').read_text())
assert sha(raw)==data['manifest']
policy=manifest['policy']
base=Path(os.environ['MOKREW_TEST1_DIR']).resolve(strict=True)
lookup={}
for record in json.loads((root/'lookup.json').read_text()):
    ref,rel=record['id'],record['path']
    key=ref[:16]
    assert ref==index[key]['id']==sha(rel.encode()) and key not in lookup
    assert not Path(rel).is_absolute() and '..' not in Path(rel).parts
    source=base/rel
    assert source.resolve(strict=True)==source and source.is_relative_to(base)
    lookup[key]=source
assert lookup.keys()==index.keys()
def distance(a,b):
    while a and b and a[0]==b[0]:a,b=a[1:],b[1:]
    while a and b and a[-1]==b[-1]:a,b=a[:-1],b[:-1]
    # Levenshtein alignment. Ties prefer substitutions, then deletions.
    if len(a)*len(b)>40000000:raise RuntimeError('alignment budget')
    previous=list(range(len(b)+1))
    back=[bytearray([2])*(len(b)+1)]
    for i,x in enumerate(a,1):
        costs=[i]
        row=bytearray([1])
        for j,y in enumerate(b,1):
            s=previous[j-1]+(x!=y);d=previous[j]+1;z=costs[-1]+1
            best=min(s,d,z)
            costs.append(best)
            row.append(0 if best==s else 1 if best==d else 2)
        previous=costs
        back.append(row)
    i,j=len(a),len(b)
    counts=[0,0,0]
    while i or j:
        step=back[i][j]
        if step or a[i-1]!=b[j-1]:counts[step]+=1
        if step!=2:i-=1
        if step!=1:j-=1
    return dict(substitutions=counts[0],deletions=counts[1],insertions=counts[2],total=sum(counts))

def compare(base,actual):
    rgba=Image.open(actual).convert('RGBA')
    surface=Image.new('RGB',rgba.size,'white');surface.paste(rgba,mask=rgba.getchannel('A'))
    reference=Image.open(base).convert('RGB')
    if reference.size!=surface.size:return dict(ok=False,pixels=[reference.size,surface.size])
    r,g,b=ImageChops.difference(reference,surface).split()
    diff=ImageChops.lighter(r,ImageChops.lighter(g,b)).point(lambda v:255 if v>policy['channelDelta'] else 0)
    def fraction(mask):return mask.histogram()[255]/(mask.width*mask.height)
    w,h=reference.size
    grid=policy['grid']
    worst=max(fraction(diff.crop((i*w//grid,j*h//grid,(i+1)*w//grid,(j+1)*h//grid))) for i in range(grid) for j in range(grid))
    full=fraction(diff)
    return dict(ok=full<=policy['maxGlobalFraction'] and worst<=policy['maxZoneFraction'],full=full,worst=worst)

def warning_classes(path,messages):
    # Keep the original digests alongside path-independent classes. No document
    # text or temporary paths leave the private directory.
    prefix='WARNING: '+str(path)+' '
    return [sha((('WARNING: <file> '+w[len(prefix):]) if w.startswith(prefix) else w).encode())
            for w in messages]


def verify(source,saved,title):
    q=subprocess.run([qpdf,'--check',saved],timeout=30,capture_output=True)
    original=subprocess.run([qpdf,'--check',source],timeout=30,capture_output=True)
    with p.open(source,attempt_recovery=False) as src:
        original_warnings=src.check_pdf_syntax()
    with p.open(saved,attempt_recovery=False) as doc:
        hit=str(doc.docinfo.get('/Title',''))==title
        warnings=doc.check_pdf_syntax()
    with m.open(source) as before,m.open(saved) as after:
        changed=[]
        for k,(a,b) in enumerate(zip(before,after),1):
            if (a.rect!=b.rect or a.get_text()!=b.get_text() or len(a.get_links())!=len(b.get_links())
                or len(list(a.widgets()))!=len(list(b.widgets())) or
                sha(a.get_pixmap().samples)!=sha(b.get_pixmap().samples)):changed.append(k)
        return dict(target=hit,pages=len(after),samePages=len(before)==len(after),changed=changed,repaired=after.is_repaired,
                    qpdf=q.returncode,warningCount=len(warnings),originalQpdf=original.returncode,
                    originalWarnings=len(original_warnings),
                    warnings=[sha(w.encode()) for w in warnings],sourceWarnings=[sha(w.encode()) for w in original_warnings],
                    warningClasses=warning_classes(saved,warnings),sourceClasses=warning_classes(source,original_warnings),
                    strict=not (q.returncode or warnings or after.is_repaired))

rows=[]
for measure in data['measures']:
    code=measure['key']
    spec=index[code]
    case=out/code
    reference=root/code
    source=reference/'source.pdf'
    actual=lookup[code]
    result=dict(id=code,source=spec['source'],sha256=spec['sha256'],pages=spec['pages'],process=measure['process'],
        bytesValid=spec['sha256']==sha(source.read_bytes()),sourceIntact=spec['sha256']==sha(actual.read_bytes()),
        open=measure.get('open',False),refChars=spec['oracle']['chars'],errors=measure.get('errors',{}),
        edit=measure.get('history',False),reopen=measure.get('reopened',False))
    rows.append(result)
    if not measure.get('written'):
        original=subprocess.run([qpdf,'--check',source],timeout=30,capture_output=True)
        result['originalQpdf']=original.returncode
    if (case/'actual.txt').exists():
        expected=(reference/'expected.txt').read_text()
        assert sha(expected.encode())==spec['oracle']['glyphText']
        text=''.join(unicodedata.normalize('NFC',(case/'actual.txt').read_text()).split())
        result.update(chars=len(text),exact=text==expected and len(expected)>0,textSha=sha(text.encode()))
        if expected:
            result.update(distance(expected,text))
    if (case/'actual.png').exists():
        assert sha((case/'actual.png').read_bytes())==measure['rendered']
        result['rasterSha256']=measure['rendered']
        with Image.open(reference/'expected.png') as expected:
            assert sha(expected.tobytes())==spec['oracle']['pixels']
        result['render']=compare(reference/'expected.png',case/'actual.png')
    if measure.get('written'):
        path=case/'saved.pdf'
        assert sha(path.read_bytes())==measure['written']
        try:result['verify']=verify(source,path,'Document inspection '+code[:8])
        except Exception as e:result['verifyError']=type(e).__name__
    result['visuallyClose']=result.get('render',{}).get('ok',False)
    checked=result.get('verify',{})
    result['write']=result['reopen'] and checked.get('target',False)
    result['untouched']=checked.get('samePages',False) and not checked['changed']
    result['interop']=result['write'] and result['untouched'] and checked.get('strict',False)

def tally(k):
    tested=[r for r in rows if k!='exact' or r['refChars']]
    misses=[r['id'] for r in tested if not r.get(k) or r['process']!=0]
    return dict(passed=len(tested)-len(misses),denominator=len(tested),failed=misses)
metrics={k:tally(k) for k in ['open','exact','visuallyClose','edit','write','untouched','interop']}
report=dict(manifest=sha(raw),metrics=metrics,rows=rows)
(out/'checked.json').write_text(json.dumps(report,indent=2)+'\n')
