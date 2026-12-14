"""Revalidate controlled PDF samples and tree-lock materials after relocation.

Use python3 scripts/check-pdf-core-manifest.py <frozen-build.json> <test1> <dist/tree> [evidence-dir].
The build JSON stays in its original layout below the acceptance root. No PDF bytes are published.
"""
from pathlib import Path
import hashlib,json,os,sys,tempfile,shutil

def digest(data):return hashlib.sha256(data).hexdigest()
def sha(path):
    with path.open('rb') as f:return hashlib.file_digest(f,'sha256').hexdigest()

def require(condition,reason):
    if not condition:raise ValueError(reason)

def check(base,key,expected):
    file=(base/key).resolve(strict=True)
    require(file.is_relative_to(base.resolve()),'outside root')
    require(sha(file)==expected,'hash mismatch '+digest(str(key).encode()))

def recheck(tests,samples):
    expected={s['id']:s for s in samples}
    require(len(samples)==len(expected),'duplicate identifiers')
    found=set()
    for file in tests.rglob('*'):
        if file.is_symlink() or not file.is_file() or file.suffix.lower()!='.pdf':continue
        key=file.relative_to(tests).as_posix()
        k=digest(key.encode('utf8'))
        if k not in expected:continue
        check(tests,key,expected[k]['sha256'])
        require(file.stat().st_size==expected[k]['bytes'],'size mismatch '+k)
        found.add(k)
    require(found==set(expected),'missing controlled files '+','.join(sorted(set(expected)-found)))
    return len(found)

def build_check(tree,manifest):
    key=manifest['build']
    require((tree/'tree-lock.sha256').read_text().strip()==key==manifest['tree'],'wrong lock')
    check(tree,'tree-lock.json',key)
    materials=json.loads((tree/'tree-lock.json').read_text())['materials']
    require(bool(materials),'empty tree')
    for rel,expected in materials.items():check(tree,rel,expected)
    return len(materials)

def verify(manifest,tests,tree):
    root=manifest.parent.parent
    frozen=json.loads(manifest.read_text())
    index=root/'基线'/(frozen['inputs']+'.json')
    if not index.exists():index=root/'样本基线.json'
    require(sha(index)==frozen['inputs'],'frozen sample index changed')
    for kind,k in [('字体基线.json','fontManifest'),('样本分层基线.json','corpus')]:
        check(root,kind,frozen[k])
    subset=json.loads((root/'样本分层基线.json').read_text())['samples']
    files=json.loads(index.read_text())['sha256']
    for file,expected in files.items():check(tests,'__echoink_document_fixtures__/pdf/'+file,expected)
    return dict(build=frozen['build'],manifest=sha(manifest),corpus=frozen['corpus'],
                samples=recheck(tests,subset),fixtures=len(files),
                materials=build_check(tree,frozen),head=frozen['revision'],branch=frozen['branch'],
                fontManifest=frozen['fontManifest'],fonts=frozen['fonts'],sourceChanges=len(frozen['files']))

def negative(tests,manifest):
    frozen=json.loads(manifest.read_text())
    corpus=json.loads((manifest.parent.parent/'样本分层基线.json').read_text())
    samples=[s for s in corpus['samples'] if s.get('group') in ['baseline','minimal','fixture']]
    with tempfile.TemporaryDirectory() as scratch:
        folder=Path(scratch)
        for sample in samples:
            rel='__echoink_document_fixtures__/pdf/'+sample['fixture']
            dst=folder/rel
            dst.parent.mkdir(exist_ok=True,parents=True)
            shutil.copyfile(tests/rel,dst)
        count=recheck(folder,samples)
        with dst.open('ab') as f:f.write(b'% changed')
        try:recheck(folder,samples)
        except ValueError as e:require('hash mismatch' in str(e),'wrong failure')
        else:raise AssertionError('changed file accepted')
        dst.unlink()
        try:recheck(folder,samples)
        except ValueError as e:require('missing' in str(e),'wrong failure')
        else:raise AssertionError('missing file accepted')
        (folder/'tree-lock.sha256').write_text('0'*64)
        try:build_check(folder,frozen)
        except ValueError as e:require('wrong lock' in str(e),'wrong failure')
        else:raise AssertionError('wrong runtime accepted')
    return dict(relocated=count,changed='rejected',missing='rejected',foreignLock='rejected')

if __name__=='__main__':
    manifest,tests,tree=map(Path,sys.argv[1:4])
    record=verify(manifest,tests,tree)
    if len(sys.argv)>4:
        record.update(negative(tests,manifest))
        (Path(sys.argv[4])/'identity.json').write_text(json.dumps(record,indent=2)+'\n')
    print('Verified',record)
