"""Freeze the local PDF strata independently of the engine. No file data in the manifest."""
from pathlib import Path
from collections import Counter
import hashlib, os, sys, json, unicodedata, platform
import pikepdf as p
import pymupdf as m

root=Path(os.environ['MOKREW_TEST1_DIR']).resolve(strict=True)
output=Path(sys.argv[1])
output.mkdir(exist_ok=True,parents=True)
baseline=json.loads(Path(__file__).with_name('pdf-core-baseline.json').read_text())
known={x['sha256'] for x in baseline['cases']}
def sha(data):
    return hashlib.sha256(data).hexdigest()

def absolute(path):
    return path.resolve().relative_to(root).as_posix()

def canonical(value):
    return ''.join(unicodedata.normalize('NFC',value).split())

def classify(name):
    parts=name.split('/')
    if parts[0]=='pdf':
        if 'nature(' in name or '杜博骏' in name:return 'publication'
        return 'chart' if 'best_nodes' in name else 'translated-report'
    if parts[0]=='files':return 'sample-document'
    if parts[0]=='__echoink_docx_e2e__':return 'office-export'
    if parts[0]!='__echoink_document_fixtures__':return 'unclassified'
    if parts[-1].startswith('pdf-core-mokrew-k222-public-'):return 'public-document'
    if parts[-1].startswith('pdf-core-mokrew-'):return 'minimal'
    return 'reference-fixture' if parts[-1].startswith('comparison-') or len(parts)>3 else 'fixture'

rows=[]
files=[]
cohort=set()
for path in sorted(root.rglob('*')):
    if not path.is_file() or path.suffix.lower()!='.pdf' or path.is_symlink():continue
    rel=absolute(path)
    code=sha(rel.encode())
    source=classify(rel)
    raw=path.read_bytes()
    digest=sha(raw)
    group='baseline' if digest in known else 'fixture'
    if source in ['publication','chart','translated-report','sample-document','office-export']:
        group='unseen' if digest not in known and digest not in cohort else 'duplicate'
        cohort.add(digest)
    if source=='minimal':group='minimal'
    if source=='public-document':group='public-supplement'
    if source=='unclassified':group='unclassified'
    row=dict(id=code,sha256=digest,bytes=len(raw),source=source,group=group)
    if rel.startswith('__echoink_document_fixtures__/pdf/'):row['fixture']=rel.split('/pdf/',1)[1]
    else:row['controlled']=True
    rows.append(row)
    try:
        with p.open(path,attempt_recovery=False) as doc:
            row.update(strict='open',pages=len(doc.pages),encrypted=doc.is_encrypted,form='/AcroForm' in doc.Root,
                tagged='/StructTreeRoot' in doc.Root,hasOutlines='/Outlines' in doc.Root)
    except p.PasswordError:row.update(strict='credential-required')
    except Exception as e:row.update(strict='rejected',reason=type(e).__name__)
    if group!='unseen':continue
    # The raw independent text is confined to the worktree, never published.
    target=output/code[:16]
    target.mkdir(exist_ok=True)
    sample=target/'source.pdf'
    if sample.exists():
        assert sha(sample.read_bytes())==digest
    else:
        with sample.open('xb') as h:h.write(raw)
    files.append(dict(id=code,path=rel))
    with m.open(sample) as external:
        assert not external.needs_pass and not external.is_repaired
        assert len(external)==row['pages']
        page=external[0]
        text=canonical(page.get_text('text',sort=False))
        pixels=page.get_pixmap(matrix=m.Matrix(baseline['pixelPolicy']['scale'],baseline['pixelPolicy']['scale']),alpha=False)
        pixels.save(target/'expected.png')
        (target/'expected.txt').write_text(text)
        row['oracle']=dict(page=1,width=page.rect.width,height=page.rect.height,chars=len(text),
            glyphText=sha(text.encode()),pixels=sha(pixels.samples),links=len(page.get_links()),widgets=len(list(page.widgets())))
summary=dict(policy=baseline['pixelPolicy'],reference=dict(pikepdf=p.__version__,pymupdf=m.VersionBind,
             python=platform.python_version(),normalization='NFC; remove Unicode whitespace; source drawing order'),
             scope='test1 only, local verification, no redistribution',samples=rows)
manifest=(json.dumps(summary,ensure_ascii=False,indent=2)+'\n').encode()
path=output/'manifest.json'
if path.exists():assert path.read_bytes()==manifest,'PDF corpus or reference changed. Record a new cohort.'
else:
    with path.open('xb') as f:f.write(manifest)
(output/'lookup.json').write_text(json.dumps(files))
print(sha(manifest),len(rows),Counter(item['group'] for item in rows),Counter(item['source'] for item in rows))
print('strict',Counter(item['strict'] for item in rows))
