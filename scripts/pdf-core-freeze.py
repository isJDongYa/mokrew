"""Capture inputs before building, then bind the receipt to a specific tree."""
from importlib import metadata
from pathlib import Path
from hashlib import file_digest,sha256
import json,os,platform,subprocess,sys

mode, directory, sources = sys.argv[1:4]
root = Path(directory).resolve()
stage = Path(sources).resolve()
root.mkdir(parents=True,exist_ok=True)
def run(*cmd):
    return subprocess.check_output(cmd,stderr=subprocess.STDOUT).decode().strip()
def sha(p):
    with p.open('rb') as f:
        return file_digest(f, 'sha256').hexdigest()
def write(name, data):
    p=root/name
    p.parent.mkdir(parents=True,exist_ok=True)
    p.write_text(json.dumps(data,indent=2,ensure_ascii=False)+'\n')
    return sha(p)
def version(name):
    try:
        return metadata.version(name)
    except metadata.PackageNotFoundError:
        return None

if mode=='capture':
    if not (stage/'packages').is_dir():
        raise ValueError('snapshot missing')
    fixture=Path(os.environ['MOKREW_TEST1_DIR'])/'__echoink_document_fixtures__'/'pdf'
    corpus=Path(os.environ['MOKREW_PDF_CORPUS'])/'manifest.json'
    expected='824433d56d64038bf73a7fe276a24cedfccfe1a42c12a5b2f7574db9195c0a82'
    assert sha(corpus)==expected
    (root/'样本分层基线.json').write_bytes(corpus.read_bytes())
    baseline={p.relative_to(fixture).as_posix():sha(p) for p in sorted(fixture.rglob('*'))
        if p.is_file() and p.suffix.lower() in ('.pdf','.csv','.xfdf','.fdf','.png','.jpeg','.jpg','.tif','.ttf','.otf') and not p.is_symlink()}
    inputs=write('样本基线.json',{'sha256':baseline,'scope':'local-only, identifiers and digests'})
    locations=[Path('/System/Library/Fonts'),Path('/Library/Fonts'),Path.home()/'Library/Fonts']
    fonts={str(p):sha(p) for d in locations for p in sorted(d.rglob('*'))
        if p.is_file() and p.suffix.lower() in ('.otf','.ttf','.ttc','.otc','.dfont')}
    font_manifest=write('字体基线.json',fonts)
    status=subprocess.check_output(['git','status','--porcelain','-z','--untracked-files=all']).decode().split('\0')
    files={}
    for key in ('diff','ls-files'):
        args=['diff','--name-only','-z','HEAD'] if key=='diff' else ['ls-files','-z','--others','--exclude-standard']
        for f in subprocess.check_output(['git',*args]).decode().split('\0'):
            if not f:continue
            p=Path(f)
            files[f]=sha(p) if p.is_file() else None
            if p.parts[0] in ('packages','scripts'):
                assert files[f]==(sha(stage/p) if (stage/p).is_file() else None),f
    assert sha(stage/'package-lock.json')==sha(Path('package-lock.json'))
    revision=run('git','rev-parse','HEAD')
    row=dict(worktree=str(Path.cwd()),branch=run('git','branch','--show-current'),revision=revision,
        diff=sha256(subprocess.check_output(['git','diff','--binary','HEAD'])).hexdigest(),
        files=files,status=status,lock=sha(Path('package-lock.json')),inputs=inputs,corpus=expected,
        fonts=len(fonts),fontManifest=font_manifest,providers={k:sha(Path(os.environ[k])) for k in ['MOKREW_TEST_QPDF','MOKREW_TEST_OPENSSL']},
        arch=platform.machine(),os=platform.platform(),node=run('node','-v'),python=platform.python_version(),
        checks={k:version(k) for k in ('pikepdf','pymupdf','pypdf','fonttools','pillow','pyhanko')},
        qpdf=run(os.environ['MOKREW_TEST_QPDF'],'--version'),openssl=run(os.environ['MOKREW_TEST_OPENSSL'],'version'),
        poppler=run('pdftoppm','-v'),electron=run('node','-p','require("electron/package.json").version'))
    print(len(files),len(baseline),len(fonts),write('source.json',row))
elif mode=='bind':
    record=json.loads((root/'source.json').read_text())
    tree=stage/'dist/tree'
    key=sha(tree/'tree-lock.json')
    assert key==(tree/'tree-lock.sha256').read_text().strip()
    print(write(key[:12]+'/build.json',dict(record,build=key,tree=key)))
else:
    raise ValueError(mode)
