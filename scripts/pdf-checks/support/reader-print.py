# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""PDFKit intermediary plus strict checks of actual files, in a private output directory."""
import hashlib,json,os,re,sys,subprocess
from pathlib import Path
from PIL import Image
import pikepdf as p
import pymupdf as m

from tempfile import TemporaryDirectory

out,desktop,editor=map(Path,sys.argv[1:4])
build,qpdf=sys.argv[4:]
source=desktop/'original-states.pdf'
form=desktop/'saved-states.pdf'
body=editor/'pdf-ast-shared-edit-reopened.pdf'
digest=lambda f:hashlib.sha256(f.read_bytes()).hexdigest()
assert digest(form)==json.loads((desktop/'states.json').read_text())['saved']
assert digest(body)==json.loads((editor/'pdf-ast-shared-edit-evidence.json').read_text())['savedSha256']
independent=out/'independent-checked.pdf'
with p.open(source,attempt_recovery=False) as doc,p.open(form,attempt_recovery=False) as actual:
    bt=doc.pages[0].Annots[-1]
    bt.AS=bt.V=p.Name.Yes
    saved=actual.pages[0].Annots[-1]
    assert saved.V==saved.AS==bt.V and saved.AP==bt.AP
    doc.save(independent,deterministic_id=True)

src=Path(__file__).with_name('reader-print.m')
with TemporaryDirectory(prefix='pdfkit-') as work:
    binary=Path(work)/'reader'
    subprocess.run(['clang','-O1','-fobjc-arc','-Wall','-framework','AppKit','-framework','PDFKit',src,'-o',binary],check=True,timeout=20)
    with (out/'pdfkit.log').open('w') as log:
        process=subprocess.run([binary,body,form,out,source,independent],env={**os.environ,'CG_PDF_VERBOSE':'1'},
            timeout=30,stdout=log,stderr=subprocess.STDOUT)
messages={}
section='startup'
for line in (out/'pdfkit.log').read_text(errors='replace').splitlines():
    if line.startswith('STAGE '):section=line.split()[1]
    if re.search(r'error|invalid |fail|warning|repair|unexpected',line,re.I):
        messages.setdefault(section,[]).append(line[:200])
print('PDFKit diagnostics',messages)
process.check_returncode()
result=json.loads((out/'reader.json').read_text())
result.update(messages=messages,build=build,witness=digest(src),inspector=digest(Path(__file__)),files={})
def inspect(file):
    q=subprocess.run([qpdf,'--check',file],timeout=15,capture_output=True)
    with p.open(file,attempt_recovery=False) as doc,m.open(file) as reopened:
        warning=doc.check_pdf_syntax()
        row=dict(sha=digest(file),pages=len(reopened),repaired=reopened.is_repaired,qpdf=q.returncode,
                 warnings=[w.split(' (object ')[-1][:145] for w in warning])
        result['files'][file.name]=row
        if len(doc.pages)==1 and '/Annots' in doc.pages[0]:
            bt=doc.pages[0].Annots[-1]
            row.update(field=str(bt.get('/V')),state=str(bt.get('/AS')),normal='stream' if isinstance(bt.AP.N,p.Stream) else sorted(bt.AP.N.keys()))
        return row
for f in source,body,form,independent,out/'body.print.pdf',out/'form.print.pdf':
    row=inspect(f)
    assert not (row['qpdf'] or row['warnings'] or row['repaired']),row
for file in ['reader-control.pdf','reader-control-off.pdf','reader-revision.pdf']:
    inspect(out/file)
def color(pix,sample):assert all(abs(x-y)<=3 for x,y in zip(pix,sample)),(pix,sample)
green=(0,153,0)
blue=(191,223,255)
with m.open(out/'body.print.pdf') as doc:
    assert len(doc)==3 and len(doc[0].search_for('UPPER GREEN TIDE LOWER'))==1
    assert not doc[0].search_for('RED TIDE') and not doc[0].search_for('BLUE TIDE')
    with Image.open(out/'body.png') as img:
        assert img.size==(480,800)
        assert img.crop((30,338,437,384)).convert('L').histogram()[0]>60
with m.open(out/'form.print.pdf') as doc:
    page=doc[0]
    assert [s.strip() for s in page.get_text().splitlines()]==['Route 7','Bay 2','OK','Seal']
    pix=page.get_pixmap()
    assert (pix.width,pix.height)==(612,792)
    color(pix.pixel(426,322),green)
    color(pix.pixel(149,284),blue)
with Image.open(out/'form.png') as img,Image.open(out/'toggled.png') as changed:
    color(img.getpixel((640,132)),green)
    color(img.getpixel((86,76)),blue)
    color(changed.getpixel((640,132)),(255,255,255))
# Distinguish supported read/copy/print from warnings in a subsequent third-party rewrite.
off=result['files']['reader-control-off.pdf']
revised=result['files']['reader-revision.pdf']
result['offAfterExternalWrite']=dict(observed=result['reopened'][1],expected=0,
    correct=result['reopened'][1]==0 and revised['state']=='/Off' and revised['field']=='/Off',
    control=result['independentAfterReaderSave'],
    alsoOnIndependent=(result['independentAfterReaderSave']==result['reopened'][1] and
       all(off[k]==revised[k] for k in ('field','state','normal'))))
(out/'checked.json').write_text(json.dumps(result,indent=2)+'\n')
print('PDFKit external rewrite',result['offAfterExternalWrite'])
assert result['offAfterExternalWrite']['correct'] or result['offAfterExternalWrite']['alsoOnIndependent']
assert not any(messages.get(k) for k in ['startup','body','form'])
print('Verified independent opens, private selection, displayed and printed values, widget interaction and external rewrite attribution')
