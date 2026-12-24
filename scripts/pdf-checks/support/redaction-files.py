# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Cold verification of exported files, independent of the document session."""
from pathlib import Path
import hashlib
import json
import re
import sys
from collections import Counter
import pikepdf as pdf
import pymupdf as screen
from pdfminer.high_level import extract_text
from pdfminer.layout import LAParams

def sha(data):
    return hashlib.sha256(data).hexdigest()

def decoded(document):
    # Include every object, even if it is not reachable through the page tree.
    for obj in document.objects:
        if obj is None:
            continue
        yield obj.unparse(resolved=True)
        if isinstance(obj,pdf.Stream):
            yield obj.read_bytes()
        if isinstance(obj,(pdf.Dictionary,pdf.Stream)):
            for name in ('/Alt','/ActualText','/Contents','/T','/Subject','/PrivateMemo'):
                value=obj.get(name)
                if isinstance(value,pdf.String):
                    yield str(value).encode()

def reachable(document):
    seen=set()
    def walk(item):
        if not isinstance(item,pdf.Object):
            return
        if item.is_indirect:
            if item.objgen in seen:
                return
            seen.add(item.objgen)
        if isinstance(item,(pdf.Dictionary,pdf.Stream)):
            for _,v in item.items():
                walk(v)
        elif isinstance(item,pdf.Array):
            for v in item:
                walk(v)
    walk(document.trailer)
    return seen

def audit_file(source,path,forbidden,kept,changes,output):
    report={'source':source.name,'original':sha(source.read_bytes()),'file':path.name,'sha':sha(path.read_bytes()),
            'absent':forbidden,'retained':kept,'pages':[],'images':[]}
    raw=path.read_bytes()
    assert len(re.findall(rb'(?m)^startxref\s+\d+\s+%%EOF',raw))==1
    assert raw.rstrip().endswith(b'%%EOF')
    with pdf.open(path,attempt_recovery=False) as doc:
        assert not doc.check_pdf_syntax()
        assert '/Prev' not in doc.trailer
        xref=doc.get_xref_table()
        seen=reachable(doc)
        assert seen==set(xref),(source,set(xref)-seen,seen-set(xref))
        for (num,gen),row in xref.items():
            assert row.type==1 and raw[row.offset:].startswith(f'{num} {gen} obj'.encode())
        headers=Counter((int(n),int(g)) for n,g in re.findall(rb'(?m)^(\d+) (\d+) obj\b',raw))
        assert headers==Counter(seen)
        report['objects']=len(seen)
        report['revisions']=1
        for obj in doc.objects:
            if isinstance(obj,pdf.Stream) and obj.get('/Subtype')=='/Image':
                data=obj.read_bytes()
                report['images'].append(dict(id=obj.objgen,width=int(obj.Width),height=int(obj.Height),
                    bits=int(obj.BitsPerComponent),sha=sha(data)))
                (output/(path.stem+'-image-'+str(obj.objgen[0])+'.bin')).write_bytes(data)
        audit=b'\n'.join([raw,*decoded(doc)])
        for token in forbidden:
            for codec in ('utf8','utf-16-be','utf-16-le'):
                data=token.encode(codec)
                assert data not in audit and data.hex().encode() not in audit.lower(),(path,token)
        if source.name.startswith('pdf-26'):
            assert '/StructTreeRoot' in doc.Root
            assert len(re.findall(rb'(?m)^startxref\s+\d+\s+%%EOF',source.read_bytes()))==2
    with screen.open(source) as before,screen.open(path) as after:
        assert len(before)==len(after)==len(changes)
        texts=['\n'.join(page.get_text() for page in after),extract_text(path,laparams=LAParams(detect_vertical=True))]
        for text in texts:
            for token in forbidden:
                assert token not in text
            for token in kept:
                assert token in ' '.join(text.split()),(source,token)
        report['text']=[sha(t.encode()) for t in texts]
        for a,b,changed in zip(before,after,changes):
            assert a.rect==b.rect
            x,y=a.get_pixmap(),b.get_pixmap()
            assert (x.samples!=y.samples)==changed,(path,b.number)
            # A retained word must occupy precisely the same nonblank pixels.
            candidates=[(screen.Rect(word[:4]),word[4]) for word in a.get_text('words') if len(word[4])>=4]
            samples=[]
            for rect,word in candidates:
                xa=a.get_pixmap(clip=rect)
                yb=b.get_pixmap(clip=rect)
                if xa.samples==yb.samples and xa.samples and min(xa.samples)<120:
                    samples.append([word,list(rect),sha(xa.samples)])
            assert samples,(source,b.number)
            y.save(output/(path.stem+'-cold-'+str(b.number+1)+'.png'))
            report['pages'].append(dict(page=b.number+1,changed=changed,before=sha(x.samples),after=sha(y.samples),retained=samples))
    return report

def check_images(src,dest):
    def image(d,page):
        return next(iter(d.pages[page].Resources.XObject.values()))
    def erased(a,b,n,rect):
        left,top,right,bottom=rect
        assert (a.Width,a.Height)==(b.Width,b.Height)
        data=bytearray(a.read_bytes())
        assert len(data)==int(a.Width)*int(a.Height)*n
        for y in range(top,bottom):
            start=(y*int(a.Width)+left)*n
            data[start:start+(right-left)*n]=bytes((right-left)*n)
        assert bytes(data)==b.read_bytes()!=a.read_bytes()
        assert not any(isinstance(o,pdf.Stream) and o.read_bytes()==a.read_bytes() for o in current.objects)
    with pdf.open(src) as prior,pdf.open(dest) as current:
        if src.name.startswith('pdf-29'):
            for i in (0,2):
                assert image(current,i).objgen==image(current,i+1).objgen
            a,b=image(prior,0),image(current,0)
            erased(a,b,3,(15,22,190,154))
            erased(a.SMask,b.SMask,1,(15,22,190,154))
            erased(image(prior,2),image(current,2),3,(31,18,145,141))
            assert image(prior,4).read_bytes()==image(current,4).read_bytes()
        if src.name.startswith('comparison'):
            photo=image(current,0).Resources.XObject.InnerPhoto
            assert photo.Filter=='/FlateDecode'
            assert photo.read_bytes()[(35*320+30)*3:(35*320+31)*3]==bytes(3)
            assert [int(image(current,i).BitsPerComponent) for i in (2,3,4)]==[4,1,16]

cases=[
 ('pdf-26-', ['SECRET MID-26','ARRAY SENSITIVE-26','TAGGED ALIAS SENSITIVE-26','STRUCTURE ONLY SENSITIVE-26',
             'REVISION ONE ONLY DRAFT-260'], ['LEFT SURVIVES','RIGHT SURVIVES','PUBLIC A','PUBLIC B'],[1,1,0]),
 ('pdf-27-', ['ROTATE SECRET-27','SECOND TOKEN-27','HIDDEN OCR TOKEN-27','EDITABLE OCR TOKEN-27'],
             ['LEFT QUOTE','RIGHT QUOTE','LEFT SPACED','RIGHT SPACED','PUBLIC OCR LINE RETAINED-27'],[1,1]),
 ('pdf-28-', ['STATION-28'],['Public: mounting side'],[1,1,1,1,0]),
 ('pdf-29-', [],['Public distribution copy'],[1,0,1,1,0]),
 ('comparison-29-',[],['Reference view of the same JPEG'],[1,1,1,1,1]),
 ('pdf-ui-118-', ['VISIBLE-118','HIDDEN-118'],['Public material 118'],[1]),
]
if __name__=='__main__':
    if not __debug__:
        sys.exit('Assertions required')
    fixtures, saved, root = (Path(value).resolve() for value in sys.argv[1:])
    assert not root.is_relative_to(fixtures) and not root.is_relative_to(saved)
    root.mkdir(parents=True,exist_ok=True)
    assert (saved/'exit-status.txt').read_text().strip()=='pdf26Redaction 0'
    report={'build':(saved/'build.sha256').read_text().strip(),'files':[]}
    assert len(list(saved.glob('*-redacted.pdf')))==len(cases)
    for prefix,absent,keep,changes in cases:
        original,=saved.glob(prefix+'*-redacted.pdf')
        assert original.resolve().parent==saved
        source=fixtures/original.name.replace('-redacted.pdf','.pdf')
        assert source.resolve().parent==fixtures
        path=root/original.name
        with path.open('xb') as copy:
            copy.write(original.read_bytes())
        item=audit_file(source,path,absent,keep,changes,root)
        assert item['sha']==sha(original.read_bytes())
        check_images(source,path)
        report['files'].append(item)
        print(path.name,item['objects'],len(item['pages']),len(item['images']))
    (root/'cold.json').write_text(json.dumps(report,indent=2)+'\n')
