# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Check marked, redacted, cleaned, signed and printed files from isolated desktop runs."""
import hashlib
import json
from pathlib import Path
import re
import subprocess
import sys

import pikepdf
import pymupdf
from pdfminer.high_level import extract_text
from pdfminer.layout import LAParams

fixtures, output = map(Path, sys.argv[1:3])
folders = {name: Path(dest) for name, dest in json.load(sys.stdin).items()}
desktop = {label:folders[name] for label,name in {
    'marks':'pdf25Marks', 'redaction':'pdf26Redaction', 'cleanup':'pdf26Cleanup',
    'appearance':'pdf30Appearance', 'signing':'pdf31Signing',
}.items()}
paths = [file for directory in folders.values() for file in sorted(directory.glob('*.pdf'))]
assert len({f.name for f in paths})==len(paths)
# Share the existing strict object, signature-range, CMS, revision and tamper checks.
signed = Path(__file__).with_name('signed-copies.py')
records = json.loads(subprocess.check_output([sys.executable,signed,*paths],timeout=90))
evidence = {key:{k:v for k,v in row.items() if k not in ('text','fields','notes','pixels','path')}
            for key,row in records.items()}
assert len(evidence)==len(paths)


def sha(data):
    return hashlib.sha256(data).hexdigest()


def check_file(path):
    row=evidence[path.name]
    assert row['sha256']==sha(path.read_bytes())
    return row


def signatures(path):
    return check_file(path)['signatures']


def text_redaction(source,target,remove,keep):
    raw=target.read_bytes()
    as_text=extract_text(target,laparams=LAParams(detect_vertical=True))
    with pymupdf.open(source) as original, pymupdf.open(target) as after:
        assert len(original)==len(after)
        current='\n'.join(page.get_text() for page in after)
        assert all(token not in current and token not in as_text for token in remove)
        assert all(token in current and token in as_text for token in keep)
        # The source's ActualText alias intentionally hides the physical labels.
        flags=pymupdf.TEXTFLAGS_SEARCH | pymupdf.TEXT_IGNORE_ACTUALTEXT
        positions={}
        for token in keep:
            before=[(p.number,list(r)) for p in original for r in p.search_for(token,flags=flags)]
            now=[(p.number,list(r)) for p in after for r in p.search_for(token,flags=flags)]
            assert len(before)==len(now)>0,(token,before,now)
            for (a,old),(b,new) in zip(before,now):
                assert a==b and max(abs(x-y) for x,y in zip(old,new))<.1,(token,before,now)
            positions[token]=now
        assert after.version_count==1
        assert len(re.findall(rb'startxref\s+\d+\s+%%EOF',raw))==1
        assert raw.rstrip().endswith(b'%%EOF')
    # Inspect every xref object, including objects not referenced by a page.
    streams=0
    with pikepdf.open(target,attempt_recovery=False) as pdf:
        assert '/Prev' not in pdf.trailer
        data=[raw]
        for item in pdf.objects:
            if isinstance(item,pikepdf.Stream):
                data.append(item.read_bytes(decode_level=pikepdf.StreamDecodeLevel.all))
                streams+=1
            elif isinstance(item,pikepdf.Object):
                data.append(item.unparse())
        for token in remove:
            for encoding in ('ascii','utf-16-be','utf-16-le'):
                value=token.encode(encoding)
                assert all(value not in payload and value.hex().encode() not in payload.lower() for payload in data),token
    evidence[target.name].update(removed=remove,remainingPositions=positions,decodedStreams=streams,
                                 sourceHash=sha(source.read_bytes()),tolerancePoints=.1)


def audit_redacted_objects(target):
    src=fixtures/(target.stem.removesuffix('-redacted')+'.pdf')
    plan={
        'pdf-26-':(['SECRET MID-26','ARRAY SENSITIVE-26','STRUCTURE ONLY SENSITIVE-26','TAGGED ALIAS SENSITIVE-26',
                    'REVISION ONE ONLY DRAFT-260'],['RIGHT SURVIVES'],1),
        'pdf-27-':(['ROTATE SECRET-27','SECOND TOKEN-27','HIDDEN OCR TOKEN-27','EDITABLE OCR TOKEN-27'],
                   ['PUBLIC OCR LINE RETAINED-27'],1),
        'pdf-28-':(['STATION-28','80 300 420 180 re','64 420 m 140 490 230 380 320 455 c S','90 300 180 100 re W f'],
                   ['Public: mounting side'],2),
        'pdf-29-':([],['Public distribution copy'],0),
        'comparison-29-':([],['Reference view of the same JPEG'],0),
        'pdf-ui-118-':(['VISIBLE-118','HIDDEN-118','125 171 55 3 re'],['Public material 118'],0)
    }
    excluded,retained,marks=next(value for prefix,value in plan.items() if target.name.startswith(prefix))
    raw=target.read_bytes()
    assert raw.rstrip().endswith(b'%%EOF') and len(re.findall(rb'startxref\s+\d+\s+%%EOF',raw))==1
    assert evidence[target.name]['marks']==marks
    with pikepdf.open(target,attempt_recovery=False) as doc:
        assert not any(k in doc.trailer for k in ['/Prev','/XRefStm'])
        # Traverse *all* dictionaries and arrays starting from the trailer, including
        # structure, metadata, forms, layer resources and non-page dependencies.
        seen=set()
        strings=[]
        def visit(item):
            if not isinstance(item,pikepdf.Object): return
            if item.is_indirect:
                if item.objgen in seen: return
                seen.add(item.objgen)
            if isinstance(item,pikepdf.Array):
                for child in item: visit(child)
            elif isinstance(item,(pikepdf.Dictionary,pikepdf.Stream)):
                for _,child in item.items(): visit(child)
            elif isinstance(item,pikepdf.String):
                strings.append(bytes(item))
        visit(doc.trailer)
        listed=set(doc.get_xref_table())
        assert listed==seen,(target.name,listed-seen,seen-listed)
        payloads=[raw,*strings]
        images={}
        streams=0
        for obj in doc.objects:
            if isinstance(obj,pikepdf.Stream):
                decoded=obj.read_bytes(decode_level=pikepdf.StreamDecodeLevel.all)
                payloads.append(decoded)
                streams+=1
                if obj.get('/Subtype')==pikepdf.Name.Image:
                    images[str(obj.objgen)]=[int(obj.Width),int(obj.Height),int(obj.BitsPerComponent),sha(decoded)]
            elif isinstance(obj,pikepdf.Object): payloads.append(obj.unparse())
        for token in excluded:
            for code in ('ascii','utf-16-be','utf-16-le'):
                value=token.encode(code)
                assert not any(value in packet or value.hex().encode() in packet.lower() for packet in payloads),token
        if target.name.startswith('pdf-ui-118-'):
            assert any(b'HIDDEN-KEEP-118' in payload for payload in payloads)
        structure='/StructTreeRoot' in doc.Root
    with pymupdf.open(target) as mu:
        copied=extract_text(target,laparams=LAParams(detect_vertical=True))
        physical=' '.join(page.get_text(flags=pymupdf.TEXTFLAGS_TEXT | pymupdf.TEXT_IGNORE_ACTUALTEXT) for page in mu)
        for token in excluded:
            assert token not in copied and token not in physical
        for token in retained:
            assert token in copied and token in physical,(target.name,token)
        all_images=[sha(mu.extract_image(xr)['image']) for xr in range(1,mu.xref_length())
                    if mu.xref_get_key(xr,'Subtype')[1]=='/Image']
        assert len(all_images)==len(images)
        vectors=[len(page.get_drawings()) for page in mu]
    evidence[target.name]['independentAudit']=dict(source=src.name,sourceSHA256=sha(src.read_bytes()),excluded=excluded,
        retained=retained,pendingMarks=marks,objectCount=len(listed),unreachable=0,strings=len(strings),
        decoded=streams,rawImages=images,extractedImages=all_images,structureTree=structure,paths=vectors,
        pdfminer=sha(copied.encode()),physical=sha(physical.encode()),
        scope='Selected marks only. Other marks and non-target content remain. No inference about arbitrary image semantics.')


for folder in ('marks','redaction','appearance','signing','cleanup'):
    paths=sorted(desktop[folder].glob('*.pdf'))
    assert len(paths)=={'marks':2,'redaction':6,'appearance':2,'signing':2,'cleanup':1}[folder],folder
    for path in paths:
        check_file(path)
        if folder=='appearance':
            assert signatures(path)==[]
        if folder=='marks':
            assert evidence[path.name]['marks']>0
        if folder=='redaction':
            assert evidence[path.name]['revisions']==1
            audit_redacted_objects(path)
        if folder=='cleanup':
            with pymupdf.open(path) as clean:
                evidence[path.name]['remainingAttachments']=clean.embfile_names()
pending=desktop['marks']/'pdf-25-desktop-marks.pdf'
with pymupdf.open(pending) as doc:
    assert 'HARBOR PRIVATE ALPHA' in doc[0].get_text()
    evidence[pending.name]['sourceRetained']=True
first=desktop['signing']/'pdf-31-ui-certified.pdf'
second=desktop['signing']/'pdf-31-ui-cosigned.pdf'
assert second.read_bytes().startswith(first.read_bytes())
first_sigs=signatures(first)
second_sigs=signatures(second)
assert len(first_sigs)==1 and len(second_sigs)==2
assert first_sigs[0]==second_sigs[0]
assert [sig['signatures'] for sig in second_sigs]==[1,2]
assert first_sigs[0]['end']==first.stat().st_size and second_sigs[1]['end']==second.stat().st_size
for number,exclude,retain in [
    (26,['SECRET MID-26','ARRAY SENSITIVE-26','STRUCTURE ONLY SENSITIVE-26','TAGGED ALIAS SENSITIVE-26','REVISION ONE ONLY DRAFT-260'],
     ['LEFT SURVIVES','RIGHT SURVIVES','PUBLIC A','PUBLIC B']),
    (27,['ROTATE SECRET-27','SECOND TOKEN-27','HIDDEN OCR TOKEN-27','EDITABLE OCR TOKEN-27'],
     ['LEFT QUOTE','RIGHT QUOTE','LEFT SPACED','RIGHT SPACED','PUBLIC OCR LINE RETAINED-27']),
]:
    src,=fixtures.glob('pdf-'+str(number)+'-*.pdf')
    text_redaction(src,desktop['redaction']/(src.stem+'-redacted.pdf'),exclude,retain)
for prefix in ['pdf-29-','comparison-29-','pdf-28-']:
    target,=(desktop['redaction']).glob(prefix+'*-redacted.pdf')
    src=fixtures/(target.stem.removesuffix('-redacted')+'.pdf')
    with pymupdf.open(src) as original,pymupdf.open(target) as result:
        assert len(original)==len(result)
        changed=[i+1 for i in range(len(result)) if original[i].get_pixmap().samples!=result[i].get_pixmap().samples]
        assert changed
        evidence[target.name]['pagesWithVisualChanges']=changed
for folder,name,expected in [
    ('pdfPrintLayout','pdf-59-label-portrait-75-percent-36-pt-margins.pdf',[(612,792)]),
    ('pdfPrintLayout','pdf-59-letter-print-no-comments.pdf',[(792,612),(612,792)]),
    ('pdfPrintLayout','pdf-59-actual-print-pages.pdf',[(540,320),(800,1000)]),
    ('pdfPrintLayout','pdf-59-rotated-view-same-native-print.pdf',[(540,320),(800,1000)]),
    ('pdfBatchPrint','batch-77-59-reordered-print-output.pdf',[(612,792),(540,320)]),
]:
    path=folders[folder]/name
    record=check_file(path)
    with pymupdf.open(path) as doc:
        record['boxes']=[(p.rect.width,p.rect.height) for p in doc]
        assert [(round(w),round(h)) for w,h in record['boxes']]==expected
        assert all(not list(p.annots()) for p in doc)
        if '75-percent' in name:
            art,=doc[0].get_image_info()
            record['contentBox']=list(art['bbox'])
            assert all(abs(x-y)<.5 for x,y in zip(art['bbox'],(103.5,276,508.5,516)))
theme,=[p for p in folders['pdfPrintLayout'].glob('pdf-59-actual-print-*.pdf') if not p.stem.endswith('pages')]
check_file(theme)
original=theme.parent/'pdf-59-actual-print-pages.pdf'
def compare_variant(path):
    from PIL import Image,ImageChops
    def image(page):
        pix=page.get_pixmap()
        return Image.frombytes('RGB',(pix.width,pix.height),pix.samples)
    with pymupdf.open(original) as a,pymupdf.open(path) as b:
        assert len(a)==len(b)==2
        comparisons=[]
        for left,right in zip(a,b):
            assert left.rect==right.rect
            src,=left.get_image_info(hashes=True)
            dest,=right.get_image_info(hashes=True)
            assert src['digest']==dest['digest'] and src['bbox']==dest['bbox']
            diff=ImageChops.difference(image(left),image(right))
            rect=diff.getbbox()
            maximum=max(hi for _,hi in diff.getextrema())
            # Record the subpixel border of Chromium's fractional media box.
            # Source artwork and its placement must still match exactly.
            assert not rect or (rect[1]>=int(left.rect.height)-1 and maximum<=2)
            comparisons.append({'difference':rect,'maxChannelDelta':maximum,'identicalArtwork':True})
        evidence[path.name]['appearanceComparison']=comparisons
compare_variant(theme.parent/'pdf-59-rotated-view-same-native-print.pdf')
compare_variant(theme)

native=folders['pdfPrintLayout']/'pdf-59-native-source-reopened.pdf'
with pymupdf.open(native) as doc:
    assert len(doc)==3 and doc.version_count==2
    assert doc[0].rect.width==240 and 'Print flow native proof' in doc[0].get_text()
    assert [annot.type[1] for annot in doc[1].annots()]==['Square']
    check_file(native).update(revisions=doc.version_count,sourceSHA256=sha((fixtures/'pdf-59-canal-print-range-and-paper.pdf').read_bytes()))
(output/'outputs.json').write_text(json.dumps(evidence,indent=2,ensure_ascii=False)+'\n')
print('Verified',len(evidence),'desktop files using pikepdf, MuPDF, PDFMiner and OpenSSL')
