# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Diagnostic ablation of text painting. All controls are disposable; original PDFs are read-only."""
from pathlib import Path
from hashlib import sha256
import json
import sys
import pikepdf as pdf
import pymupdf as reader
from PIL import Image, ImageChops, ImageDraw

source, dest = map(Path, sys.argv[1:3])
items = json.loads((dest / 'index.json').read_text())
policy = json.loads((Path(__file__).resolve().parents[2]/'pdf-core-baseline.json').read_text())['pixelPolicy']
if sys.argv[3] == 'controls':
    for record in items:
        with pdf.open(source / record['name']) as doc:
            page = doc.pages[0]
            def hide(stream):
                ops=[]
                for operation in pdf.parse_content_stream(stream):
                    ops.append(operation)
                    if str(operation.operator) == 'BT':
                        ops.append(pdf.ContentStreamInstruction([3],pdf.Operator('Tr')))
                return pdf.unparse_content_stream(ops)
            for stream in list(doc.objects):
                if isinstance(stream,pdf.Stream) and stream.get('/Subtype')==pdf.Name.Form:
                    stream.write(hide(stream))
            page.Contents=doc.make_stream(hide(page))
            doc.save(dest / (record['code']+'-hidden.pdf'),deterministic_id=True)
    sys.exit(0)

def raster(page):
    pix = page.get_pixmap(matrix=reader.Matrix(policy['scale'],policy['scale']),alpha=False)
    return Image.frombytes('RGB',(pix.width,pix.height),pix.samples)

def flatten(path):
    rgba = Image.open(path).convert('RGBA')
    image = Image.new('RGB',rgba.size,'white')
    image.paste(rgba,mask=rgba.getchannel('A'))
    return image

def delta(a,b,minimum=0):
    r,g,b = ImageChops.difference(a,b).split()
    return ImageChops.lighter(r,ImageChops.lighter(g,b)).point(lambda k:255 if k>minimum else 0)

def count(mask):
    return mask.histogram()[255]

def positions(page):
    for run in page.get_texttrace():
        for ch in run['chars']:
            p=reader.Point(ch[2])*page.rotation_matrix
            yield chr(ch[0]),p.x,page.rect.height-p.y,run['size']

def origins(page,record):
    expected=list(positions(page))
    items=[[*g,r['size']] for r in record['runs'] for g in r['glyphs']]
    assert len(expected)==len(items),(record['code'],len(expected),len(items))
    errors=[]
    for (ch,x,y,sz),(letter,u,v,size) in zip(expected,items):
        assert letter==ch and abs(sz-size)<.01,(record['code'],letter,ch,sz,size)
        errors.append(max(abs(x-u),abs(y-v)))
    return len(items),max(errors)

def controlled(page,record):
    # Rebind the comparison renderer to the exact local font in memory only.
    # Preserve the original PDF standard 14 advance widths. Never save an
    # embedded system font, and never use these images as release references.
    doc=page.parent
    for xref,_,_,family,_,_ in page.get_fonts():
        assert doc.xref_get_key(xref,'Widths')[0]=='null'
        run=next(r for r in record['runs'] if r['font']==family)
        face=run['face'].replace(' ','')
        cff=face.startswith(('TeXGyreHeros-', 'TeXGyreTermes-'))
        if cff:
            file=Path(sys.argv[4])/(face.lower()+'.otf')
        else:
            file=Path('/System/Library/Fonts/Supplemental')/(run['face']+'.ttf')
        data=file.read_bytes()
        assert sha256(data).hexdigest()==run['fontFile']
        widths=doc.get_char_widths(xref,256)
        advance=' '.join(str(round(w*1000)) for _,w in widths[32:127])
        stream=doc.get_new_xref()
        doc.update_object(stream,f'<< /Length1 {len(data)} >>')
        doc.update_stream(stream,data)
        slot='FontFile3' if cff else 'FontFile2'
        subtype='Type1' if cff else 'TrueType'
        if cff:
            doc.xref_set_key(stream,'Subtype','/OpenType')
        descriptor=doc.get_new_xref()
        doc.update_object(descriptor,f'<< /Type /FontDescriptor /FontName /{face} /{slot} {stream} 0 R /Flags 32 /FontBBox [-500 -300 1500 1300] /Ascent 950 /Descent -250 /CapHeight 700 /ItalicAngle 0 /StemV 80 >>')
        doc.update_object(xref,f'<< /Type /Font /Subtype /{subtype} /BaseFont /{face} /Encoding /WinAnsiEncoding /FirstChar 32 /LastChar 126 /Widths [{advance}] /FontDescriptor {descriptor} 0 R >>')
    return doc.tobytes()

report=[]
for record in items:
    code=record['code']
    assert sha256((source/record['name']).read_bytes()).hexdigest()==record['digest']
    actual=flatten(dest/(code+'-original.png'))
    hidden=flatten(dest/(code+'-hidden.png'))
    with reader.open(source/record['name']) as a, reader.open(dest/(code+'-hidden.pdf')) as b:
        glyphs,error=origins(a[0],record)
        original=raster(a[0])
        blank=raster(b[0])
        bound=controlled(a[0],record)
        with reader.open(stream=bound,filetype='pdf') as fixed:
            n,err=origins(fixed[0],record)
            assert n==glyphs and err<.02,(code,n,err)
            control=raster(fixed[0])
    changed=delta(actual,original,policy['channelDelta'])
    text=ImageChops.lighter(delta(actual,hidden),delta(original,blank))
    ink=ImageChops.darker(changed,text)
    unassigned=ImageChops.subtract(changed,ink)
    images=Image.new('L',changed.size,0)
    if code=='57':
        for x in (100,500):
            ImageDraw.Draw(images).rectangle((x+99,260,x+100,379),fill=255)
    edges=ImageChops.darker(images,unassigned)
    unknown=ImageChops.subtract(unassigned,edges)
    bg=delta(hidden,blank,policy['channelDelta'])
    assert not ImageChops.subtract(bg,images).getbbox(),(code,bg.getbbox())
    assert count(edges)==(480 if code=='57' else 0)
    assert count(ink)+count(edges)+count(unknown)==count(changed)
    changed.save(dest/(code+'-differences.png'))
    report.append(dict(code=code,glyphs=glyphs,maxBaselineError=error,controlledError=err,allPixels=count(changed),
                       fontPixels=count(ink),imagePixels=count(edges),unexplained=count(unknown),
                       sameFontRasterDifferences=count(delta(actual,control,policy['channelDelta'])),
                       fontChangePixels=count(delta(original,control,policy['channelDelta'])),
                       files=list({r['fontFile'] for r in record['runs']})))
(dest/'causes.json').write_text(json.dumps(report,indent=2)+'\n')
