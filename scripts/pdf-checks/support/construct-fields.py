# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Build independent font, reading-order and form specimens in a disposable directory."""
import io
import json
from pathlib import Path
import re
import sys

import pikepdf as p
import pymupdf as fitz
from fontTools import subset
from fontTools.ttLib import TTFont


def font(destinations):
    target = destinations / 'pdf-core-mokrew-k086-font-boundaries-20261214-cd72.pdf'
    source = fitz.Font(fontname='china-s').buffer
    document = fitz.open()

    def section(text, available, size=22):
        font = TTFont(io.BytesIO(source), recalcTimestamp=False)
        selector = subset.Subsetter()
        selector.populate(text=available)
        selector.subset(font)
        assert set(map(ord, available)) <= set(font.getBestCmap())
        data = io.BytesIO()
        font.save(data)
        page = document.new_page(width=510, height=420)
        page.insert_font(fontname='LocalCN', fontbuffer=data.getvalue())
        page.insert_text((35, 56), text, fontsize=size, fontname='LocalCN')

    section('北京', '北京')
    section('王明', '王明')
    section('合同 2026-12-14', '合同金额￥，．－元日月年日期税率％货号件千克 AB-0123456789０１２３４５６７８９', 16)
    page = document.new_page(width=1280, height=420)
    page.insert_text((20, 35), 'Metric', fontname='cour', fontsize=7)
    long = 'AB 1234 ' * 27 + 'END'
    program = f"""BT /cour 7 Tf 0.15 Tc 0.55 Tw 92 Tz 2 Ts 1 0 0 1 25 360 Tm ({long}) Tj ET
BT /cour 18 Tf 2 Tc 4 Tw 85 Tz 3 Ts 1 0.21 0.34 1 36 238 Tm [(LEFT) -130 ( A B) 60 ( RIGHT)] TJ ET
BT /cour 18 Tf 1 Tc 3 Tw -90 Tz 0 Ts 1 0 0 1 590 160 Tm (MIRROR AB) Tj ET
BT /cour 18 Tf 1 Tc 3 Tw 100 Tz 0 Ts 0 1 -1 0 730 55 Tm (ROTATE) Tj ET
BT /cour 18 Tf 1 Tc 3 Tw 100 Tz 0 Ts 1 0.4 0.28 1 850 100 Tm (SKEW AB) Tj ET
"""
    document.update_stream(page.get_contents()[0], program.encode('ascii'))
    payload = document.tobytes(garbage=4, deflate=True, no_new_id=True)
    with fitz.open(stream=payload, filetype='pdf') as check:
        assert [p.get_text().strip() for p in list(check)[:3]] == ['北京', '王明', '合同 2026-12-14']
    target.write_bytes(payload)

    # Keep an unshared pair as a control. At garbage=4 the first two streams
    # in the previous file share character codes but have different font maps.
    document = fitz.open()
    section('北京', '北京')
    section('王明', '王明')
    target = destinations / 'pdf-core-mokrew-k087-private-subsets-20261214-b853.pdf'
    payload = document.tobytes(garbage=1, deflate=True, no_new_id=True)
    with fitz.open(stream=payload, filetype='pdf') as check:
        assert check[0].get_contents() != check[1].get_contents()
    target.write_bytes(payload)

    # Keep a reversible Unicode entry for 海, but point the CID at .notdef.
    document = fitz.open()
    section('北京', '北京海')
    ref = document[0].get_fonts()[0][0]
    child = int(document.xref_get_key(ref, 'DescendantFonts')[1].strip('[]').split()[0])
    program = document.extract_font(ref)[3]
    subset_font = TTFont(io.BytesIO(program))
    code = subset_font.getGlyphID(subset_font.getBestCmap()[ord('海')])
    cidmap = b''.join((0 if i == code else i).to_bytes(2, 'big') for i in range(len(subset_font.getGlyphOrder())))
    link = document.get_new_xref()
    document.update_object(link, '<<>>')
    document.update_stream(link, cidmap)
    document.xref_set_key(child, 'CIDToGIDMap', f'{link} 0 R')
    target = destinations / 'pdf-core-mokrew-k086-missing-gid-20261214-f934.pdf'
    payload = document.tobytes(garbage=1, deflate=True, no_new_id=True)
    target.write_bytes(payload)


def reading(destinations):
    Pdf, D, A, N, S = p.Pdf, p.Dictionary, p.Array, p.Name, p.String
    directory=destinations
    dest=directory/'pdf-core-mokrew-k106-reading-order-20261214-1c86.pdf'
    doc=Pdf.new()
    font=doc.make_indirect(D(Type=N.Font,Subtype=N.Type1,BaseFont=N.Courier,Encoding=N.WinAnsiEncoding))
    with Pdf.open(directory/'pdf-core-mokrew-k087-private-subsets-20261214-b853.pdf') as native:
        vertical=doc.copy_foreign(native.pages[1].Resources.Font.LocalCN)
    vertical.Encoding=N('/Identity-V')
    vertical.DescendantFonts[0].DW2=A([880,-1000])
    pages=[]
    def draw(text,x,y,size=13):
        return f'BT /F {size} Tf {x} {y} Td ({text}) Tj ET\n'
    def page(program):
        p=doc.add_blank_page(page_size=(640,730))
        p.Resources=D(Font=D(F=font,V=vertical))
        p.Contents=doc.make_stream(program.encode('ascii'))
        pages.append(p.obj)
        return p.obj

    main=draw('ANNUAL SERVICE REPORT FOR ALL DIVISIONS',34,680,21)
    for i in range(3):
        y=615-26*i
        main+=draw('Left '+str(i+1),34,y)+draw('Right '+str(i+1),283,y)+draw('Note '+str(i+1),493,y,10)
    main+='BT /V 18 Tf 607 558 Td <00020001> Tj ET\n'
    main+=draw('[1] Audited amounts',34,43,9)
    page(main)
    page(draw('PAYMENT',45,629,20)+draw('DRAFT',54,629,18)+draw('Unit',45,550)+draw('32.00',250,550)+draw('7',470,550)
         +draw('Alpha',45,400)+draw('Beta',45,376))
    def mark(num,text,y,actual=''):
        span=' /ActualText ('+actual+')' if actual else ''
        return f'/P << /MCID {num}{span} >> BDC '+draw(text,36,y)+'EMC\n'
    good=page(mark(1,'INK',640,'Net fee')+'/Artifact BMC '+draw('STAMP',32,680)+'EMC\n'+mark(0,'INVOICE',580))
    bad=page(mark(0,'TOP',650)+mark(0,'TWIN',620)+mark(1,'BOTTOM',450)+mark(3,'ORPHAN',132))
    good.StructParents=0
    bad.StructParents=1
    root=doc.make_indirect(D(Type=N.StructTreeRoot))
    def element(p,mcid,alt=None):
        obj=D(Type=N.StructElem,S=N.P,P=root,Pg=p,K=mcid)
        if alt:
            obj.Alt=S(alt)
        return doc.make_indirect(obj)
    a,b=element(good,0),element(good,1,'Fee in CNY')
    c,d,e,f=element(bad,0),element(bad,1),element(bad,0),element(bad,2)
    root.K=A([a,b,d,c,e,f])
    root.ParentTree=doc.make_indirect(D(Nums=A([0,A([a,b]),1,A([c,c,f,None])])))
    root.ParentTreeNextKey=2
    doc.Root.StructTreeRoot=root
    doc.Root.MarkInfo=D(Marked=True)
    buffer=io.BytesIO()
    doc.save(buffer,deterministic_id=True,compress_streams=True)
    data=buffer.getvalue()
    dest.write_bytes(data)


def appearance(destinations):
    path = destinations / 'pdf-core-mokrew-k156-appearance-states-20261214-29d1.pdf'
    pdf = p.Pdf.new()
    page = pdf.add_blank_page(page_size=(400,280))
    D, A, N = p.Dictionary, p.Array, p.Name
    font = pdf.make_indirect(D(Type=N.Font,Subtype=N.Type1,BaseFont=N.Courier,Encoding=N.WinAnsiEncoding,
                               FirstChar=32,LastChar=126,Widths=A([600]*95)))
    dr = D(Font=D(Cour=font))
    da = '/Cour 12 Tf 0 g'
    colors = {'N':'0.75 0.875 1','R':'1 0.875 0.25','D':'1 0.625 0.5'}

    def ap(w,h,paint):
        stream = pdf.make_stream(paint.encode('ascii'))
        stream.update(D(Type=N.XObject,Subtype=N.Form,BBox=A([0,0,w,h]),Resources=dr))
        return stream

    def note(value,y,q,flags=0):
        profiles = D()
        for k,bg in colors.items():
            ops = f'q {bg} rg 0 0 224 64 re f 0 G 2 w 1 1 222 62 re S Q\n'
            profiles['/'+k] = ap(224,64,ops+f'/Tx BMC q BT {da} 2 50 Td ({value}) Tj ET Q EMC')
        return pdf.make_indirect(D(Type=N.Annot,Subtype=N.Widget,P=page.obj,F=4,FT=N.Tx,T=value,
                      Rect=A([24,y,248,y+64]),DA=da,Q=q,Ff=flags,V=value,AP=profiles,BS=D(W=2,S=N.S)))
    right = note('Dispatch',194,2,4096)
    center = note('Count',108,1)
    untouched = note('Seal',22,0)
    states = D()
    for k,bg in {'N':'0 0.6 0','R':'0.9 0.6 0','D':'0.9 0 0'}.items():
        frame = 'q 0 G 2 w 1 1 38 38 re S Q'
        tick = f'q {bg} rg 5 5 30 30 re f Q'
        states['/'+k] = D(Off=ap(40,40,frame),Yes=ap(40,40,frame+' '+tick))
    button = pdf.make_indirect(D(Type=N.Annot,Subtype=N.Widget,P=page.obj,T='Done',
         FT=N.Btn,V=N.Off,AS=N.Off,F=4,Rect=A([300,194,340,234]),AP=states))
    page.Annots=A([right,center,untouched,button])
    pdf.Root.AcroForm=pdf.make_indirect(D(Fields=page.Annots,DR=dr,DA=da,NeedAppearances=False))
    buf=io.BytesIO()
    pdf.save(buf,deterministic_id=True)
    raw=buf.getvalue()
    with p.open(io.BytesIO(raw),attempt_recovery=False) as opened:
        assert len(opened.pages)==1 and len(opened.pages[0].Annots)==4
    with path.open('xb') as output:
        output.write(raw)


def password(destinations):
    doc=p.Pdf.new()
    page=doc.add_blank_page(page_size=(320,180))
    D,N,A=p.Dictionary,p.Name,p.Array
    font=doc.make_indirect(D(Type=N.Font,Subtype=N.Type1,BaseFont=N.Helvetica))
    parent=doc.make_indirect(D(FT=N.Tx,Ff=8192,T='account',V='PRIVATE_PARENT',DV='PRIVATE_DEFAULT'))
    child=doc.make_indirect(D(Parent=parent,T='token',V='PRIVATE_CURRENT',RV='<body>PRIVATE_RICH</body>'))
    widget=doc.make_indirect(D(Type=N.Annot,Subtype=N.Widget,Parent=child,P=page.obj,F=4,Rect=A([30,92,140,116]),
                              Contents='PRIVATE_NOTE'))
    parent.Kids=A([child])
    child.Kids=A([widget])
    public=doc.make_indirect(D(Type=N.Annot,Subtype=N.Widget,P=page.obj,F=4,FT=N.Tx,Rect=A([168,92,300,116]),
                               T='route',V='verified',DV='pending'))
    page.Annots=A([widget,public])
    doc.Root.AcroForm=doc.make_indirect(D(Fields=A([parent,public]),DA='/Helv 12 Tf 0 g',DR=D(Font=D(Helv=font))))
    buf=io.BytesIO()
    doc.save(buf,deterministic_id=True)
    raw=buf.getvalue()
    with p.open(io.BytesIO(raw),attempt_recovery=False) as check:assert not check.check_pdf_syntax()
    f=destinations/'pdf-core-mokrew-k028-password-widgets-20261214-c82a.pdf'
    with f.open('xb') as h:h.write(raw)


def field(destinations, inputs):
    name = 'pdf-core-mokrew-k155-cid-widgets-20261214-8caf.pdf'
    path = destinations / name
    font = TTFont(io.BytesIO(fitz.Font(fontname='china-s').buffer),recalcTimestamp=False)
    # FontTools normally supplies today's timestamp. Retain the archived modification time.
    with p.open(inputs/name) as original:
        descriptor = original.pages[0].Resources.Font.City.DescendantFonts[0].FontDescriptor
        archived_font = TTFont(io.BytesIO(descriptor.FontFile2.read_bytes()),recalcTimestamp=False)
        font['head'].modified = archived_font['head'].modified
    selection = subset.Subsetter()
    selection.populate(text='汉京中e\u0301')
    selection.subset(font)
    buf = io.BytesIO()
    font.save(buf)
    base = fitz.open()
    base.new_page(width=288, height=180).insert_font(fontname='City', fontbuffer=buf.getvalue())
    base.new_page(width=288, height=180)
    doc = p.Pdf.open(io.BytesIO(base.tobytes(deflate=True)))
    D, A, N = p.Dictionary, p.Array, p.Name
    resources = doc.pages[0].Resources
    raw_glyph = font.getGlyphID(font.getBestCmap()[ord('京')])
    parent = doc.make_indirect(D(T='contact', FT=N.Tx, Ff=2, MaxLen=3, DA='/City 15 Tf 0 g'))
    child = doc.make_indirect(D(Parent=parent, T='city', V='京', DV='汉', Kids=A()))
    parent.Kids = A([child])
    doc.Root.AcroForm = D(Fields=A([parent]), DR=resources, DA='/City 15 Tf 0 g', NeedAppearances=False)
    for i, page in enumerate(doc.pages):
        x = 24 + i*30
        appearance = doc.make_stream(f'BT /City 15 Tf 0 g 2 11 Td <{raw_glyph:04x}> Tj ET'.encode())
        appearance.Type, appearance.Subtype = N.XObject, N.Form
        appearance.Resources = resources
        appearance.BBox = A([0, 0, 145, 28])
        widget = doc.make_indirect(D(Type=N.Annot, Subtype=N.Widget, F=4, Rect=A([x, 80, x+145, 108]),
                                     P=page.obj, Parent=child, AP=D(N=appearance)))
        child.Kids.append(widget)
        page.Annots = A([widget])
        page.Contents = doc.make_stream(b'0.5 w 20 76 222 36 re S')
    result = io.BytesIO()
    doc.save(result, deterministic_id=True)
    raw = result.getvalue()
    with p.Pdf.open(io.BytesIO(raw), attempt_recovery=False) as verify:
        assert not verify.check_pdf_syntax() and len(verify.pages) == 2
    with fitz.open(stream=raw,filetype='pdf') as actual:
        assert [list(page.widgets())[0].field_value for page in actual] == ['京', '京']
    with path.open('xb') as output:
        output.write(raw)


def compare(src, created):
    if src.read_bytes() == created.read_bytes():
        return []
    # Only the producing MuPDF release and the CID writer's file IDs vary between runs.
    with p.open(src,attempt_recovery=False) as original, p.open(created,attempt_recovery=False) as rebuilt:
        changes = []
        for pdf in (original, rebuilt):
            assert not pdf.check_pdf_syntax()
        if '/Info' in original.Root:
            for pdf in (original, rebuilt):
                assert re.fullmatch(r'MuPDF [0-9.]+',str(pdf.Root.Info.Producer))
            assert str(rebuilt.Root.Info.Producer) == 'MuPDF ' + fitz.VersionFitz
            if str(original.Root.Info.Producer) != str(rebuilt.Root.Info.Producer):
                changes.append('Producer')
                original.Root.Info.Producer=rebuilt.Root.Info.Producer
        if 'cid-widgets' in src.name:
            for pdf in (original, rebuilt):
                ids=pdf.trailer.ID
                assert len(ids)==2 and all(len(bytes(value))==16 for value in ids)
                del pdf.trailer.ID
            changes.append('ID')
        assert original.trailer.unparse(resolved=True) == rebuilt.trailer.unparse(resolved=True)
        assert len(original.objects) == len(rebuilt.objects)
        for left, right in zip(original.objects, rebuilt.objects):
            assert left.objgen == right.objgen
            if isinstance(left,p.Stream):
                assert left.stream_dict.unparse(resolved=True) == right.stream_dict.unparse(resolved=True)
                assert left.read_raw_bytes() == right.read_raw_bytes()
            else:
                assert left.unparse(resolved=True) == right.unparse(resolved=True)
        assert changes
        return changes


def main():
    folder, inputs = map(Path,sys.argv[1:])
    font(folder)
    reading(folder)
    password(folder)
    appearance(folder)
    field(folder, inputs)
    paths = sorted(folder.glob('*.pdf'))
    assert len(paths)==7
    print(json.dumps({path.name:compare(inputs/path.name,path) for path in paths}))


if __name__ == '__main__':
    main()
