# Mokrew
# Copyright (c) 2026 Chen Jiandong
# SPDX-License-Identifier: LicenseRef-Mokrew-1.0
#
# Licensed under the Mokrew License 1.0.
# Free for personal, non-commercial use. Commercial use requires prior authorization.
# Third-party materials retain their own terms.
# https://github.com/isJDongYa/mokrew/blob/main/LICENSE
"""Construct a small font with no Latin glyphs; inspect stored PDF fonts independently."""
import sys,io,json,hashlib
from pathlib import Path
from fontTools.ttLib import TTFont
from fontTools.fontBuilder import FontBuilder
from fontTools.pens.ttGlyphPen import TTGlyphPen
import pikepdf
def greek():
    fb=FontBuilder(1000,isTTF=True)
    fb.setupGlyphOrder(['.notdef','uni0394'])
    fb.setupCharacterMap({0x394:'uni0394'})
    glyphs={}
    for name in fb.font.getGlyphOrder():
        pen=TTGlyphPen(None)
        if name!='.notdef':
            pen.moveTo((50,30));pen.lineTo((350,720));pen.lineTo((650,30));pen.closePath()
            pen.moveTo((160,95));pen.lineTo((540,95));pen.lineTo((350,560));pen.closePath()
        glyphs[name]=pen.glyph()
    fb.setupGlyf(glyphs)
    fb.setupHorizontalMetrics({n:(700,50) for n in glyphs})
    fb.setupHorizontalHeader(ascent=800,descent=-200)
    fb.setupNameTable({'familyName':'Delta Sample','styleName':'Regular','psName':'DeltaSample'})
    fb.setupOS2(sTypoAscender=800,sTypoDescender=-200,usWinAscent=800,usWinDescent=200)
    fb.setupPost()
    fb.font['head'].created=fb.font['head'].modified=3800000000
    fb.font.recalcTimestamp=False
    fb.save(sys.argv[2])
    assert set(TTFont(sys.argv[2]).getBestCmap())=={0x394}

if sys.argv[1]=='fixture':
    greek()
    sys.exit()

from fontTools.cffLib import CFFFontSet
import zlib
d=Path(sys.argv[1])
load=lambda stem:json.loads((d/(stem+'.json')).read_text())
sha=lambda b:hashlib.sha256(b).hexdigest()
digest=lambda p:sha(p.read_bytes())
result={}
def read(stem):
    return pikepdf.open(d/(stem+'.pdf'),attempt_recovery=False)
def recorded(what,fields):
    result[what]=fields
for stem in ['F165','F091','F057','F116','F121','F112','S12-131-ascii','S12-131-bytes','S12-131-omitted','S12-131-legacy']:
    record=load(stem)
    assert record['history']
    for suffix in ['', '-out']:
        assert digest(d/(stem+suffix+'.pdf'))==record['output' if suffix else 'input']
        with read(stem+suffix) as doc:
            if suffix:assert str(doc.trailer.Info.Title)=='Font selection '+stem
            f=doc.get_object(record['num'],0)
            owner=(f.DescendantFonts[0] if f.Subtype=='/Type0' else f)
            desc=owner.FontDescriptor
            assert desc.objgen[0]==record['base']['descriptor']['objectNumber']
            assert desc.CapHeight==record['base']['cap']
            if stem=='F165':
                body=desc.FontFile3
                raw=zlib.decompress(body.F.EF.F.read_bytes())
                cff=CFFFontSet()
                cff.decompile(io.BytesIO(raw),None)
                assert cff[0].charset[1]=='cid00100' and b'<0064> <0058>' in f.ToUnicode.read_bytes()
            if stem=='F091':
                assert f.Encoding.Differences[0]==72 and str(f.Encoding.Differences[1])=='/H'
                assert f.CharProcs.H.read_bytes()
            if stem in ('F057','F121','F116'):
                raw=desc.get('/FontFile2',desc.get('/FontFile3')).read_bytes()
                font=TTFont(io.BytesIO(raw))
                glyph=font.getGlyphID(font.getBestCmap()[65])
                assert glyph==record['base']['glyph']['glyph']
                if '/FontFile2' in desc:assert desc.FontFile2.Length1==len(raw)
            if stem.startswith('S12-131'):
                expected=record['base'].get('charSet')
                if expected is None:assert '/CharSet' not in desc
                else:assert bytes(desc.CharSet)==expected.encode('latin1')
            assert not doc.get_warnings()
    recorded(stem,record['output'])
with read('F005-retained') as signed:
    held=load('S12-131')
    assert held['signed'] and held['source']==digest(d/'F005.pdf')==digest(d/'F005-retained.pdf')
    assert bytes(signed.get_object(279,0).CharSet)==held['result']['charSet'].encode('ascii')
    recorded('S12-131',held['source'])
for code in [61,85,109,151,49,186]:
    stem='S12-'+str(code).zfill(3)
    case=load(stem)
    controls=case.get('results',case.get('first',[])+case.get('second',[]))
    for item in controls:
        file=stem+'-'+item['label']
        assert digest(d/(file+'.pdf'))==item['sha256']
        with read(file) as doc:
            font=doc.get_object(item['num'],0)
            owner=font.DescendantFonts[0] if font.Subtype=='/Type0' else font
            descriptor=owner.FontDescriptor
            label=item['label']
            if code==49:
                if label in ('absent','legacy','open-type'):assert '/CIDToGIDMap' not in owner
                if label=='odd':assert len(owner.CIDToGIDMap.read_bytes())%2==1
                if label=='required':
                    assert str(owner.CIDToGIDMap)=='/Identity' and '/FontFile2' in descriptor
                    assert str(doc.Root.Version)=='/2.0'
            elif code==186:
                file2=descriptor.FontFile2
                if 'remove' in label:assert '/Length1' not in file2
                else:assert file2.Length1!=len(file2.read_bytes())
            else:
                if label in ('omit','greek'):assert '/CapHeight' not in descriptor
                if label=='adjusted':assert descriptor.CapHeight==case['base']['cap']+1
                if label=='type':assert str(descriptor.CapHeight)=='height'
                if label=='greek':
                    if code in (109,85):
                        binary=descriptor.get('/FontFile2',descriptor.get('/FontFile3')).read_bytes()
                        assert set(TTFont(io.BytesIO(binary)).getBestCmap())=={0x394}
                    elif code==61:
                        mapping=font.ToUnicode.read_bytes()
                        assert b'<0394>' in mapping and b'<0398>' in mapping
                    else:
                        assert font.Encoding.Differences[1]=='/Delta' and '/H' not in font.CharProcs
            assert not doc.get_warnings()
    recorded(stem,len(controls))
for n in range(167,179):
    stem='S12-'+str(n)
    report=load(stem)
    key='/'+report['key']
    paths=[]
    for row in report['rows']:
        for field,suffix in [('source',''),('preserved','-preserve'),('corrected','-corrected')]:
            path=row['token']+suffix
            assert digest(d/(path+'.pdf'))==row[field]
            with read(path) as pdf:
                face=pdf.get_object(row['font'],0).DescendantFonts[0]
                desc=face.FontDescriptor
                assert desc.objgen==(row['n'],0)
                assert (('/'+row['slot']) in desc)==(row['keep'] or field=='corrected')
                if field=='corrected':
                    assert '/FontFile' not in desc
                else:
                    assert desc.FontFile.objgen==(111,0)
                    assert key in desc.FontFile.stream_dict
                    assert row['offset']==pdf.get_xref_table()[(111,0)].offset
                    if field=='preserved':assert str(pdf.Root.XXAudit)==stem
                assert not pdf.get_warnings()
            paths.append(path)
    if key!='/Subtype':
        with read(stem+'-legal') as pdf:
            f=pdf.get_object(7,0)
            assert f.Subtype=='/MMType1'
            program=f.FontDescriptor.FontFile
            assert key in program.stream_dict
            raw=zlib.decompress(program.F.EF.F.read_bytes()) if '/F' in program else program.read_bytes()
            assert sha(raw)==report['expected']
            assert program.Length1+program.Length2+program.Length3==len(raw)
            if key=='/Metadata':
                assert program.Metadata.Type=='/Metadata' and program.Metadata.Subtype=='/XML'
            if key in ('/FFilter','/FDecodeParms'):assert len(program.FFilter)==len(program.FDecodeParms)==1
            if key in ('/Filter','/DecodeParms'):assert len(program.Filter)==len(program.DecodeParms)==1
    else:
        with read('F165') as pdf:assert pdf.get_object(7,0).Subtype=='/CIDFontType0C'
    assert len(paths)==12
    recorded(stem,paths)
(d/'independent.json').write_text(json.dumps(result,indent=2))
print('Font fields',len([k for k in result if k.startswith('S12-') and k.count('-')==1]))
